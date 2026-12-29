import logging
import os
import secrets
import sqlite3
import time
import xml.etree.ElementTree as ET
from contextlib import contextmanager
from functools import lru_cache
from html import escape
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

import jwt
import requests
from fastapi import APIRouter, BackgroundTasks, Header, HTTPException, Query, Request
from fastapi.responses import HTMLResponse
from pydantic import BaseModel, ConfigDict, Field

try:
    import pymssql
except ImportError:  # pragma: no cover - optional when running SQLite-only locally
    pymssql = None

logger = logging.getLogger("dreamit.newsletter")

AHD_HOST = os.getenv(
    "AHD_HOST",
    "https://pagepilot.fabbuilder.com/api/tenant/67beb76503c96859162a68f7",
).rstrip("/")
SITE_URL = os.getenv("SITE_URL", "https://www.dreamitcs.com").rstrip("/")
API_PUBLIC_URL = os.getenv(
    "API_PUBLIC_URL",
    "https://dreamitleadapi-dshjfhfegxe0eea3.eastasia-01.azurewebsites.net",
).rstrip("/")
NEWSLETTER_CRON_SECRET = os.getenv("NEWSLETTER_CRON_SECRET", "")
TENANT_ID = os.getenv("TENANT_ID", "").strip()
ENTRA_CLIENT_ID = os.getenv("ENTRA_CLIENT_ID", "").strip()
ENTRA_ALLOWED_EMAILS = {
    email.strip().lower()
    for email in os.getenv("ENTRA_ALLOWED_EMAILS", "").split(",")
    if email.strip()
}

SQL_SERVER = os.getenv("SQL_SERVER", "").strip()
SQL_DATABASE = os.getenv("SQL_DATABASE", "").strip()
SQL_USER = os.getenv("SQL_USER", "").strip()
SQL_PASSWORD = os.getenv("SQL_PASSWORD", "").strip()
USE_MSSQL = bool(SQL_SERVER and SQL_DATABASE and SQL_USER and SQL_PASSWORD)

_default_db_dir = Path("/home/data") if Path("/home").exists() else Path(__file__).resolve().parent / "data"
NEWSLETTER_DB_PATH = Path(os.getenv("NEWSLETTER_DB_PATH", str(_default_db_dir / "newsletter.db")))


class NewsletterSubscribeRequest(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="ignore")

    email: str = Field(..., min_length=3, max_length=254)
    name: str = Field("", max_length=160)
    source: str = Field("website", max_length=80)


class BulkSubscribeItem(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="ignore")

    email: str = Field(..., min_length=3, max_length=254)
    name: str = Field("", max_length=160)


class BulkSubscribeRequest(BaseModel):
    items: List[BulkSubscribeItem] = Field(..., min_length=1, max_length=500)
    source: str = Field("admin-bulk", max_length=80)
    send_welcome: bool = False


class ExtraPostItem(BaseModel):
    slug: str
    title: str
    group: str = "blogs"


class SyncPostsRequest(BaseModel):
    extra_posts: List[ExtraPostItem] = Field(default_factory=list)


@lru_cache(maxsize=2)
def _get_jwk_client(tenant_id: str) -> jwt.PyJWKClient:
    jwks_url = f"https://login.microsoftonline.com/{tenant_id}/discovery/v2.0/keys"
    return jwt.PyJWKClient(jwks_url)


def _verify_entra_bearer_token(authorization: Optional[str]) -> Optional[Dict[str, Any]]:
    if not authorization or not authorization.lower().startswith("bearer "):
        return None
    if not TENANT_ID or not ENTRA_CLIENT_ID:
        return None

    token = authorization.split(" ", 1)[1].strip()
    if not token:
        return None

    try:
        jwk_client = _get_jwk_client(TENANT_ID)
        signing_key = jwk_client.get_signing_key_from_jwt(token)
        claims = jwt.decode(
            token,
            signing_key.key,
            algorithms=["RS256"],
            audience=ENTRA_CLIENT_ID,
            issuer=f"https://login.microsoftonline.com/{TENANT_ID}/v2.0",
        )
        if claims.get("tid") != TENANT_ID:
            return None
        email = (
            claims.get("preferred_username")
            or claims.get("email")
            or claims.get("upn")
            or ""
        ).strip().lower()
        if ENTRA_ALLOWED_EMAILS and email not in ENTRA_ALLOWED_EMAILS:
            return None
        return claims
    except Exception:
        logger.warning("Entra token validation failed", exc_info=True)
        return None


def _connect_mssql():
    if pymssql is None:
        raise RuntimeError("pymssql is required when SQL_SERVER is configured")

    last_exc = None
    for attempt in range(5):
        try:
            return pymssql.connect(
                server=SQL_SERVER,
                user=SQL_USER,
                password=SQL_PASSWORD,
                database=SQL_DATABASE,
                port=1433,
                timeout=30,
                login_timeout=30,
                as_dict=True,
            )
        except Exception as exc:
            last_exc = exc
            if attempt < 4:
                time.sleep(5)
    raise last_exc


@contextmanager
def get_db():
    if USE_MSSQL:
        conn = _connect_mssql()
        try:
            yield conn, True
            conn.commit()
        finally:
            conn.close()
        return

    NEWSLETTER_DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(NEWSLETTER_DB_PATH), timeout=15)
    conn.row_factory = sqlite3.Row
    try:
        yield conn, False
        conn.commit()
    finally:
        conn.close()


def _adapt_sql(query: str, is_mssql: bool) -> str:
    return query.replace("?", "%s") if is_mssql else query


def _fetchone(conn: Any, is_mssql: bool, query: str, params: tuple = ()) -> Optional[Dict[str, Any]]:
    cur = conn.cursor()
    cur.execute(_adapt_sql(query, is_mssql), params)
    row = cur.fetchone()
    if row is None:
        return None
    return dict(row) if not isinstance(row, dict) else row


def _fetchall(conn: Any, is_mssql: bool, query: str, params: tuple = ()) -> List[Dict[str, Any]]:
    cur = conn.cursor()
    cur.execute(_adapt_sql(query, is_mssql), params)
    rows = cur.fetchall()
    return [dict(r) if not isinstance(r, dict) else r for r in rows]


def _execute(conn: Any, is_mssql: bool, query: str, params: tuple = ()) -> int:
    cur = conn.cursor()
    cur.execute(_adapt_sql(query, is_mssql), params)
    return cur.rowcount


def ensure_tables():
    with get_db() as (conn, is_mssql):
        if is_mssql:
            _execute(
                conn,
                True,
                """
                IF OBJECT_ID('dbo.newsletter_subscribers', 'U') IS NULL
                CREATE TABLE dbo.newsletter_subscribers (
                    id INT IDENTITY(1,1) PRIMARY KEY,
                    email NVARCHAR(254) NOT NULL UNIQUE,
                    name NVARCHAR(160) NOT NULL CONSTRAINT DF_ns_name DEFAULT '',
                    source NVARCHAR(80) NOT NULL CONSTRAINT DF_ns_source DEFAULT 'website',
                    is_active BIT NOT NULL CONSTRAINT DF_ns_active DEFAULT 1,
                    unsubscribe_token NVARCHAR(64) NOT NULL,
                    created_at DATETIME2 NOT NULL CONSTRAINT DF_ns_created DEFAULT SYSUTCDATETIME(),
                    updated_at DATETIME2 NOT NULL CONSTRAINT DF_ns_updated DEFAULT SYSUTCDATETIME()
                )
                """,
            )
            _execute(
                conn,
                True,
                """
                IF OBJECT_ID('dbo.newsletter_sent_posts', 'U') IS NULL
                CREATE TABLE dbo.newsletter_sent_posts (
                    slug NVARCHAR(255) NOT NULL PRIMARY KEY,
                    group_name NVARCHAR(40) NOT NULL,
                    title NVARCHAR(500) NOT NULL,
                    url NVARCHAR(500) NOT NULL,
                    sent_at DATETIME2 NOT NULL CONSTRAINT DF_nsp_sent DEFAULT SYSUTCDATETIME(),
                    recipient_count INT NOT NULL CONSTRAINT DF_nsp_count DEFAULT 0
                )
                """,
            )
            _execute(
                conn,
                True,
                """
                IF OBJECT_ID('dbo.website_leads', 'U') IS NULL
                CREATE TABLE dbo.website_leads (
                    id INT IDENTITY(1,1) PRIMARY KEY,
                    first_name NVARCHAR(80) NOT NULL DEFAULT '',
                    last_name NVARCHAR(80) NOT NULL DEFAULT '',
                    email NVARCHAR(254) NOT NULL,
                    company_name NVARCHAR(120) NOT NULL DEFAULT '',
                    phone_number NVARCHAR(50) NOT NULL DEFAULT '',
                    select_service NVARCHAR(120) NOT NULL DEFAULT '',
                    message NVARCHAR(2000) NOT NULL DEFAULT '',
                    subscribe_to_newsletter BIT NOT NULL DEFAULT 1,
                    client_ip NVARCHAR(64) NOT NULL DEFAULT '',
                    created_at DATETIME2 NOT NULL CONSTRAINT DF_wl_created DEFAULT SYSUTCDATETIME()
                )
                """,
            )
        else:
            _execute(
                conn,
                False,
                """
                CREATE TABLE IF NOT EXISTS newsletter_subscribers (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    email TEXT NOT NULL UNIQUE,
                    name TEXT NOT NULL DEFAULT '',
                    source TEXT NOT NULL DEFAULT 'website',
                    is_active INTEGER NOT NULL DEFAULT 1,
                    unsubscribe_token TEXT NOT NULL,
                    created_at TEXT NOT NULL DEFAULT (datetime('now')),
                    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
                )
                """,
            )
            _execute(
                conn,
                False,
                """
                CREATE TABLE IF NOT EXISTS newsletter_sent_posts (
                    slug TEXT PRIMARY KEY,
                    group_name TEXT NOT NULL,
                    title TEXT NOT NULL,
                    url TEXT NOT NULL,
                    sent_at TEXT NOT NULL DEFAULT (datetime('now')),
                    recipient_count INTEGER NOT NULL DEFAULT 0
                )
                """,
            )
            _execute(
                conn,
                False,
                """
                CREATE TABLE IF NOT EXISTS website_leads (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    first_name TEXT NOT NULL DEFAULT '',
                    last_name TEXT NOT NULL DEFAULT '',
                    email TEXT NOT NULL,
                    company_name TEXT NOT NULL DEFAULT '',
                    phone_number TEXT NOT NULL DEFAULT '',
                    select_service TEXT NOT NULL DEFAULT '',
                    message TEXT NOT NULL DEFAULT '',
                    subscribe_to_newsletter INTEGER NOT NULL DEFAULT 1,
                    client_ip TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL DEFAULT (datetime('now'))
                )
                """,
            )


def upsert_subscriber(email: str, name: str = "", source: str = "website") -> tuple[str, bool]:
    ensure_tables()
    clean_email = email.strip().lower()
    clean_name = (name or "").strip()[:160]
    clean_source = (source or "website").strip()[:80]

    with get_db() as (conn, is_mssql):
        row = _fetchone(
            conn,
            is_mssql,
            "SELECT unsubscribe_token, is_active FROM newsletter_subscribers WHERE email = ?",
            (clean_email,),
        )
        now_expr = "SYSUTCDATETIME()" if is_mssql else "datetime('now')"

        if row:
            token = row["unsubscribe_token"]
            was_active = bool(row["is_active"])
            _execute(
                conn,
                is_mssql,
                f"""
                UPDATE newsletter_subscribers
                SET is_active = 1,
                    name = CASE WHEN ? != '' THEN ? ELSE name END,
                    source = ?,
                    updated_at = {now_expr}
                WHERE email = ?
                """,
                (clean_name, clean_name, clean_source, clean_email),
            )
            return token, not was_active

        token = secrets.token_urlsafe(24)
        _execute(
            conn,
            is_mssql,
            """
            INSERT INTO newsletter_subscribers (email, name, source, is_active, unsubscribe_token)
            VALUES (?, ?, ?, 1, ?)
            """,
            (clean_email, clean_name, clean_source, token),
        )
        return token, True


def record_lead(lead_data: Dict[str, Any], subscribe_to_newsletter: bool, client_ip: str = ""):
    try:
        ensure_tables()
        with get_db() as (conn, is_mssql):
            _execute(
                conn,
                is_mssql,
                """
                INSERT INTO website_leads (
                    first_name, last_name, email, company_name, phone_number,
                    select_service, message, subscribe_to_newsletter, client_ip
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    (lead_data.get("firstName") or "")[:80],
                    (lead_data.get("lastName") or "")[:80],
                    (lead_data.get("email") or "")[:254],
                    (lead_data.get("companyName") or "")[:120],
                    (lead_data.get("phoneNumber") or "")[:50],
                    (lead_data.get("selectService") or "")[:120],
                    (lead_data.get("message") or "")[:2000],
                    1 if subscribe_to_newsletter else 0,
                    (client_ip or "")[:64],
                ),
            )
    except Exception:
        logger.exception("Failed saving lead to database")


def _record_sent_post(conn: Any, is_mssql: bool, post: dict, recipient_count: int):
    existing = _fetchone(
        conn,
        is_mssql,
        "SELECT slug FROM newsletter_sent_posts WHERE slug = ?",
        (post["slug"],),
    )
    if existing:
        return
    _execute(
        conn,
        is_mssql,
        """
        INSERT INTO newsletter_sent_posts (slug, group_name, title, url, recipient_count)
        VALUES (?, ?, ?, ?, ?)
        """,
        (post["slug"], post["group"], post["title"], post["url"], recipient_count),
    )


def _humanize_slug(slug: str) -> str:
    return " ".join(part.capitalize() for part in slug.strip("/").split("-") if part)


def fetch_cms_posts(group: str) -> List[dict]:
    url = (
        f"{AHD_HOST}/client/page"
        f"?filter[groups][]={group}&includeSections=false&select=slug%20name%20title%20groups%20createdAt"
    )
    res = requests.get(url, timeout=(5, 20))
    res.raise_for_status()
    rows = res.json().get("rows") or []
    posts = []
    for row in rows:
        slug = (row.get("slug") or "").strip()
        if not slug:
            continue
        title = (row.get("title") or row.get("name") or slug).strip()
        posts.append(
            {
                "slug": f"{group}:{slug}",
                "title": title,
                "group": group,
                "url": f"{SITE_URL}/{group}/{slug}",
            }
        )
    return posts


def fetch_sitemap_posts() -> List[dict]:
    posts: List[dict] = []
    try:
        res = requests.get(f"{SITE_URL}/sitemap.xml", timeout=(5, 20))
        res.raise_for_status()
        root = ET.fromstring(res.text)
        for loc in root.findall(".//{http://www.sitemaps.org/schemas/sitemap/0.9}loc"):
            url_text = (loc.text or "").strip().rstrip("/")
            for group in ("blogs", "case-studies", "glossary"):
                marker = f"/{group}/"
                if marker in url_text:
                    slug = url_text.split(marker, 1)[1].strip("/")
                    if slug and "/" not in slug:
                        posts.append(
                            {
                                "slug": f"{group}:{slug}",
                                "title": _humanize_slug(slug),
                                "group": group,
                                "url": f"{SITE_URL}/{group}/{slug}",
                            }
                        )
    except Exception:
        logger.warning("Could not fetch sitemap.xml for glossary/static post discovery", exc_info=True)
    return posts


def create_newsletter_router(
    *,
    email_re,
    origin_allowed: Callable[[Request], bool],
    get_client_ip: Callable[[Request], str],
    rate_limit_exceeded: Callable[[str, int, int], bool],
    get_token: Callable[[], str],
    send_email: Callable,
    build_email_layout: Callable[[str, str, str], str],
    get_inline_logo_attachment: Callable,
    inline_logo_cid: str,
    fallback_logo_url: str,
) -> APIRouter:
    router = APIRouter(prefix="/newsletter", tags=["newsletter"])

    def _logo_context():
        logo_attachment = get_inline_logo_attachment()
        attachments = [logo_attachment] if logo_attachment else None
        logo_src = f"cid:{inline_logo_cid}" if logo_attachment else fallback_logo_url
        return logo_src, attachments

    def _send_welcome_email(email: str, name: str, unsubscribe_token: str):
        try:
            token = get_token()
            logo_src, attachments = _logo_context()
            greeting = f"Hi {escape(name)}," if name else "Hello,"
            unsubscribe_url = f"{API_PUBLIC_URL}/newsletter/unsubscribe?token={unsubscribe_token}"
            content = f"""
                <p style="margin:0 0 16px 0; font-size:15px; line-height:24px; color:#486581;">
                    {greeting}
                </p>
                <p style="margin:0 0 16px 0; font-size:15px; line-height:24px; color:#486581;">
                    Your subscription to <strong>Dream IT Consulting Services</strong> updates is confirmed.
                </p>
                <p style="margin:0 0 22px 0; font-size:15px; line-height:24px; color:#486581;">
                    You will automatically receive an email whenever we publish new <strong>Updates</strong> on our website.
                </p>
                <p style="margin:0 0 22px 0;">
                    <a href="{SITE_URL}/insights"
                       style="display:inline-block; padding:12px 22px; background:#00A9FF; color:#ffffff; text-decoration:none; border-radius:6px; font-weight:600; font-size:14px;">
                        Explore Dream IT Updates
                    </a>
                </p>
                <p style="margin:0; font-size:12px; line-height:18px; color:#7b8794;">
                    Don&apos;t want to receive these updates?
                    <a href="{unsubscribe_url}" style="color:#0b66c3; text-decoration:underline;">Unsubscribe</a>
                </p>
            """
            html = build_email_layout("Subscription Acknowledgement", content, logo_src)
            status = send_email(
                token,
                "Subscription Confirmed — Dream IT Updates",
                html,
                [email],
                attachments=attachments,
            )
            logger.info("Newsletter welcome email -> %s: %s", email, status)
        except Exception:
            logger.exception("Failed sending newsletter welcome email to %s", email)

    @router.post("/subscribe")
    def subscribe(
        payload: NewsletterSubscribeRequest,
        background_tasks: BackgroundTasks,
        request: Request,
    ):
        if not origin_allowed(request):
            raise HTTPException(status_code=403, detail="Request origin not allowed.")

        client_ip = get_client_ip(request)
        if rate_limit_exceeded(f"newsletter_ip:{client_ip}", 10, 900):
            raise HTTPException(status_code=429, detail="Too many subscription attempts.")

        clean_email = payload.email.strip().lower()
        if not email_re.match(clean_email):
            raise HTTPException(status_code=400, detail="Please enter a valid email address.")

        unsubscribe_token, send_welcome = upsert_subscriber(
            clean_email,
            payload.name,
            payload.source,
        )

        if send_welcome:
            background_tasks.add_task(
                _send_welcome_email,
                clean_email,
                payload.name.strip(),
                unsubscribe_token,
            )

        return {
            "status": "subscribed",
            "email": clean_email,
            "message": "Subscription successful! An acknowledgement email has been sent to your inbox.",
        }

    @router.get("/unsubscribe", response_class=HTMLResponse)
    def unsubscribe(token: str = Query(..., min_length=8, max_length=128)):
        ensure_tables()
        with get_db() as (conn, is_mssql):
            now_expr = "SYSUTCDATETIME()" if is_mssql else "datetime('now')"
            updated = _execute(
                conn,
                is_mssql,
                f"""
                UPDATE newsletter_subscribers
                SET is_active = 0, updated_at = {now_expr}
                WHERE unsubscribe_token = ?
                """,
                (token.strip(),),
            )

        if not updated:
            return HTMLResponse(
                "<html><body style='font-family:Arial,sans-serif;padding:40px;text-align:center;'>"
                "<h2>Invalid or expired unsubscribe link.</h2></body></html>",
                status_code=404,
            )

        return HTMLResponse(
            "<html><body style='font-family:Arial,sans-serif;padding:40px;text-align:center;'>"
            "<h2>You have been unsubscribed</h2>"
            "<p>You will no longer receive update emails from Dream IT Consulting Services.</p>"
            f"<p><a href='{SITE_URL}'>Return to Dream IT</a></p>"
            "</body></html>"
        )

    def _require_admin_auth(
        authorization: Optional[str],
        x_newsletter_secret: Optional[str],
    ):
        if NEWSLETTER_CRON_SECRET and x_newsletter_secret == NEWSLETTER_CRON_SECRET:
            return {"auth": "secret"}
        claims = _verify_entra_bearer_token(authorization)
        if claims:
            return claims
        raise HTTPException(status_code=401, detail="Unauthorized. Please sign in with Dream IT Microsoft Entra ID.")

    @router.get("/stats")
    def stats(
        authorization: Optional[str] = Header(default=None),
        x_newsletter_secret: Optional[str] = Header(default=None),
    ):
        _require_admin_auth(authorization, x_newsletter_secret)
        ensure_tables()
        with get_db() as (conn, is_mssql):
            active_row = _fetchone(
                conn,
                is_mssql,
                "SELECT COUNT(*) AS cnt FROM newsletter_subscribers WHERE is_active = 1",
            )
            total_row = _fetchone(
                conn,
                is_mssql,
                "SELECT COUNT(*) AS cnt FROM newsletter_subscribers",
            )
            sent_row = _fetchone(
                conn,
                is_mssql,
                "SELECT COUNT(*) AS cnt FROM newsletter_sent_posts",
            )
            leads_row = _fetchone(
                conn,
                is_mssql,
                "SELECT COUNT(*) AS cnt FROM website_leads",
            )
        return {
            "backend": "azure_sql" if USE_MSSQL else "sqlite",
            "active_subscribers": active_row["cnt"] if active_row else 0,
            "total_subscribers": total_row["cnt"] if total_row else 0,
            "sent_posts": sent_row["cnt"] if sent_row else 0,
            "total_leads": leads_row["cnt"] if leads_row else 0,
        }

    @router.get("/subscribers")
    def list_subscribers(
        authorization: Optional[str] = Header(default=None),
        x_newsletter_secret: Optional[str] = Header(default=None),
    ):
        _require_admin_auth(authorization, x_newsletter_secret)
        ensure_tables()
        with get_db() as (conn, is_mssql):
            subscribers = _fetchall(
                conn,
                is_mssql,
                """
                SELECT id, email, name, source, is_active, created_at, updated_at
                FROM newsletter_subscribers
                ORDER BY id DESC
                """,
            )
            sent_posts = _fetchall(
                conn,
                is_mssql,
                """
                SELECT slug, group_name, title, url, sent_at, recipient_count
                FROM newsletter_sent_posts
                ORDER BY sent_at DESC
                """,
            )
        for sub in subscribers:
            sub["is_active"] = bool(sub.get("is_active"))
            if sub.get("created_at") is not None:
                sub["created_at"] = str(sub["created_at"])
            if sub.get("updated_at") is not None:
                sub["updated_at"] = str(sub["updated_at"])
        for post in sent_posts:
            if post.get("sent_at") is not None:
                post["sent_at"] = str(post["sent_at"])

        active_count = sum(1 for sub in subscribers if sub["is_active"])
        return {
            "backend": "azure_sql" if USE_MSSQL else "sqlite",
            "total_subscribers": len(subscribers),
            "active_subscribers": active_count,
            "unsubscribed_count": len(subscribers) - active_count,
            "sent_posts_count": len(sent_posts),
            "subscribers": subscribers,
            "sent_posts": sent_posts,
        }

    @router.get("/leads")
    def list_leads(
        authorization: Optional[str] = Header(default=None),
        x_newsletter_secret: Optional[str] = Header(default=None),
    ):
        _require_admin_auth(authorization, x_newsletter_secret)
        ensure_tables()
        with get_db() as (conn, is_mssql):
            leads = _fetchall(
                conn,
                is_mssql,
                """
                SELECT id, first_name, last_name, email, company_name, phone_number,
                       select_service, message, subscribe_to_newsletter, client_ip, created_at
                FROM website_leads
                ORDER BY id DESC
                """,
            )
        for lead in leads:
            lead["subscribe_to_newsletter"] = bool(lead.get("subscribe_to_newsletter"))
            if lead.get("created_at") is not None:
                lead["created_at"] = str(lead["created_at"])
        return {
            "total_leads": len(leads),
            "leads": leads,
        }

    @router.post("/bulk-subscribe")
    def bulk_subscribe(
        payload: BulkSubscribeRequest,
        background_tasks: BackgroundTasks,
        authorization: Optional[str] = Header(default=None),
        x_newsletter_secret: Optional[str] = Header(default=None),
    ):
        _require_admin_auth(authorization, x_newsletter_secret)
        ensure_tables()

        subscribed_count = 0
        already_active = 0
        invalid_emails: List[str] = []
        seen_emails = set()

        for item in payload.items:
            clean_email = item.email.strip().lower()
            if clean_email in seen_emails:
                continue
            seen_emails.add(clean_email)

            if not email_re.match(clean_email):
                invalid_emails.append(item.email)
                continue

            token, send_welcome = upsert_subscriber(
                clean_email,
                item.name,
                payload.source,
            )
            if send_welcome:
                subscribed_count += 1
                if payload.send_welcome:
                    background_tasks.add_task(
                        _send_welcome_email,
                        clean_email,
                        item.name.strip(),
                        token,
                    )
            else:
                already_active += 1

        return {
            "status": "ok",
            "total_processed": len(seen_emails),
            "subscribed_or_reactivated": subscribed_count,
            "already_active": already_active,
            "invalid_emails": invalid_emails,
        }

    @router.post("/sync-and-send")
    def sync_and_send(
        body: Optional[SyncPostsRequest] = None,
        seed: bool = Query(default=False),
        authorization: Optional[str] = Header(default=None),
        x_newsletter_secret: Optional[str] = Header(default=None),
    ):
        _require_admin_auth(authorization, x_newsletter_secret)
        ensure_tables()

        posts_by_key: Dict[str, dict] = {}
        for post in fetch_sitemap_posts():
            posts_by_key[post["slug"]] = post
        for post in fetch_cms_posts("blogs") + fetch_cms_posts("case-studies"):
            posts_by_key[post["slug"]] = post
        if body and body.extra_posts:
            for item in body.extra_posts:
                group = item.group.strip()
                slug = item.slug.strip()
                key = f"{group}:{slug}"
                posts_by_key[key] = {
                    "slug": key,
                    "title": item.title.strip(),
                    "group": group,
                    "url": f"{SITE_URL}/{group}/{slug}",
                }

        posts = list(posts_by_key.values())

        with get_db() as (conn, is_mssql):
            existing_rows = _fetchall(conn, is_mssql, "SELECT slug FROM newsletter_sent_posts")
            sent_slugs = {row["slug"] for row in existing_rows}
            subscribers = _fetchall(
                conn,
                is_mssql,
                "SELECT email, name, unsubscribe_token FROM newsletter_subscribers WHERE is_active = 1",
            )

        new_posts = [post for post in posts if post["slug"] not in sent_slugs]
        if not new_posts:
            return {"status": "ok", "new_posts": 0, "emails_sent": 0}

        if seed:
            with get_db() as (conn, is_mssql):
                for post in new_posts:
                    _record_sent_post(conn, is_mssql, post, 0)
            return {"status": "seeded", "seeded_posts": len(new_posts), "emails_sent": 0}

        if not subscribers:
            return {"status": "ok", "new_posts": len(new_posts), "emails_sent": 0}

        token = get_token()
        logo_src, attachments = _logo_context()
        total_sent = 0
        group_meta = {
            "blogs": {
                "badge": "New Blog Post",
                "subject_prefix": "New Blog from Dream IT Consulting Services",
                "intro": "We have published a new blog article on Dream IT Consulting Services with practical insights for modern data, cloud, and AI teams:",
                "cta": "Read Full Blog",
            },
            "case-studies": {
                "badge": "New Case Study",
                "subject_prefix": "New Case Study from Dream IT Consulting Services",
                "intro": "We have published a new client case study on Dream IT Consulting Services showcasing architecture decisions and measurable business outcomes:",
                "cta": "Read Case Study",
            },
            "glossary": {
                "badge": "New Glossary Guide",
                "subject_prefix": "New Glossary Guide from Dream IT Consulting Services",
                "intro": "We have added a new glossary guide to the Dream IT Consulting Services Knowledge Base to help business and technology leaders navigate modern data, analytics, and AI concepts:",
                "cta": "Read Glossary Guide",
            },
        }
        default_meta = {
            "badge": "New Update",
            "subject_prefix": "Dream IT Consulting Services Updates",
            "intro": "We have published a new resource on Dream IT Consulting Services:",
            "cta": "Read More",
        }

        for post in new_posts:
            meta = group_meta.get(post["group"], default_meta)
            subject = f"{meta['subject_prefix']}: {post['title']}"
            sent_for_post = 0

            for sub in subscribers:
                unsubscribe_url = f"{API_PUBLIC_URL}/newsletter/unsubscribe?token={sub['unsubscribe_token']}"
                greeting = f"Hi {escape(sub['name'])}," if sub["name"] else "Hello,"
                content = f"""
                    <p style="margin:0 0 14px 0; font-size:15px; line-height:24px; color:#334e68;">
                        {greeting}
                    </p>
                    <p style="margin:0 0 18px 0; font-size:15px; line-height:24px; color:#486581;">
                        {escape(meta['intro'])}
                    </p>
                    <div style="margin:0 0 22px 0; padding:18px 20px; background:#f8fafc; border:1px solid #e2e8f0; border-left:4px solid #00A9FF; border-radius:8px;">
                        <div style="margin:0 0 8px 0;">
                            <span style="display:inline-block; padding:4px 10px; background:#e0f2fe; color:#0369a1; border-radius:999px; font-size:11px; font-weight:700; letter-spacing:0.6px; text-transform:uppercase;">
                                {escape(meta['badge'])}
                            </span>
                        </div>
                        <h2 style="margin:0 0 8px 0; font-size:20px; line-height:28px; color:#102a43; font-weight:700;">
                            {escape(post['title'])}
                        </h2>
                        <p style="margin:0; font-size:13px; line-height:20px; color:#627d98;">
                            Explore key concepts, architecture patterns, and practical enterprise takeaways curated by the Dream IT Consulting Services team.
                        </p>
                    </div>
                    <p style="margin:0 0 24px 0;">
                        <a href="{escape(post['url'])}"
                           style="display:inline-block; padding:12px 24px; background:#00A9FF; color:#ffffff; text-decoration:none; border-radius:6px; font-weight:600; font-size:14px;">
                            {escape(meta['cta'])} &rarr;
                        </a>
                    </p>
                    <p style="margin:0 0 20px 0; font-size:14px; line-height:22px; color:#486581;">
                        Best regards,<br />
                        <strong style="color:#102a43;">Dream IT Consulting Services Team</strong>
                    </p>
                    <p style="margin:0; padding-top:16px; border-top:1px solid #e6edf5; font-size:12px; line-height:18px; color:#7b8794;">
                        You are receiving this email because you subscribed to Dream IT Consulting Services updates.
                        <a href="{unsubscribe_url}" style="color:#0b66c3; text-decoration:underline;">Unsubscribe</a>
                    </p>
                """
                html = build_email_layout("Dream IT Consulting Services Updates", content, logo_src)
                result = send_email(token, subject, html, [sub["email"]], attachments=attachments)
                if result == "Email Sent":
                    sent_for_post += 1
                    total_sent += 1
                else:
                    logger.warning("Failed sending %s to %s: %s", post["slug"], sub["email"], result)

            with get_db() as (conn, is_mssql):
                _record_sent_post(conn, is_mssql, post, sent_for_post)

        return {
            "status": "ok",
            "new_posts": len(new_posts),
            "emails_sent": total_sent,
        }

    return router
