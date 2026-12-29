import logging
import os
import re
from base64 import b64encode
from collections import defaultdict, deque
from functools import lru_cache
from hashlib import sha256
from html import escape
from pathlib import Path
from threading import Lock
from time import monotonic, perf_counter

import msal
import requests
from dotenv import load_dotenv
from fastapi import BackgroundTasks, FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from pydantic import AliasChoices, BaseModel, ConfigDict, Field
from newsletter import create_newsletter_router, record_lead, upsert_subscriber

load_dotenv()

if not logging.getLogger().handlers:
    logging.basicConfig(level=logging.INFO)

app = FastAPI()
logger = logging.getLogger("dreamit.leads")

cors_origins = sorted(
    {
        "https://www.dreamitcs.com",
        "https://dreamitcs.com",
        "http://localhost:3000",
        *{
            origin.strip().rstrip("/")
            for origin in os.getenv("ALLOWED_ORIGINS", "").split(",")
            if origin.strip()
        },
    }
)
app.add_middleware(
    CORSMiddleware,
    allow_origins=cors_origins,
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)

CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
TENANT_ID = os.getenv("TENANT_ID")
SITE_ID = os.getenv("SITE_ID")

FROM_EMAIL = os.getenv("FROM_EMAIL")
TO_EMAIL = os.getenv("TO_EMAIL")
CC_EMAIL = os.getenv("CC_EMAIL")

AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = ["https://graph.microsoft.com/.default"]

BASE_DIR = Path(__file__).resolve().parent
LOGO_PATH = BASE_DIR / "logo.png"
INLINE_LOGO_CID = "dreamit-logo"
FALLBACK_LOGO_URL = "https://www.dreamitcs.com/wp-content/uploads/2023/05/logo.png"
REQUEST_TIMEOUT = (5, 20)

EMAIL_RE = re.compile(r"^[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}$", re.IGNORECASE)
URL_RE = re.compile(r"(https?://|www\.)", re.IGNORECASE)
CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def get_int_env(name, default):
    try:
        return int(os.getenv(name, default))
    except (TypeError, ValueError):
        return default


LEAD_RATE_LIMIT_WINDOW_SECONDS = get_int_env("LEAD_RATE_LIMIT_WINDOW_SECONDS", 900)
LEAD_IP_RATE_LIMIT_MAX = get_int_env("LEAD_IP_RATE_LIMIT_MAX", 5)
LEAD_EMAIL_RATE_LIMIT_MAX = get_int_env("LEAD_EMAIL_RATE_LIMIT_MAX", 2)
LEAD_DUPLICATE_WINDOW_SECONDS = get_int_env("LEAD_DUPLICATE_WINDOW_SECONDS", 3600)

ALLOWED_ORIGINS = {
    origin.strip().rstrip("/")
    for origin in os.getenv("ALLOWED_ORIGINS", "").split(",")
    if origin.strip()
}
ALLOWED_SERVICES = {
    service.strip().lower()
    for service in os.getenv("ALLOWED_SERVICES", "").split(",")
    if service.strip()
}

rate_limit_buckets = defaultdict(deque)
recent_lead_fingerprints = {}
spam_guard_lock = Lock()


class Lead(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="ignore", populate_by_name=True)

    firstName: str = Field(..., min_length=1, max_length=80)
    lastName: str = Field("", max_length=80)
    email: str = Field(..., min_length=3, max_length=254, validation_alias=AliasChoices("email", "businessEmail"))
    companyName: str = Field("", max_length=120)
    phoneNumber: str = Field("", max_length=50)
    selectService: str = Field(..., min_length=2, max_length=120, validation_alias=AliasChoices("selectService", "serviceInterestedIn"))
    message: str = Field(..., min_length=5, max_length=2000, validation_alias=AliasChoices("message", "messages", "projectDetails"))
    website: str = Field("", max_length=200)
    faxNumber: str = Field("", max_length=100)
    subscribeToNewsletter: bool = True


def clean_single_line(value):
    cleaned = CONTROL_CHAR_RE.sub("", str(value or "")).strip()
    return re.sub(r"\s+", " ", cleaned)


def clean_message(value):
    cleaned = CONTROL_CHAR_RE.sub("", str(value or "")).strip()
    return re.sub(r"\n{3,}", "\n\n", cleaned)


def get_client_ip(request):
    for header in ["cf-connecting-ip", "x-real-ip", "x-forwarded-for"]:
        value = request.headers.get(header)
        if value:
            return value.split(",")[0].strip()

    if request.client and request.client.host:
        return request.client.host

    return "unknown"


def origin_allowed(request):
    if not ALLOWED_ORIGINS:
        return True

    origin = request.headers.get("origin")
    if origin:
        return origin.rstrip("/") in ALLOWED_ORIGINS

    referer = request.headers.get("referer")
    if referer:
        normalized_referer = referer.rstrip("/")
        return any(normalized_referer.startswith(origin + "/") for origin in ALLOWED_ORIGINS)

    return False


def rate_limit_exceeded(key, max_requests, window_seconds):
    now = monotonic()

    with spam_guard_lock:
        bucket = rate_limit_buckets[key]

        while bucket and now - bucket[0] > window_seconds:
            bucket.popleft()

        if len(bucket) >= max_requests:
            return True

        bucket.append(now)
        return False


def random_token_like(value):
    text = re.sub(r"[^A-Za-z]", "", value or "")

    if len(text) < 12:
        return False

    upper_count = sum(char.isupper() for char in text)
    lower_count = sum(char.islower() for char in text)
    vowel_count = sum(char.lower() in "aeiou" for char in text)
    case_switches = sum(
        left.islower() != right.islower()
        for left, right in zip(text, text[1:])
    )

    return (
        upper_count >= 3
        and lower_count >= 3
        and case_switches / max(len(text) - 1, 1) >= 0.35
        and vowel_count / len(text) <= 0.35
    )


def validate_and_normalize_lead(lead):
    lead_data = lead.model_dump()
    normalized = {
        "firstName": clean_single_line(lead_data.get("firstName")),
        "lastName": clean_single_line(lead_data.get("lastName")),
        "companyName": clean_single_line(lead_data.get("companyName")),
        "email": clean_single_line(lead_data.get("email")).lower(),
        "phoneNumber": clean_single_line(lead_data.get("phoneNumber")),
        "selectService": clean_single_line(lead_data.get("selectService")),
        "message": clean_message(lead_data.get("message")),
    }

    honeypot_values = [
        clean_single_line(lead_data.get("website")),
        clean_single_line(lead_data.get("faxNumber")),
    ]

    if any(honeypot_values):
        return None, "honeypot field was filled"

    if not EMAIL_RE.match(normalized["email"]):
        return None, "invalid email address"

    if ALLOWED_SERVICES and normalized["selectService"].lower() not in ALLOWED_SERVICES:
        return None, "unknown service selected"

    full_name = " ".join(
        part for part in [normalized["firstName"], normalized["lastName"]] if part
    )
    alpha_name_chars = sum(char.isalpha() for char in full_name)

    if alpha_name_chars < 2:
        return None, "name is too short"

    if URL_RE.search(full_name):
        return None, "url found in name"

    spam_score = 0
    spam_signals = []
    message_without_spaces = re.sub(r"\s+", "", normalized["message"])
    email_local = normalized["email"].split("@", 1)[0]

    for field_name in ["firstName", "lastName", "companyName", "message"]:
        if field_name == "companyName" and not normalized[field_name]:
            continue
        if random_token_like(normalized[field_name]):
            spam_score += 2
            spam_signals.append(f"{field_name} looks random")

    if len(normalized["message"]) < 15:
        spam_score += 1
        spam_signals.append("message is very short")

    if len(message_without_spaces) >= 12 and " " not in normalized["message"]:
        spam_score += 1
        spam_signals.append("message has no spaces")

    if email_local.count(".") >= 4:
        spam_score += 1
        spam_signals.append("email local-part has many dots")

    if URL_RE.search(normalized["message"]):
        spam_score += 2
        spam_signals.append("message contains a url")

    if spam_score >= 3:
        return None, ", ".join(spam_signals)

    return normalized, None


def duplicate_lead_exists(lead_data):
    fingerprint_source = "|".join(
        [
            lead_data["email"],
            lead_data["selectService"].lower(),
            lead_data["message"].lower(),
        ]
    )
    fingerprint = sha256(fingerprint_source.encode("utf-8")).hexdigest()
    now = monotonic()

    with spam_guard_lock:
        expired = [
            stored_fingerprint
            for stored_fingerprint, timestamp in recent_lead_fingerprints.items()
            if now - timestamp > LEAD_DUPLICATE_WINDOW_SECONDS
        ]

        for stored_fingerprint in expired:
            recent_lead_fingerprints.pop(stored_fingerprint, None)

        if fingerprint in recent_lead_fingerprints:
            return True

        recent_lead_fingerprints[fingerprint] = now
        return False


@lru_cache(maxsize=1)
def get_msal_client():
    return msal.ConfidentialClientApplication(
        CLIENT_ID,
        authority=AUTHORITY,
        client_credential=CLIENT_SECRET,
    )


def get_token():
    token = get_msal_client().acquire_token_for_client(scopes=SCOPE)

    if "access_token" not in token:
        raise Exception(f"Token Error: {token}")

    return token["access_token"]


def save_to_excel(token, lead):
    try:
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }

        session_url = (
            f"https://graph.microsoft.com/v1.0/sites/{SITE_ID}/drive/root:"
            "/Recruitment/Leads.xlsx:/workbook/createSession"
        )
        session = requests.post(
            session_url,
            headers=headers,
            json={"persistChanges": True},
            timeout=REQUEST_TIMEOUT,
        )

        if session.status_code not in [200, 201]:
            return f"Session Error: {session.text}"

        session_id = session.json()["id"]
        headers["workbook-session-id"] = session_id

        insert_url = (
            f"https://graph.microsoft.com/v1.0/sites/{SITE_ID}/drive/root:"
            "/Recruitment/Leads.xlsx:/workbook/tables/Table1/rows/add"
        )
        data = {
            "values": [[
                lead.firstName,
                lead.lastName,
                lead.email,
                lead.companyName,
                lead.phoneNumber,
                lead.selectService,
                lead.message,
            ]]
        }

        res = requests.post(
            insert_url,
            headers=headers,
            json=data,
            timeout=REQUEST_TIMEOUT,
        )

        if res.status_code not in [200, 201]:
            return f"Excel Error: {res.text}"

        return "Excel Updated"
    except Exception as exc:
        return str(exc)


def build_recipients(addresses):
    if not addresses:
        return []

    if isinstance(addresses, str):
        addresses = [item.strip() for item in addresses.split(",") if item.strip()]

    recipients = []

    for address in addresses:
        cleaned = str(address).strip()
        if cleaned:
            recipients.append({"emailAddress": {"address": cleaned}})

    return recipients


@lru_cache(maxsize=1)
def get_inline_logo_attachment():
    if not LOGO_PATH.exists():
        return None

    with LOGO_PATH.open("rb") as logo_file:
        return {
            "@odata.type": "#microsoft.graph.fileAttachment",
            "name": LOGO_PATH.name,
            "contentType": "image/png",
            "contentBytes": b64encode(logo_file.read()).decode("utf-8"),
            "contentId": INLINE_LOGO_CID,
            "isInline": True,
        }


def format_html_text(value):
    cleaned = (value or "").strip()
    return escape(cleaned) if cleaned else "Not provided"


def format_html_message(value):
    cleaned = (value or "").strip()

    if not cleaned:
        return "Not provided"

    return escape(cleaned).replace("\n", "<br>")


def build_details_table(full_name, company_name, email, phone, service, message):
    label_style = (
        "padding:10px 0; width:140px; vertical-align:top; "
        "font-size:14px; line-height:22px; font-weight:600; color:#102a43;"
    )
    value_style = (
        "padding:10px 0; vertical-align:top; "
        "font-size:15px; line-height:24px; color:#334e68;"
    )

    return f"""
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0"
            style="width:100%; border-collapse:collapse; margin:0 0 24px 0;">
            <tr>
                <td style="{label_style}">Name</td>
                <td style="{value_style}">{full_name}</td>
            </tr>
            <tr>
                <td style="{label_style}">Company</td>
                <td style="{value_style}">{company_name}</td>
            </tr>
            <tr>
                <td style="{label_style}">Email</td>
                <td style="{value_style}">{email}</td>
            </tr>
            <tr>
                <td style="{label_style}">Phone</td>
                <td style="{value_style}">{phone}</td>
            </tr>
            <tr>
                <td style="{label_style}">Service</td>
                <td style="{value_style}">{service}</td>
            </tr>
            <tr>
                <td style="{label_style}">Message</td>
                <td style="{value_style}">{message}</td>
            </tr>
        </table>
    """


def build_email_layout(title, content_html, logo_src):
    return f"""
    <!DOCTYPE html>
    <html>
        <body style="margin:0; padding:0; background-color:#f3f6fb;">
            <table role="presentation" width="100%" cellpadding="0" cellspacing="0"
                style="width:100%; background-color:#f3f6fb; padding:32px 16px;">
                <tr>
                    <td align="center">
                        <table role="presentation" width="640" cellpadding="0" cellspacing="0"
                            style="width:100%; max-width:640px; background-color:#ffffff;
                            border:1px solid #d9e2ec; border-radius:16px;">
                            <tr>
                                <td style="padding:36px 40px;
                                    font-family:'Segoe UI', Arial, Helvetica, sans-serif;
                                    color:#243b53;">
                                    <img src="{logo_src}" alt="Dream IT Consulting Services"
                                        width="170"
                                        style="display:block; width:170px; max-width:100%;
                                        height:auto; border:0; outline:none; text-decoration:none;
                                        margin:0 0 28px 0;" />
                                    <div style="margin:0 0 12px 0; font-size:25px; line-height:34px;
                                        font-weight:700; color:#102a43;">
                                        {title}
                                    </div>
                                    {content_html}
                                    <div style="margin-top:28px; padding-top:18px;
                                        border-top:1px solid #e5edf5; font-size:13px;
                                        line-height:22px; color:#7b8794;">
                                        Dream IT Consulting Services Pvt. Ltd.<br>
                                        <a href="https://www.dreamitcs.com/"
                                            style="color:#0b66c3; text-decoration:none;">Website</a>
                                        <span style="color:#c5ced8;"> | </span>
                                        <a href="https://www.linkedin.com/company/dreamitcs/posts/?feedView=all"
                                            style="color:#0b66c3; text-decoration:none;">LinkedIn</a>
                                    </div>
                                </td>
                            </tr>
                        </table>
                    </td>
                </tr>
            </table>
        </body>
    </html>
    """


def build_lead_context(lead_data):
    full_name = format_html_text(
        " ".join(
            part.strip()
            for part in [lead_data.get("firstName"), lead_data.get("lastName")]
            if part and str(part).strip()
        )
    )
    first_name = format_html_text(lead_data.get("firstName"))
    company_name = format_html_text(lead_data.get("companyName"))
    email = format_html_text(lead_data.get("email"))
    phone = format_html_text(lead_data.get("phoneNumber"))
    service = format_html_text(lead_data.get("selectService"))
    message = format_html_message(lead_data.get("message"))
    details_table = build_details_table(full_name, company_name, email, phone, service, message)

    logo_attachment = get_inline_logo_attachment()
    attachments = [logo_attachment] if logo_attachment else None
    logo_src = f"cid:{INLINE_LOGO_CID}" if logo_attachment else FALLBACK_LOGO_URL

    return {
        "first_name": first_name,
        "details_table": details_table,
        "service": service,
        "logo_src": logo_src,
        "attachments": attachments,
    }


def send_email(token, subject, html, recipients, cc=None, attachments=None):
    url = f"https://graph.microsoft.com/v1.0/users/{FROM_EMAIL}/sendMail"

    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    }

    message = {
        "subject": subject,
        "body": {
            "contentType": "HTML",
            "content": html,
        },
        "toRecipients": build_recipients(recipients),
        "ccRecipients": build_recipients(cc),
    }

    if attachments:
        message["attachments"] = attachments

    body = {"message": message}

    try:
        res = requests.post(
            url,
            headers=headers,
            json=body,
            timeout=REQUEST_TIMEOUT,
        )
    except requests.RequestException as exc:
        return f"Email Error: {exc}"

    if res.status_code != 202:
        return f"Email Error: {res.text}"

    return "Email Sent"


def send_lead_notifications(lead_data):
    started_at = perf_counter()

    try:
        token = get_token()
        context = build_lead_context(lead_data)

        admin_content = f"""
            <p style="margin:0 0 18px 0; font-size:15px; line-height:24px; color:#486581;">
                A new lead has been submitted through the website. The details are below.
            </p>
            {context["details_table"]}
            <p style="margin:0; font-size:14px; line-height:22px; color:#7b8794;">
                This notification was generated automatically from the lead form.
            </p>
        """

        admin_html = build_email_layout(
            "New Lead Notification",
            admin_content,
            context["logo_src"],
        )

        admin_status = send_email(
            token,
            "New Lead from Website",
            admin_html,
            [TO_EMAIL],
            CC_EMAIL,
            context["attachments"],
        )

        user_content = f"""
            <p style="margin:0 0 16px 0; font-size:15px; line-height:24px; color:#486581;">
                Dear {context["first_name"]},
            </p>
            <p style="margin:0 0 16px 0; font-size:15px; line-height:24px; color:#486581;">
                Thank you for contacting <strong>Dream IT Consulting Services Pvt. Ltd.</strong>.
            </p>
            <p style="margin:0 0 22px 0; font-size:15px; line-height:24px; color:#486581;">
                We have received your request regarding <strong>{context["service"]}</strong>.
                Our team will review it and get back to you shortly.
            </p>
            <div style="margin:0 0 10px 0; font-size:16px; line-height:24px;
                font-weight:600; color:#102a43;">
                Submitted Details
            </div>
            {context["details_table"]}
            <p style="margin:0 0 18px 0; font-size:15px; line-height:24px; color:#486581;">
                If you have any questions, simply reply to this email and our team will assist you.
            </p>
            <p style="margin:0; font-size:15px; line-height:24px; color:#486581;">
                <strong>Regards,</strong><br>
                Dream IT Consulting Services Pvt. Ltd.<br>
                <a href="mailto:connect@dreamitcs.com"
                    style="color:#0b66c3; text-decoration:none;">connect@dreamitcs.com</a>
            </p>
        """

        user_html = build_email_layout(
            "Thank You for Reaching Out",
            user_content,
            context["logo_src"],
        )

        user_status = send_email(
            token,
            "Thank You for Contacting Dream IT",
            user_html,
            [lead_data.get("email")],
            attachments=context["attachments"],
        )

        logger.info(
            "Lead background processing finished in %.2fs | admin=%s | user=%s",
            perf_counter() - started_at,
            admin_status,
            user_status,
        )
    except Exception:
        logger.exception("Lead background processing failed")


@app.post("/lead")
def create_lead(lead: Lead, background_tasks: BackgroundTasks, request: Request):
    client_ip = get_client_ip(request)

    if not origin_allowed(request):
        logger.warning("Lead rejected from %s | reason=origin not allowed", client_ip)
        raise HTTPException(status_code=403, detail="Lead submission rejected.")

    if rate_limit_exceeded(
        f"ip:{client_ip}",
        LEAD_IP_RATE_LIMIT_MAX,
        LEAD_RATE_LIMIT_WINDOW_SECONDS,
    ):
        logger.warning("Lead rate limited by ip | ip=%s", client_ip)
        raise HTTPException(status_code=429, detail="Too many lead submissions.")

    lead_data, rejection_reason = validate_and_normalize_lead(lead)

    if rejection_reason:
        logger.warning(
            "Lead rejected from %s | email=%s | reason=%s",
            client_ip,
            getattr(lead, "email", ""),
            rejection_reason,
        )
        raise HTTPException(status_code=400, detail="Lead submission rejected.")

    if rate_limit_exceeded(
        f"email:{lead_data['email']}",
        LEAD_EMAIL_RATE_LIMIT_MAX,
        LEAD_RATE_LIMIT_WINDOW_SECONDS,
    ):
        logger.warning(
            "Lead rate limited by email | ip=%s | email=%s",
            client_ip,
            lead_data["email"],
        )
        raise HTTPException(status_code=429, detail="Too many lead submissions.")

    if duplicate_lead_exists(lead_data):
        logger.info(
            "Duplicate lead ignored | ip=%s | email=%s",
            client_ip,
            lead_data["email"],
        )
        return {
            "status": "accepted",
            "message": "Duplicate lead received. Recent notification already exists.",
            "admin_email": "skipped_duplicate",
            "user_email": "skipped_duplicate",
        }

    background_tasks.add_task(send_lead_notifications, lead_data)
    background_tasks.add_task(
        record_lead,
        lead_data,
        lead.subscribeToNewsletter,
        client_ip,
    )

    if lead.subscribeToNewsletter:
        full_name = " ".join(
            part for part in [lead_data.get("firstName"), lead_data.get("lastName")] if part
        )
        background_tasks.add_task(
            upsert_subscriber,
            lead_data["email"],
            full_name,
            "contact-form",
        )

    return {
        "status": "accepted",
        "message": "Lead received. Email processing queued in background.",
        "admin_email": "queued",
        "user_email": "queued",
    }


app.include_router(
    create_newsletter_router(
        email_re=EMAIL_RE,
        origin_allowed=origin_allowed,
        get_client_ip=get_client_ip,
        rate_limit_exceeded=rate_limit_exceeded,
        get_token=get_token,
        send_email=send_email,
        build_email_layout=build_email_layout,
        get_inline_logo_attachment=get_inline_logo_attachment,
        inline_logo_cid=INLINE_LOGO_CID,
        fallback_logo_url=FALLBACK_LOGO_URL,
    )
)
