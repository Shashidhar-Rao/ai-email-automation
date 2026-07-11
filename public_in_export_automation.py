"""
IN Export Lead Email Automation -- Xhipment
---------------------------------------------
Automates personalised B2B outreach for India Export Sales leads.

SHEET → POC MAPPING:
  Sheet "POC1"  → POC: POC1  <poc1@yourcompany.com>
  Sheet "POC2"    → POC: POC2    <poc2@yourcompany.com>
  Sheet "POC3"   → POC: POC3   <poc3@yourcompany.com>

EMAIL BEHAVIOUR:
  - Sent FROM: sender@yourcompany.com (Sender owns the Gmail OAuth token)
  - CC: respective POC on every outgoing email
  - Signed as: the POC (POC1 / POC2 / POC3)
  - Reply-To: sender@yourcompany.com
  - When lead replies: POC is auto-included via CC

SEQUENCE:
  - Initial email on first run for any pending lead
  - Follow up every 7 days (max 4 follow-ups)
  - Each send logs follow-up number + content to the sheet
  - Reply detected → flag for POC to take over manually
  - Opt-out detected → mark unsubscribed, never contact again
  - Max follow-ups with no reply → flag as NO RESPONSE

SHEET COLUMNS (auto-created if missing):
  name | email | company | role | notes | status |
  first_contact_date | last_contact_date | followup_count |
  email_sent | last_followup_body | flag

SETUP:
  1. pip install anthropic google-auth google-auth-oauthlib google-api-python-client
  2. Place credentials.json in this folder (OAuth Desktop app from Google Cloud Console)
     -- Must be authorised under sender@yourcompany.com
  3. Delete any existing token.json so it re-authenticates as Sender
  4. Run once -- browser opens, sign in as sender@yourcompany.com
  5. Schedule daily via Task Scheduler or cron

=============================================================================
CREDENTIALS QUICK REFERENCE
=============================================================================
1. ANTHROPIC_API_KEY -> console.anthropic.com -> API Keys
2. SPREADSHEET_ID    -> docs.google.com/spreadsheets/d/THIS_PART/edit
3. credentials.json  -> Google Cloud Console -> OAuth 2.0 Client ID -> Desktop app
                        Authorise as sender@yourcompany.com
=============================================================================
"""

import os
import re
import time
import base64
import logging
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

import anthropic
from dotenv import load_dotenv

load_dotenv()  # Load variables from .env file
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build

# =============================================================================
# CONFIGURATION
# =============================================================================

ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "")
SPREADSHEET_ID    = os.getenv("IN_EXPORT_SPREADSHEET_ID", "")

# Sheet name → POC name + email
# All emails are SENT from Sender but SIGNED and CC'd as the respective POC
SHEET_POC_MAP = {
    "POC1": {"name": "POC1",  "email": os.getenv("POC_HASSAN_EMAIL", "")},
    "POC2":   {"name": "POC2",    "email": os.getenv("POC_SAIF_EMAIL", "")},
    "POC3":  {"name": "POC3",   "email": os.getenv("POC_AMOGH_EMAIL", "")},
}

SHEET_TABS = list(SHEET_POC_MAP.keys())   # ["POC1", "POC2", "POC3"]

# Sender owns the Gmail OAuth -- all emails sent from his account
SENDER_NAME  = os.getenv("IN_EXPORT_SENDER_NAME", "Your Name")
SENDER_EMAIL = os.getenv("IN_EXPORT_SENDER_EMAIL", "")

YOUR_PRODUCT    = "Xhipment"
YOUR_VALUE_PROP = "helps Indian exporters ship faster, cheaper and more reliably to global markets"

# Emails to NEVER contact
SKIP_EMAILS = {
    # "example@skip.com",
}

FOLLOWUP_INTERVAL_DAYS = 7
MAX_FOLLOWUPS          = 4

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.readonly",
]

# Sheet column names (must match headers exactly, case-insensitive)
COL_NAME               = "name"
COL_EMAIL              = "email"
COL_COMPANY            = "company"
COL_ROLE               = "role"
COL_NOTES              = "notes"
COL_STATUS             = "status"
COL_LAST_CONTACT       = "last_contact_date"
COL_FOLLOWUP_COUNT     = "followup_count"
COL_EMAIL_SENT         = "email_sent"
COL_LAST_FOLLOWUP      = "last_followup_body"
COL_FLAG               = "flag"
COL_FIRST_CONTACT_DATE = "first_contact_date"

# =============================================================================
# LOGGING
# =============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("in_export_automation.log", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)


# =============================================================================
# GOOGLE AUTH
# -- Must authenticate as sender@yourcompany.com
# -- Delete token_in_export.json to force re-login
# =============================================================================

TOKEN_FILE = "token_in_export.json"   # Separate token so it doesn't clash with US script

def get_google_services():
    creds = None
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0)
        with open(TOKEN_FILE, "w") as f:
            f.write(creds.to_json())
    sheets = build("sheets", "v4", credentials=creds)
    gmail  = build("gmail",  "v1", credentials=creds)
    return sheets, gmail


# =============================================================================
# HELPERS
# =============================================================================

GENERIC_DOMAINS = {
    "gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "aol.com",
    "icloud.com", "me.com", "mac.com", "proton.me", "protonmail.com",
    "163.com", "126.com", "qq.com", "foxmail.com", "yandex.com",
    "live.com", "msn.com", "gmx.de", "gmx.com", "web.de",
    "googlemail.com", "rediffmail.com", "yahoo.in", "yahoo.co.in",
}

def company_from_email(email_addr: str) -> str:
    try:
        domain = email_addr.split("@")[1].lower().strip()
        if domain in GENERIC_DOMAINS:
            return ""
        return domain.split(".")[0].capitalize()
    except Exception:
        return ""

def parse_emails(raw: str) -> list:
    parts = re.split(r"[,;\n]+", raw)
    return [
        p.strip() for p in parts
        if p.strip() and "@" in p and "." in p.split("@")[-1]
    ]

def _col_letter(index: int) -> str:
    result = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        result = chr(65 + rem) + result
    return result


# =============================================================================
# GOOGLE SHEETS HELPERS
# =============================================================================

def read_leads(sheets_service, sheet_name: str):
    result = sheets_service.spreadsheets().values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=sheet_name,
    ).execute()
    values = result.get("values", [])
    if not values:
        return [], []
    headers = [h.strip().lower() for h in values[0]]
    leads = []
    for i, row in enumerate(values[1:], start=2):
        while len(row) < len(headers):
            row.append("")
        lead = dict(zip(headers, row))
        lead["_row"] = i
        if not lead.get(COL_STATUS, "").strip():
            lead[COL_STATUS] = "pending"
        if not lead.get(COL_FOLLOWUP_COUNT, "").strip():
            lead[COL_FOLLOWUP_COUNT] = "0"
        leads.append(lead)
    return headers, leads


def ensure_columns(sheets_service, headers: list, sheet_name: str):
    required = [
        COL_STATUS, COL_LAST_CONTACT, COL_FOLLOWUP_COUNT,
        COL_EMAIL_SENT, COL_LAST_FOLLOWUP, COL_FLAG,
        COL_FIRST_CONTACT_DATE,
    ]
    added = []
    for col in required:
        if col not in headers:
            letter = _col_letter(len(headers))
            sheets_service.spreadsheets().values().update(
                spreadsheetId=SPREADSHEET_ID,
                range=f"{sheet_name}!{letter}1",
                valueInputOption="RAW",
                body={"values": [[col]]},
            ).execute()
            headers.append(col)
            added.append(col)
    if added:
        log.info(f"  Auto-created columns: {', '.join(added)}")


def update_lead(sheets_service, row_num: int, headers: list, updates: dict, sheet_name: str):
    for col in list(updates.keys()):
        if col not in headers:
            letter = _col_letter(len(headers))
            sheets_service.spreadsheets().values().update(
                spreadsheetId=SPREADSHEET_ID,
                range=f"{sheet_name}!{letter}1",
                valueInputOption="RAW",
                body={"values": [[col]]},
            ).execute()
            headers.append(col)
    data = []
    for col, value in updates.items():
        letter = _col_letter(headers.index(col))
        data.append({"range": f"{sheet_name}!{letter}{row_num}", "values": [[value]]})
    if data:
        sheets_service.spreadsheets().values().batchUpdate(
            spreadsheetId=SPREADSHEET_ID,
            body={"valueInputOption": "RAW", "data": data},
        ).execute()


# =============================================================================
# GMAIL SENDING
# -- From: sender@yourcompany.com
# -- CC: POC (POC1 / POC2 / POC3)
# -- Signed as: POC
# =============================================================================

def build_message(to_emails: list, poc: dict, subject: str, body: str) -> dict:
    import urllib.parse
    unsub_subject = urllib.parse.quote("Unsubscribe")
    unsub_body    = urllib.parse.quote("Unsubscribe")
    unsub_link    = f"mailto:{SENDER_EMAIL}?subject={unsub_subject}&body={unsub_body}"

    poc_name  = poc["name"]
    poc_email = poc["email"]
    signature = f"Best,\n{poc_name}\nXhipment"
    unsub_footer = f"\n\n---\nTo unsubscribe from these emails: {unsub_link}"

    plain_body = body + f"\n\n{signature}{unsub_footer}"

    html_body_escaped = (
        body
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\n", "<br>")
    )
    sig_escaped = signature.replace("\n", "<br>")
    html_body = f"""<html><body>
<p>{html_body_escaped}</p>
<p>{sig_escaped}</p>
<hr style="border:none;border-top:1px solid #eee;margin:20px 0">
<p style="font-size:11px;color:#999;">
  Don't want to receive these emails?
  <a href="{unsub_link}">Click here to unsubscribe</a>.
</p>
</body></html>"""

    msg = MIMEMultipart("alternative")
    msg["From"]     = f"{poc_name} <{SENDER_EMAIL}>"   # Displays POC name, sends via Sender
    msg["To"]       = ", ".join(to_emails)
    msg["CC"]       = poc_email                         # POC always CC'd
    msg["Subject"]  = subject
    msg["Reply-To"] = SENDER_EMAIL

    msg.attach(MIMEText(plain_body, "plain"))
    msg.attach(MIMEText(html_body,  "html"))
    return {"raw": base64.urlsafe_b64encode(msg.as_bytes()).decode()}


def send_email(gmail_service, to_emails: list, poc: dict, subject: str, body: str):
    message = build_message(to_emails, poc, subject, body)
    gmail_service.users().messages().send(userId="me", body=message).execute()
    log.info(f"  Sent to {', '.join(to_emails)} (CC: {poc['email']}): {subject}")


# =============================================================================
# CLAUDE EMAIL GENERATION
# -- India Export context: leads are buyers / importers in global markets
# -- POC signs each email
# =============================================================================

claude_client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

# IN Export case studies -- India exporters shipping to global markets
IN_EXPORT_CASE_STUDIES = [
    {
        "summary": "A Delhi toy exporter had 5,000+ units ready to ship but discovered labeling compliance failures before US customs clearance. Xhipment audited every SKU, reprinted and relabeled all units on-site. Result: cleared customs without incident and hit the seasonal window.",
        "quote": "Xhipment helped us relabel everything at the SKU level without losing time.",
        "best_for": ["toy", "games", "retail", "amazon", "fba", "compliance", "labeling", "usa", "export"],
    },
    {
        "summary": "An Indian auto parts manufacturer paid $35,000 per shipment in Section 301 tariffs (25%). Xhipment identified certain parts qualified for 0% duty when documented as industrial components. Result: duty dropped to $19,900, saving $120,000+ per month.",
        "quote": "We thought the 25% tariff was unavoidable. Xhipment found a compliant path that cut our duty costs significantly.",
        "best_for": ["auto", "industrial", "parts", "manufacturing", "tariff", "duty", "usa", "export", "engineering"],
    },
    {
        "summary": "A $50M Amazon textile brand sourcing from 3 factory clusters in India had containers at only 80% fill. Xhipment introduced origin consolidation at source bringing utilization to 98%. Result: $800 saved per container, $48,000 total savings in one quarter.",
        "quote": "We were paying for air gaps. With Xhipment we saved nearly $50K in just one quarter.",
        "best_for": ["textile", "apparel", "garments", "amazon", "fba", "fabric", "fashion", "export", "usa"],
    },
    {
        "summary": "A US importer coordinating 21 Indian shippers of FDA and PGA-regulated goods needed seamless customs clearance. Xhipment pre-filed all documentation and pre-cleared the container. Result: direct port-to-consignee delivery with zero delays and zero accessorial charges.",
        "quote": "With 21 shippers involved, a single error could have caused major delays. Xhipment got everything pre-cleared.",
        "best_for": ["fda", "food", "pharma", "health", "beauty", "regulated", "compliance", "export", "usa"],
    },
    {
        "summary": "A D2C baby monitor brand managed India-US exports alongside China-India and US-India returns with separate vendors causing fragmented accountability. Xhipment unified all three lanes. Result: faster turnarounds and single-point accountability across the entire supply chain.",
        "quote": "Having one partner manage our entire global supply chain has been a game-changer.",
        "best_for": ["d2c", "brand", "startup", "consumer electronics", "tech", "multi-country", "export", "returns"],
    },
    {
        "summary": "A US home brand sourcing from 14 Indian and Chinese suppliers faced fragmented shipments and doubled freight costs. Xhipment set up buyer's consolidation -- single FCL, deconsolidated to two US warehouses. Result: nearly 50% cost reduction.",
        "quote": "Xhipment turned 14 fragmented supplier shipments into one seamless import operation.",
        "best_for": ["home", "lifestyle", "decor", "furniture", "retail", "wholesale", "multi-supplier", "export"],
    },
    {
        "summary": "A $50M Amazon textile brand had a container impounded mid-transit due to a labeling error with $300,000 of inventory at risk. Xhipment transloaded salvageable goods, managed relabeling and cleared the shipment. Result: majority of cargo recovered with no sales disruption.",
        "quote": "It could have been a $300,000 write-off. Xhipment stepped in mid-transit and helped us recover most of the cargo.",
        "best_for": ["amazon", "fba", "compliance", "crisis", "customs", "labeling", "textile", "export"],
    },
    {
        "summary": "A $30M bedding brand shipped to 4-5 US distribution points creating fragmented timelines and high inland freight. Xhipment set up buyer's consolidation with transloading at their NJ facility. Result: lower international freight cost and consistent delivery windows.",
        "quote": "With Xhipment's buyer's consol and transloading in NJ, our US distribution is way more efficient.",
        "best_for": ["bedding", "home", "distribution", "wholesale", "retail", "export", "usa", "east coast"],
    },
]

FOLLOWUP_ANGLES = {
    1: "a friendly check-in focused on freight cost savings with a specific number from a real India export case",
    2: "a compliance and documentation angle -- mention pre-clearance, labeling audits, or duty savings",
    3: "an origin consolidation or container utilization angle -- specific stat on savings per container",
    4: "a final short note -- very low pressure, leave the door open, mention end-to-end India export coverage",
}


def pick_case_study(lead: dict, exclude: dict = None) -> dict:
    lead_text = " ".join([
        lead.get(COL_COMPANY, ""),
        lead.get(COL_ROLE, ""),
        lead.get(COL_NOTES, ""),
    ]).lower()
    candidates = [cs for cs in IN_EXPORT_CASE_STUDIES if cs != exclude]
    best, best_score = candidates[0], 0
    for cs in candidates:
        score = sum(1 for kw in cs["best_for"] if kw in lead_text)
        if score > best_score:
            best, best_score = cs, score
    return best


def generate_initial_email(lead: dict, poc: dict) -> tuple:
    cs    = pick_case_study(lead)
    notes = f"\nExtra context: {lead.get(COL_NOTES)}" if lead.get(COL_NOTES) else ""

    system_prompt = f"""You are {poc['name']}, an India Export specialist at Xhipment.
Xhipment {YOUR_VALUE_PROP}.
Write emails that are:
- Short (under 120 words)
- Personalised to the recipient's company and likely export pain points
- Grounded in real results from Xhipment case studies
- Conversational and human -- never templated or salesy
- Ending with a single soft call-to-action
Output the email body only. No subject line. No sign-off (added automatically)."""

    prompt = (
        f"Write a cold outreach email to:\n"
        f"Name: {lead.get(COL_NAME, 'there')}\n"
        f"Company: {lead.get(COL_COMPANY, 'their company')}\n"
        f"Role: {lead.get(COL_ROLE, 'their role')}{notes}\n\n"
        f"Use this real Xhipment case study as the hook:\n"
        f"Case study: {cs['summary']}\n"
        f"Client quote: '{cs['quote']}'\n\n"
        f"This lead is likely an Indian exporter or a global buyer sourcing from India. "
        f"Connect the case study naturally to their likely pain points "
        f"(freight costs, customs compliance, documentation, container utilization, delivery reliability). "
        f"Rules: under 120 words, sound human, no sign-off, no subject line, soft CTA."
    )
    resp = claude_client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=350,
        system=system_prompt,
        messages=[{"role": "user", "content": prompt}],
    )
    body = resp.content[0].text.strip()

    subj_resp = claude_client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=50,
        messages=[{"role": "user", "content": f"Write a short specific subject line for this cold outreach email (no quotes, no preamble):\n\n{body}"}],
    )
    subject = subj_resp.content[0].text.strip().strip('"')
    return subject, body


def generate_followup_email(lead: dict, poc: dict, followup_num: int, original_email: str, last_followup: str) -> tuple:
    rotation_cs = IN_EXPORT_CASE_STUDIES[(followup_num - 1) % len(IN_EXPORT_CASE_STUDIES)]
    context     = last_followup if last_followup else original_email
    angle       = FOLLOWUP_ANGLES.get(followup_num, "a brief follow-up with a different angle")

    system_prompt = f"""You are {poc['name']}, an India Export specialist at Xhipment.
Write a short follow-up email. Under 80 words. No sign-off. No subject line.
Sound human and direct. Reference one specific stat or result if it fits naturally."""

    prompt = (
        f"Following up with {lead.get(COL_NAME, 'this person')} at "
        f"{lead.get(COL_COMPANY, 'their company')} ({lead.get(COL_ROLE, 'their role')}). "
        f"No reply yet. This is follow-up #{followup_num} of {MAX_FOLLOWUPS}.\n\n"
        f"My last message:\n---\n{context}\n---\n\n"
        f"Write follow-up #{followup_num}: {angle}.\n\n"
        f"Fresh case study to reference if relevant:\n"
        f"Case study: {rotation_cs['summary']}\n"
        f"Client quote: '{rotation_cs['quote']}'\n\n"
        f"Rules: under 80 words, do NOT repeat anything from previous message, no sign-off, no subject line."
    )
    resp = claude_client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=250,
        system=system_prompt,
        messages=[{"role": "user", "content": prompt}],
    )
    body    = resp.content[0].text.strip()
    subject = f"Re: Quick follow-up -- Xhipment"
    return subject, body


# =============================================================================
# REPLY DETECTION
# =============================================================================

def check_for_reply(gmail_service, lead_emails: list, sent_after_date: str):
    """
    Returns:
      "unsubscribe" -- reply contains an opt-out phrase
      "reply"       -- reply exists but is not an opt-out
      False         -- no reply found
    """
    for addr in lead_emails:
        try:
            unsub = gmail_service.users().messages().list(
                userId="me",
                q=f"from:{addr} in:inbox after:{sent_after_date} unsubscribe",
                maxResults=1,
            ).execute()
            if unsub.get("messages"):
                return "unsubscribe"

            result = gmail_service.users().messages().list(
                userId="me",
                q=f"from:{addr} in:inbox after:{sent_after_date}",
                maxResults=1,
            ).execute()
            if result.get("messages"):
                return "reply"
        except Exception as e:
            log.warning(f"  Reply check failed for {addr}: {e}")
    return False


# =============================================================================
# INBOX OPT-OUT SCANNER
# =============================================================================

OPT_OUT_PHRASES = [
    "unsubscribe", "not interested", "no thanks", "no thank you",
    "please remove", "remove me", "stop emailing", "stop contacting",
    "don't contact", "do not contact", "don't email", "do not email",
    "take me off", "opt out", "opt-out", "not relevant", "not for us",
    "not a fit", "no longer interested", "wrong person", "wrong contact",
]


def get_message_body(gmail_service, message_id: str) -> str:
    try:
        msg = gmail_service.users().messages().get(
            userId="me", id=message_id, format="full"
        ).execute()
        payload = msg.get("payload", {})

        def extract_text(part):
            if part.get("mimeType") == "text/plain":
                data = part.get("body", {}).get("data", "")
                if data:
                    import base64 as b64
                    return b64.urlsafe_b64decode(data).decode("utf-8", errors="ignore")
            for sub in part.get("parts", []):
                r = extract_text(sub)
                if r:
                    return r
            return ""

        return extract_text(payload).lower()
    except Exception as e:
        log.warning(f"  Could not fetch message body {message_id}: {e}")
        return ""


def scan_inbox_for_opt_outs(sheets_service, gmail_service):
    log.info("--- Scanning inbox for opt-out replies ---")
    opt_out_count = 0

    email_to_lead = {}
    for sheet_name in SHEET_TABS:
        try:
            headers, leads = read_leads(sheets_service, sheet_name)
            for lead in leads:
                for addr in parse_emails(lead.get(COL_EMAIL, "").strip()):
                    email_to_lead[addr.lower()] = (sheet_name, lead["_row"], headers, lead)
        except Exception as e:
            log.warning(f"  Could not read '{sheet_name}' for opt-out scan: {e}")

    if not email_to_lead:
        log.info("  No leads found -- skipping opt-out scan.")
        return

    seen_ids        = set()
    opt_out_senders = {}

    for phrase in OPT_OUT_PHRASES:
        try:
            result = gmail_service.users().messages().list(
                userId="me",
                q=f'in:inbox "{phrase}" after:2026/01/01',
                maxResults=50,
            ).execute()
            for m in result.get("messages", []):
                mid = m["id"]
                if mid in seen_ids:
                    continue
                seen_ids.add(mid)
                meta = gmail_service.users().messages().get(
                    userId="me", id=mid, format="metadata",
                    metadataHeaders=["From"]
                ).execute()
                from_hdr = next(
                    (h["value"] for h in meta.get("payload", {}).get("headers", [])
                     if h["name"] == "From"), ""
                )
                match = re.search(r"<(.+?)>", from_hdr)
                sender = (match.group(1) if match else from_hdr).strip().lower()
                if sender and sender not in opt_out_senders:
                    body = get_message_body(gmail_service, mid)
                    if phrase in body:
                        opt_out_senders[sender] = phrase
                        log.info(f"  Opt-out from {sender} ('{phrase}')")
        except Exception as e:
            log.warning(f"  Gmail search failed for '{phrase}': {e}")

    for sender, phrase in opt_out_senders.items():
        if sender in email_to_lead:
            sheet_name, row_num, headers, lead = email_to_lead[sender]
            if lead.get(COL_STATUS, "").strip().lower() == "unsubscribed":
                continue
            log.info(f"  Marking {sender} unsubscribed in '{sheet_name}' row {row_num}")
            update_lead(sheets_service, row_num, headers, {
                COL_STATUS: "unsubscribed",
                COL_FLAG:   f"OPT-OUT DETECTED ('{phrase}') -- Do not contact again",
            }, sheet_name)
            opt_out_count += 1

    log.info(f"--- Opt-out scan complete: {opt_out_count} lead(s) marked ---")


# =============================================================================
# PER-SHEET PROCESSING
# =============================================================================

def process_sheet(sheets_service, gmail_service, sheet_name: str, poc: dict, today, stats: dict):
    log.info(f"--- Processing sheet: '{sheet_name}' (POC: {poc['name']}) ---")
    headers, leads = read_leads(sheets_service, sheet_name)

    if not leads:
        log.warning(f"  No leads in '{sheet_name}', skipping.")
        return

    ensure_columns(sheets_service, headers, sheet_name)
    log.info(f"  {len(leads)} leads loaded")

    for lead in leads:
        name      = lead.get(COL_NAME, "Lead").strip()
        raw_email = lead.get(COL_EMAIL, "").strip()
        emails    = parse_emails(raw_email)

        # Derive company from email domain if missing
        if not lead.get(COL_COMPANY, "").strip() and emails:
            lead[COL_COMPANY] = company_from_email(emails[0])

        status           = lead.get(COL_STATUS, "pending").strip().lower()
        last_contact_str = lead.get(COL_LAST_CONTACT, "").strip()
        followup_count   = int(lead.get(COL_FOLLOWUP_COUNT, "0") or "0")
        original_email   = lead.get(COL_EMAIL_SENT, "").strip()
        last_followup    = lead.get(COL_LAST_FOLLOWUP, "").strip()
        current_flag     = lead.get(COL_FLAG, "").strip()
        first_contact_str = lead.get(COL_FIRST_CONTACT_DATE, "").strip() or last_contact_str

        # ── Skip checks ───────────────────────────────────────────────────────
        if not emails:
            log.warning(f"  {name} -- no valid email, skipping.")
            stats["skipped"] += 1
            continue

        if any(e.lower() in SKIP_EMAILS for e in emails):
            log.info(f"  {name} -- on blocklist, skipping.")
            stats["skipped"] += 1
            continue

        if status in ("unsubscribed", "done", "replied", "no_response"):
            stats["skipped"] += 1
            continue

        if "NO RESPONSE" in current_flag or "REPLY DETECTED" in current_flag:
            stats["skipped"] += 1
            continue

        try:
            # ── INITIAL OUTREACH ──────────────────────────────────────────────
            if status in ("pending", "", "new"):
                log.info(f"  [INITIAL] {name} ({', '.join(emails)}) via {poc['name']}")
                subject, body = generate_initial_email(lead, poc)
                send_email(gmail_service, emails, poc, subject, body)
                update_lead(sheets_service, lead["_row"], headers, {
                    COL_STATUS:             "sent",
                    COL_LAST_CONTACT:       str(today),
                    COL_FIRST_CONTACT_DATE: str(today),
                    COL_EMAIL_SENT:         f"[Follow-up 0 | {today}]\n{body}",
                    COL_FOLLOWUP_COUNT:     "0",
                    COL_FLAG:               f"Initial email sent {today} by {poc['name']}",
                }, sheet_name)
                stats["sent"] += 1

            # ── FOLLOW-UP SEQUENCE ────────────────────────────────────────────
            elif status in ("sent", "following_up") and last_contact_str:
                last_contact = datetime.strptime(last_contact_str, "%Y-%m-%d").date()
                days_since   = (today - last_contact).days

                if days_since < FOLLOWUP_INTERVAL_DAYS:
                    log.info(f"  {name} -- next follow-up in {FOLLOWUP_INTERVAL_DAYS - days_since} day(s)")
                    continue

                log.info(f"  Checking for reply from {name} (after {first_contact_str or today})...")
                reply_status = check_for_reply(gmail_service, emails, first_contact_str or str(today))

                if reply_status == "unsubscribe":
                    log.info(f"  [UNSUBSCRIBED] {name}")
                    update_lead(sheets_service, lead["_row"], headers, {
                        COL_STATUS: "unsubscribed",
                        COL_FLAG:   f"UNSUBSCRIBED -- Do not contact again",
                    }, sheet_name)
                    stats["flagged_reply"] += 1
                    continue

                elif reply_status == "reply":
                    log.info(f"  [REPLY DETECTED] {name} -- flagging for {poc['name']} to take over")
                    update_lead(sheets_service, lead["_row"], headers, {
                        COL_STATUS: "replied",
                        COL_FLAG:   f"REPLY DETECTED -- {poc['name']} to take over manually",
                    }, sheet_name)
                    stats["flagged_reply"] += 1
                    continue

                if followup_count >= MAX_FOLLOWUPS:
                    log.info(f"  [NO RESPONSE] {name} -- {MAX_FOLLOWUPS} follow-ups, no reply.")
                    update_lead(sheets_service, lead["_row"], headers, {
                        COL_STATUS: "no_response",
                        COL_FLAG:   f"NO RESPONSE after {MAX_FOLLOWUPS} follow-ups -- {poc['name']} to review",
                    }, sheet_name)
                    stats["flagged_no_response"] += 1
                    continue

                # Send next follow-up
                next_num = followup_count + 1
                log.info(f"  [FOLLOW-UP {next_num}/{MAX_FOLLOWUPS}] {name} via {poc['name']}")
                subject, body = generate_followup_email(lead, poc, next_num, original_email, last_followup)
                send_email(gmail_service, emails, poc, subject, body)

                # Append follow-up content to email_sent log
                existing_log = lead.get(COL_EMAIL_SENT, "").strip()
                updated_log  = f"{existing_log}\n\n[Follow-up {next_num} | {today}]\n{body}"

                update_lead(sheets_service, lead["_row"], headers, {
                    COL_STATUS:         "following_up",
                    COL_LAST_CONTACT:   str(today),
                    COL_FOLLOWUP_COUNT: str(next_num),
                    COL_LAST_FOLLOWUP:  body,
                    COL_EMAIL_SENT:     updated_log,
                    COL_FLAG:           f"Follow-up {next_num}/{MAX_FOLLOWUPS} sent {today} by {poc['name']}",
                }, sheet_name)
                stats["followups"] += 1

            time.sleep(10)

        except Exception as e:
            log.error(f"  ERROR processing {name}: {e}")
            stats["errors"] += 1
            continue

    log.info(f"--- '{sheet_name}' done ---")


# =============================================================================
# ENTRY POINT
# =============================================================================

def run_automation():
    log.info("=== IN Export email automation started ===")
    sheets_service, gmail_service = get_google_services()
    today = datetime.today().date()
    stats = {
        "sent": 0, "followups": 0,
        "flagged_reply": 0, "flagged_no_response": 0,
        "skipped": 0, "errors": 0,
    }

    # Scan inbox for opt-outs BEFORE sending anything
    try:
        scan_inbox_for_opt_outs(sheets_service, gmail_service)
    except Exception as e:
        log.error(f"Opt-out scan failed: {e}")

    # Process each sheet with its respective POC
    for sheet_name, poc in SHEET_POC_MAP.items():
        try:
            process_sheet(sheets_service, gmail_service, sheet_name, poc, today, stats)
        except Exception as e:
            log.error(f"Fatal error on sheet '{sheet_name}': {e}")

    log.info("=== All sheets complete ===")
    log.info(
        f"  Sent: {stats['sent']}  | Follow-ups: {stats['followups']}  | "
        f"Reply flags: {stats['flagged_reply']}  | "
        f"No-response flags: {stats['flagged_no_response']}  | "
        f"Skipped: {stats['skipped']}  | Errors: {stats['errors']}"
    )


if __name__ == "__main__":
    run_automation()
