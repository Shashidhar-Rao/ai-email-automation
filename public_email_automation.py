"""
Lead Email Automation with Claude AI + Gmail
---------------------------------------------------------
SEQUENCE LOGIC:
  - Initial email sent on first run for any new lead
  - If no reply: follow up 4 times, every 7 days
  - If lead replies at any point: stop all automation, flag for manual review
  - After 4 follow-ups with no reply: flag as NO RESPONSE for manual review
  - All follow-ups use real case studies, each with a fresh angle

GMAIL LIMITS (Google Workspace account):
  - your@email.com = 2,000 emails/day

EMAIL HEADERS:
  - From: Your Name <your@email.com>
  - No CC on outgoing emails
  - When lead replies: cs@yourcompany.com is auto-added to CC via Mail-Reply-To

Requirements:
    pip install anthropic google-auth google-auth-oauthlib google-api-python-client

Run once daily via Task Scheduler.

=============================================================================
CREDENTIALS QUICK REFERENCE
=============================================================================
1. ANTHROPIC_API_KEY -> console.anthropic.com -> API Keys -> Create Key
2. SPREADSHEET_ID    -> Google Sheet URL: docs.google.com/spreadsheets/d/THIS_PART
3. credentials.json  -> Google Cloud Console -> OAuth 2.0 Client ID -> Desktop app
=============================================================================
"""

import os
import time
import base64
import logging
from datetime import datetime, timedelta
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
SPREADSHEET_ID    = os.getenv("SPREADSHEET_ID", "")

SHEET_TABS = [
    "B2B Cold",           # US Importers
    "Vietnam Export",     # Vietnam exporters
    "Amazon UK Sellers",  # Amazon UK sellers
]

SENDER_NAME    = "Your Name"
SENDER_EMAIL   = os.getenv("SENDER_EMAIL", "")
REPLY_CC_EMAIL = os.getenv("REPLY_CC_EMAIL", "")   # Auto-added to CC when lead replies

# Emails to NEVER contact -- no initial email, no follow-ups
SKIP_EMAILS = {
    "vpeters@finishline.com",
}

YOUR_PRODUCT    = os.getenv("YOUR_PRODUCT", "YourCompany")
YOUR_VALUE_PROP = "helps businesses streamline cross-border shipping and cut logistics costs"

FOLLOWUP_INTERVAL_DAYS = 7    # Days between every follow-up
MAX_FOLLOWUPS          = 4    # Stop and flag after this many unanswered follow-ups

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.readonly",
]

# Sheet columns
COL_NAME           = "name"
COL_EMAIL          = "email"
COL_COMPANY        = "company"
COL_ROLE           = "role"
COL_NOTES          = "notes"
COL_STATUS         = "status"
COL_LAST_CONTACT   = "last_contact_date"   # stored as YYYY-MM-DD
COL_FOLLOWUP_COUNT = "followup_count"
COL_EMAIL_SENT     = "email_sent"
COL_LAST_FOLLOWUP  = "last_followup_body"
COL_FLAG               = "flag"
COL_FIRST_CONTACT_DATE = "first_contact_date"  # Pre-filled for existing contacts; auto-set on first send

# =============================================================================
# LOGGING
# =============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("automation.log", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)


# =============================================================================
# GOOGLE AUTH
# =============================================================================

def get_google_services():
    creds = None
    if os.path.exists("token.json"):
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0)
        with open("token.json", "w") as f:
            f.write(creds.to_json())
    sheets = build("sheets", "v4", credentials=creds)
    gmail  = build("gmail",  "v1", credentials=creds)
    return sheets, gmail


# =============================================================================
# GMAIL SENDING
# =============================================================================

GENERIC_DOMAINS = {
    "gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "aol.com",
    "icloud.com", "me.com", "mac.com", "proton.me", "protonmail.com",
    "163.com", "126.com", "qq.com", "foxmail.com", "yandex.com",
    "live.com", "msn.com", "gmx.de", "gmx.com", "web.de",
    "googlemail.com", "comcast.net", "sbcglobal.net", "att.net",
    "verizon.net", "earthlink.net", "shaw.ca", "bell.net",
}

def company_from_email(email_addr: str) -> str:
    """
    Derive a readable company name from an email domain.
    Returns empty string if the domain is generic (gmail, yahoo, etc.)
    Example: john@acmecorp.com -> "Acmecorp"
             john@doe.gmail.com  -> ""
    """
    try:
        domain = email_addr.split("@")[1].lower().strip()
        if domain in GENERIC_DOMAINS:
            return ""
        # Strip common TLDs and capitalise the main domain word
        base = domain.split(".")[0]
        return base.capitalize()
    except Exception:
        return ""


def parse_emails(raw: str) -> list:
    """
    Parse one or multiple email addresses from a single cell.
    Handles these formats:
      single:    john@company.com
      comma:     john@company.com, jane@company.com
      semicolon: john@company.com; jane@company.com
      newline:   john@company.com\njane@company.com
    Returns a list of clean email strings.
    """
    import re
    # Split on comma, semicolon, or newline
    parts = re.split(r"[,;\n]+", raw)
    emails = []
    for part in parts:
        clean = part.strip()
        # Basic validation -- must contain @ and a dot after it
        if clean and "@" in clean and "." in clean.split("@")[-1]:
            emails.append(clean)
    return emails


def build_message(to_emails: list, to_name: str, subject: str, body: str) -> dict:
    """
    Build outgoing email to one or more recipients.
    Multiple emails in one cell are all added to the To field.
    No CC on outgoing -- cs@yourcompany.com is auto-added via Mail-Reply-To when lead replies.
    Includes a mailto unsubscribe link that pre-fills a reply with "Unsubscribe".
    """
    import urllib.parse
    unsub_subject = urllib.parse.quote("Unsubscribe")
    unsub_body    = urllib.parse.quote("Unsubscribe")
    unsub_link    = f"mailto:{SENDER_EMAIL}?subject={unsub_subject}&body={unsub_body}"

    signature     = f"Best,\n{SENDER_NAME}\n{YOUR_PRODUCT}"
    unsub_footer  = f"\n\n---\nTo unsubscribe from these emails, click here: {unsub_link}"

    # Plain text version
    plain_body = body + f"\n\n{signature}{unsub_footer}"

    # HTML version -- clickable unsubscribe link
    html_body_escaped = body.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br>")
    sig_escaped       = signature.replace("\n", "<br>")
    html_body = f"""<html><body>
<p>{html_body_escaped}</p>
<p>{sig_escaped}</p>
<hr style="border:none;border-top:1px solid #eee;margin:20px 0">
<p style="font-size:11px;color:#999;">
  Don't want to receive these emails?
  <a href="{unsub_link}">Click here to unsubscribe</a>
  (sends a reply email with the word "Unsubscribe").
</p>
</body></html>"""

    msg = MIMEMultipart("alternative")
    msg["From"]          = f"{SENDER_NAME} <{SENDER_EMAIL}>"
    msg["To"]            = ", ".join(to_emails)
    msg["Subject"]       = subject
    msg["Reply-To"]      = SENDER_EMAIL
    msg["Mail-Reply-To"] = f"{SENDER_EMAIL}, {REPLY_CC_EMAIL}"

    # Attach plain first, HTML second (email clients prefer the last part)
    msg.attach(MIMEText(plain_body, "plain"))
    msg.attach(MIMEText(html_body,  "html"))
    return {"raw": base64.urlsafe_b64encode(msg.as_bytes()).decode()}


def send_email(gmail_service, to_emails: list, to_name: str, subject: str, body: str):
    """Send to all email addresses for this lead."""
    sent = gmail_service.users().messages().send(
        userId="me",
        body=build_message(to_emails, to_name, subject, body),
    ).execute()
    log.info(f"  Sent -> {to_name} <{', '.join(to_emails)}> | ID: {sent['id']}")
    return sent


# =============================================================================
# REPLY DETECTION
# =============================================================================

def check_for_reply(gmail_service, lead_emails: list, sent_after_date: str):
    """
    Check for replies received AFTER the initial email was sent.
    Returns:
      "unsubscribe" -- if any reply contains the word "unsubscribe"
      "reply"       -- if a reply exists but is not an unsubscribe
      False         -- no reply found
    """
    for addr in lead_emails:
        try:
            # First check for unsubscribe replies specifically
            unsub_result = gmail_service.users().messages().list(
                userId="me",
                q=f"from:{addr} in:inbox after:{sent_after_date} unsubscribe",
                maxResults=1,
            ).execute()
            if unsub_result.get("messages"):
                log.info(f"  Unsubscribe reply from {addr}")
                return "unsubscribe"

            # Then check for any reply
            result = gmail_service.users().messages().list(
                userId="me",
                q=f"from:{addr} in:inbox after:{sent_after_date}",
                maxResults=1,
            ).execute()
            if result.get("messages"):
                log.info(f"  Reply found from {addr} after {sent_after_date}")
                return "reply"
        except Exception as e:
            log.warning(f"  Reply check failed for {addr}: {e}")
    return False


# =============================================================================
# GOOGLE SHEETS HELPERS
# =============================================================================

def _col_letter(index: int) -> str:
    result = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        result = chr(65 + rem) + result
    return result


def read_leads(sheets_service, sheet_name: str):
    result = sheets_service.spreadsheets().values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=sheet_name,
    ).execute()
    values = result.get("values", [])
    if not values:
        return [], []

    headers = [h.strip().lower() for h in values[0]]
    leads   = []
    for i, row in enumerate(values[1:], start=2):
        while len(row) < len(headers):
            row.append("")
        lead = dict(zip(headers, row))
        lead["_row"] = i
        # Blank status = new lead, treat as pending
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
# CLAUDE EMAIL GENERATION
# =============================================================================

claude = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

SYSTEM_PROMPT = f"""You are {SENDER_NAME}, an outreach specialist for {YOUR_PRODUCT}.
Write emails that are:
- Short (initial: under 120 words; follow-ups: under 80 words)
- Personalised to the recipient's company and role
- Grounded in real results from your own case studies
- Conversational and human -- never templated or salesy
- Ending with a single soft call-to-action
Output the email body only. No subject line. No sign-off (added automatically).
"""

CASE_STUDIES = [
    {
        "summary": "A $100M bedding brand routed all imports through a single Florida port causing slow Amazon FC fulfillment. [YourCompany] diversified their port strategy across Houston, Savannah and West Coast terminals. Result: 70% reduction in last-mile delivery costs.",
        "quote": "We cut last-mile delivery costs by 70 percent and gained a lot more flexibility.",
        "best_for": ["bedding", "home", "amazon", "fba", "fulfillment", "retail", "ecommerce", "d2c", "import", "distribution"],
    },
    {
        "summary": "A $50M Amazon textile brand sourcing from 3 factory clusters in India had containers at only 80% fill. [YourCompany] introduced origin consolidation bringing utilization to 98%. Result: $800 saved per container, $48,000 total savings in one quarter.",
        "quote": "We were paying for air gaps. With [YourCompany] we saved nearly $50K in just one quarter.",
        "best_for": ["textile", "amazon", "fba", "india", "sourcing", "apparel", "home goods", "ecommerce", "brand"],
    },
    {
        "summary": "A US home brand sourcing from 14 suppliers across China faced fragmented shipments and doubled freight costs. [YourCompany] set up buyer's consolidation -- single FCL, deconsolidated to two US warehouses. Result: nearly 50% cost reduction.",
        "quote": "[YourCompany] turned 14 fragmented supplier shipments into one seamless import operation.",
        "best_for": ["retail", "china", "sourcing", "home", "lifestyle", "import", "wholesale", "multi-supplier"],
    },
    {
        "summary": "An Indian auto parts manufacturer paid $35,000 per shipment in Section 301 tariffs (25%). [YourCompany] identified certain parts qualified for 0% duty when documented as industrial. Result: duty dropped to $19,900 saving $120,000+ per month.",
        "quote": "We thought the 25% tariff was unavoidable. [YourCompany] found a compliant path that cut our duty costs significantly.",
        "best_for": ["auto", "industrial", "parts", "manufacturing", "tariff", "duty", "compliance", "import", "india"],
    },
    {
        "summary": "A $50M Amazon textile brand had a container impounded mid-transit due to a labeling error with $300,000 in inventory at risk. [YourCompany] transloaded salvageable goods, managed relabeling and cleared the shipment. Result: majority of cargo recovered.",
        "quote": "It could have been a $300,000 write-off. [YourCompany] stepped in mid-transit and helped us recover most of the cargo.",
        "best_for": ["compliance", "customs", "textile", "amazon", "fba", "labeling", "crisis", "import"],
    },
    {
        "summary": "A US importer sourcing from India, UK and Germany was paying high per-CBM LCL rates. [YourCompany] designed a multi-origin consolidation model. Result: 25% reduction in freight cost per CBM, tighter delivery windows.",
        "quote": "[YourCompany] helped us cut our freight cost per CBM by 25 percent. Our supply chain is leaner and more predictable.",
        "best_for": ["lcl", "consolidation", "multi-origin", "import", "retail", "wholesale", "distribution", "uk", "germany", "india"],
    },
    {
        "summary": "A US importer coordinated a buyer's consolidation with 21 shippers of FDA and PGA-regulated goods. [YourCompany] pre-filed all documentation and pre-cleared the container. Result: direct port-to-consignee with zero delays and zero accessorial charges.",
        "quote": "With 21 shippers involved a single error could have caused major delays. [YourCompany] got everything pre-cleared.",
        "best_for": ["fda", "regulated", "food", "pharma", "health", "beauty", "consumer goods", "compliance", "import"],
    },
    {
        "summary": "A D2C baby monitor brand managed logistics across China-India, India-US and US-India returns with separate vendors. [YourCompany] unified all three lanes under one platform. Result: faster turnarounds, single-point accountability.",
        "quote": "Having one partner manage our entire global supply chain has been a game-changer.",
        "best_for": ["d2c", "baby", "consumer electronics", "tech", "brand", "multi-country", "returns", "reverse logistics", "startup"],
    },
    {
        "summary": "A Delhi toy exporter had 5,000+ units ready to ship but discovered labeling compliance failures. [YourCompany] audited every SKU, reprinted and relabeled all units on-site. Result: cleared customs without incident, hit the seasonal window.",
        "quote": "[YourCompany] helped us relabel everything at the SKU level without losing time.",
        "best_for": ["toy", "games", "export", "india", "retail", "compliance", "labeling", "amazon", "fba"],
    },
    {
        "summary": "A $30M bedding brand shipped separately to 4-5 US distribution points creating fragmented timelines and high inland freight. [YourCompany] set up buyer's consolidation with transloading at their NJ facility. Result: lower international freight, consistent delivery.",
        "quote": "With [YourCompany]'s buyer's consol and transloading in NJ our US distribution is way more efficient.",
        "best_for": ["bedding", "home", "distribution", "wholesale", "retail", "import", "new jersey", "east coast"],
    },
]


def pick_case_study(lead: dict, exclude: dict = None) -> dict:
    lead_text  = " ".join([
        lead.get(COL_COMPANY, ""),
        lead.get(COL_ROLE, ""),
        lead.get(COL_NOTES, ""),
    ]).lower()
    candidates = [cs for cs in CASE_STUDIES if cs != exclude]
    best, best_score = candidates[0], 0
    for cs in candidates:
        score = sum(1 for kw in cs["best_for"] if kw in lead_text)
        if score > best_score:
            best, best_score = cs, score
    return best


FOLLOWUP_ANGLES = {
    1: "a friendly check-in focused on multi-supplier consolidation or freight cost savings with a specific number",
    2: "a tariff/duty angle -- reference the $120K/month saving through compliant HTS reclassification",
    3: "a compliance and customs angle -- mention FDA pre-clearance or the 21-shipper consolidation story",
    4: "a final short note -- very low pressure, leave the door open, mention end-to-end US import coverage",
}


def generate_initial_email(lead: dict) -> tuple:
    cs    = pick_case_study(lead)
    notes = f"\nExtra context: {lead.get(COL_NOTES)}" if lead.get(COL_NOTES) else ""
    prompt = (
        f"Write a cold outreach email to:\n"
        f"Name: {lead.get(COL_NAME, 'there')}\n"
        f"Company: {lead.get(COL_COMPANY, 'their company')}\n"
        f"Role: {lead.get(COL_ROLE, 'their role')}{notes}\n\n"
        f"Use this real case study as the hook:\n"
        f"Case study: {cs['summary']}\n"
        f"Client quote: '{cs['quote']}'\n\n"
        f"This lead is a US importer or retail brand sourcing from overseas suppliers.\n"
        f"Rules: under 120 words, reference the specific result naturally, "
        f"connect it to a US importer's pain points (freight costs, supplier coordination, customs, fulfillment), "
        f"end with a soft CTA, sound human, no sign-off, no subject line."
    )
    resp = claude.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=350,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": prompt}],
    )
    body = resp.content[0].text.strip()

    subj_resp = claude.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=50,
        messages=[{"role": "user", "content": f"Write a short specific subject line for this cold email (no quotes):\n\n{body}"}],
    )
    return subj_resp.content[0].text.strip(), body


def generate_followup_email(lead: dict, followup_num: int, original_email: str, last_followup: str) -> tuple:
    rotation_cs = CASE_STUDIES[(followup_num - 1) % len(CASE_STUDIES)]
    context     = last_followup if last_followup else original_email
    prompt = (
        f"Following up with {lead.get(COL_NAME, 'this person')} at "
        f"{lead.get(COL_COMPANY, 'their company')} ({lead.get(COL_ROLE, 'their role')}). "
        f"No reply yet. This is follow-up #{followup_num} of {MAX_FOLLOWUPS}.\n\n"
        f"My last message:\n---\n{context}\n---\n\n"
        f"Write follow-up #{followup_num}: {FOLLOWUP_ANGLES.get(followup_num, 'a brief follow-up')}.\n\n"
        f"Fresh case study to reference:\n"
        f"Case study: {rotation_cs['summary']}\n"
        f"Client quote: '{rotation_cs['quote']}'\n\n"
        f"Rules: under 80 words, do NOT repeat anything from previous message, "
        f"reference a specific stat if it fits, no sign-off, no subject line."
    )
    resp = claude.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=250,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": prompt}],
    )
    return f"Re: Quick follow-up -- {YOUR_PRODUCT}", resp.content[0].text.strip()


# =============================================================================
# PER-SHEET PROCESSING
# =============================================================================

def process_sheet(sheets_service, gmail_service, sheet_name: str, today, stats: dict):
    log.info(f"--- Processing sheet: '{sheet_name}' ---")
    headers, leads = read_leads(sheets_service, sheet_name)

    if not leads:
        log.warning(f"  No leads in '{sheet_name}', skipping.")
        return

    ensure_columns(sheets_service, headers, sheet_name)

    for lead in leads:
        name             = lead.get(COL_NAME, "Lead")
        raw_email        = lead.get(COL_EMAIL, "").strip()
        emails           = parse_emails(raw_email)   # handles 1 or multiple addresses
        # Use sheet company column; fall back to domain-derived name for non-generic emails
        _sheet_company   = lead.get(COL_COMPANY, "").strip()
        if not _sheet_company and emails:
            _sheet_company = company_from_email(emails[0])
        lead[COL_COMPANY] = _sheet_company   # inject back so prompts pick it up
        status           = lead.get(COL_STATUS, "pending").strip().lower()
        last_contact_str = lead.get(COL_LAST_CONTACT, "").strip()
        followup_count   = int(lead.get(COL_FOLLOWUP_COUNT, "0") or "0")
        original_email   = lead.get(COL_EMAIL_SENT, "").strip()
        last_followup    = lead.get(COL_LAST_FOLLOWUP, "").strip()
        current_flag      = lead.get(COL_FLAG, "").strip()
        # first_contact_date: pre-filled for existing contacts; falls back to last_contact_date
        first_contact_str = lead.get(COL_FIRST_CONTACT_DATE, "").strip() or last_contact_str

        # ── Skip checks ───────────────────────────────────────────────────────
        if not emails:
            log.warning(f"  {name} -- no valid email address found, skipping.")
            stats["skipped"] += 1
            continue

        # Blocklisted -- never contact
        if any(e.lower() in SKIP_EMAILS for e in emails):
            log.info(f"  {name} <{', '.join(emails)}> -- on blocklist, skipping.")
            stats["skipped"] += 1
            continue

        # Already fully resolved -- do not touch
        if status in ("unsubscribed", "done", "replied", "no_response"):
            stats["skipped"] += 1
            continue

        # Flagged for manual review -- do not touch
        if "NO RESPONSE" in current_flag or "REPLY DETECTED" in current_flag:
            stats["skipped"] += 1
            continue

        try:

            # ── INITIAL OUTREACH ──────────────────────────────────────────────
            if status in ("pending", "", "new"):
                log.info(f"  [INITIAL] {name} ({', '.join(emails)})")
                subject, body = generate_initial_email(lead)
                send_email(gmail_service, emails, name, subject, body)
                update_lead(sheets_service, lead["_row"], headers, {
                    COL_STATUS:             "sent",
                    COL_LAST_CONTACT:       str(today),
                    COL_FIRST_CONTACT_DATE: str(today),
                    COL_EMAIL_SENT:         f"[Initial | {today}]\n{body}",
                    COL_FOLLOWUP_COUNT:     "0",
                    COL_FLAG:               f"Initial email sent {today}",
                }, sheet_name)
                stats["sent"] += 1

            # ── FOLLOW-UP SEQUENCE ────────────────────────────────────────────
            elif status in ("sent", "following_up") and last_contact_str:
                last_contact = datetime.strptime(last_contact_str, "%Y-%m-%d").date()
                days_since   = (today - last_contact).days

                # Not yet time for the next follow-up
                if days_since < FOLLOWUP_INTERVAL_DAYS:
                    days_remaining = FOLLOWUP_INTERVAL_DAYS - days_since
                    log.info(f"  {name} -- next follow-up in {days_remaining} day(s)")
                    continue

                # Only flag replied if email received AFTER initial outreach date
                log.info(f"  Checking for reply from {name} (after {first_contact_str or today})...")
                reply_status = check_for_reply(gmail_service, emails, first_contact_str or str(today))
                if reply_status == "unsubscribe":
                    log.info(f"  [UNSUBSCRIBED] {name} -- removing from sequence.")
                    update_lead(sheets_service, lead["_row"], headers, {
                        COL_STATUS: "unsubscribed",
                        COL_FLAG:   "UNSUBSCRIBED -- Do not contact again",
                    }, sheet_name)
                    stats["flagged_reply"] += 1
                    continue
                elif reply_status == "reply":
                    log.info(f"  [REPLY DETECTED] {name} -- stopping sequence, flagging for manual review.")
                    update_lead(sheets_service, lead["_row"], headers, {
                        COL_STATUS: "replied",
                        COL_FLAG:   "REPLY DETECTED -- Take over manually, no more automated emails",
                    }, sheet_name)
                    stats["flagged_reply"] += 1
                    continue

                # All 4 follow-ups sent, still no reply -- flag and stop
                if followup_count >= MAX_FOLLOWUPS:
                    log.info(f"  [NO RESPONSE] {name} -- {MAX_FOLLOWUPS} follow-ups with no reply. Flagging.")
                    update_lead(sheets_service, lead["_row"], headers, {
                        COL_STATUS: "no_response",
                        COL_FLAG:   f"NO RESPONSE after {MAX_FOLLOWUPS} follow-ups -- Review needed",
                    }, sheet_name)
                    stats["flagged_no_response"] += 1
                    continue

                # Send next follow-up
                next_num = followup_count + 1
                log.info(f"  [FOLLOW-UP {next_num}/{MAX_FOLLOWUPS}] {name}")
                subject, body = generate_followup_email(lead, next_num, original_email, last_followup)
                send_email(gmail_service, emails, name, subject, body)
                existing_log = lead.get(COL_EMAIL_SENT, "").strip()
                updated_log  = f"{existing_log}\n\n[Follow-up {next_num} | {today}]\n{body}"
                update_lead(sheets_service, lead["_row"], headers, {
                    COL_STATUS:         "following_up",
                    COL_LAST_CONTACT:   str(today),
                    COL_FOLLOWUP_COUNT: str(next_num),
                    COL_LAST_FOLLOWUP:  body,
                    COL_EMAIL_SENT:     updated_log,
                    COL_FLAG:           f"Follow-up {next_num}/{MAX_FOLLOWUPS} sent on {today}",
                }, sheet_name)
                stats["followups"] += 1

            time.sleep(10)    # 10s between sends -- reduces spam risk

        except Exception as e:
            log.error(f"  ERROR processing {name}: {e}")
            stats["errors"] += 1
            continue

    log.info(f"--- '{sheet_name}' done ---")


# =============================================================================
# INBOX OPT-OUT SCANNER
# =============================================================================

# Phrases that indicate a lead wants to opt out
OPT_OUT_PHRASES = [
    "unsubscribe",
    "not interested",
    "no thanks",
    "no thank you",
    "please remove",
    "remove me",
    "stop emailing",
    "stop contacting",
    "don't contact",
    "do not contact",
    "don't email",
    "do not email",
    "take me off",
    "opt out",
    "opt-out",
    "not relevant",
    "not for us",
    "not a fit",
    "no longer interested",
    "please don't",
    "wrong person",
    "wrong contact",
]


def get_message_body(gmail_service, message_id: str) -> str:
    """Fetch the plain-text body of a Gmail message."""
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
                result = extract_text(sub)
                if result:
                    return result
            return ""

        return extract_text(payload).lower()
    except Exception as e:
        log.warning(f"  Could not fetch message body {message_id}: {e}")
        return ""


def scan_inbox_for_opt_outs(sheets_service, gmail_service):
    """
    Scan inbox for replies that indicate opt-out intent.
    Searches for each OPT_OUT_PHRASE in Gmail, checks the sender against all sheet tabs,
    and updates the sheet row to unsubscribed if matched.
    """
    log.info("--- Scanning inbox for opt-out replies ---")
    opt_out_count = 0

    # Build a map of email -> (sheet_name, row_num, headers) across all tabs
    email_to_lead = {}
    sheet_headers = {}
    for sheet_name in SHEET_TABS:
        try:
            headers, leads = read_leads(sheets_service, sheet_name)
            sheet_headers[sheet_name] = headers
            for lead in leads:
                raw_email = lead.get(COL_EMAIL, "").strip()
                for addr in parse_emails(raw_email):
                    email_to_lead[addr.lower()] = (sheet_name, lead["_row"], headers, lead)
        except Exception as e:
            log.warning(f"  Could not read sheet '{sheet_name}' for opt-out scan: {e}")

    if not email_to_lead:
        log.info("  No leads found across sheets -- skipping opt-out scan.")
        return

    # Search Gmail inbox for each opt-out phrase (deduplicate message IDs)
    seen_message_ids = set()
    opt_out_senders  = {}   # addr -> phrase that matched

    for phrase in OPT_OUT_PHRASES:
        try:
            result = gmail_service.users().messages().list(
                userId="me",
                q=f'in:inbox "{phrase}" after:2026/01/01',
                maxResults=50,
            ).execute()
            messages = result.get("messages", [])
            for m in messages:
                mid = m["id"]
                if mid in seen_message_ids:
                    continue
                seen_message_ids.add(mid)

                # Get sender address
                msg_meta = gmail_service.users().messages().get(
                    userId="me", id=mid, format="metadata",
                    metadataHeaders=["From"]
                ).execute()
                from_header = next(
                    (h["value"] for h in msg_meta.get("payload", {}).get("headers", [])
                     if h["name"] == "From"), ""
                )
                # Extract email from "Name <email>" or plain "email"
                import re as _re
                match = _re.search(r"<(.+?)>", from_header)
                sender_addr = (match.group(1) if match else from_header).strip().lower()

                if sender_addr and sender_addr not in opt_out_senders:
                    # Confirm the phrase appears in the body (not just subject)
                    body = get_message_body(gmail_service, mid)
                    if phrase in body:
                        opt_out_senders[sender_addr] = phrase
                        log.info(f"  Opt-out detected from {sender_addr} (phrase: '{phrase}')")

        except Exception as e:
            log.warning(f"  Gmail search failed for phrase '{phrase}': {e}")

    # Update sheets for matched senders
    for sender_addr, phrase in opt_out_senders.items():
        if sender_addr in email_to_lead:
            sheet_name, row_num, headers, lead = email_to_lead[sender_addr]
            current_status = lead.get(COL_STATUS, "").strip().lower()
            if current_status == "unsubscribed":
                log.info(f"  {sender_addr} already marked unsubscribed -- skipping.")
                continue
            log.info(f"  Marking {sender_addr} as unsubscribed in '{sheet_name}' row {row_num}")
            update_lead(sheets_service, row_num, headers, {
                COL_STATUS: "unsubscribed",
                COL_FLAG:   f"OPT-OUT DETECTED ('{phrase}') -- Do not contact again",
            }, sheet_name)
            opt_out_count += 1
        else:
            log.info(f"  Opt-out from {sender_addr} -- not found in any sheet, skipping.")

    log.info(f"--- Opt-out scan complete: {opt_out_count} lead(s) marked unsubscribed ---")


# =============================================================================
# ENTRY POINT
# =============================================================================

def run_automation():
    log.info("=== Lead email automation started ===")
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

    for sheet_name in SHEET_TABS:
        try:
            process_sheet(sheets_service, gmail_service, sheet_name, today, stats)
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
