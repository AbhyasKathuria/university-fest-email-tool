"""
╔══════════════════════════════════════════════════════╗
║   INVINCIA 2026 — SPONSOR EMAIL SENDER (CLI)         ║
║   Presidency University · April 10-11, 2026          ║
║   SMTP: Gmail       |   Attachment: Sponsorship PDF  ║
╚══════════════════════════════════════════════════════╝

USAGE:
    python bulk_email_sender_sponsors.py

REQUIRES (same folder):
    .env                            ← credentials
    recipients_sponsors.xlsx        ← Name, Company, Email columns
    template_sponsors.html          ← email body template
    Invincia_2026_Sponsorship.pdf   ← attachment (optional but recommended)
"""

import os
import sys
import time
import logging
from datetime import datetime

import pandas as pd
import smtplib
from dotenv import load_dotenv
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication

# ─────────────────────────────────────────────────────────────────────────────
#  PATHS  (everything lives in the same folder as this script)
# ─────────────────────────────────────────────────────────────────────────────
BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
ENV_FILE   = os.path.join(BASE_DIR, ".env")
EXCEL_FILE = os.path.join(BASE_DIR, "recipients_sponsors.xlsx")
TEMPLATE   = os.path.join(BASE_DIR, "template_sponsors.html")
ATTACHMENT = os.path.join(BASE_DIR, "Invincia_2026_Sponsorship.pdf")
LOG_FILE   = os.path.join(BASE_DIR, "email_log_sponsors.txt")

# ─────────────────────────────────────────────────────────────────────────────
#  SMTP CONFIG
# ─────────────────────────────────────────────────────────────────────────────
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT   = 587
DELAY       = 5   # seconds between sends (Gmail is stricter — keep at 5+)

# ─────────────────────────────────────────────────────────────────────────────
#  LOGGING  — writes to BOTH terminal and log file simultaneously
# ─────────────────────────────────────────────────────────────────────────────
logger = logging.getLogger("sponsors")
logger.setLevel(logging.DEBUG)

# File handler — full detail (DEBUG+)
fh = logging.FileHandler(LOG_FILE, encoding="utf-8")
fh.setLevel(logging.DEBUG)
fh.setFormatter(logging.Formatter(
    "%(asctime)s  [%(levelname)-8s]  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
))
logger.addHandler(fh)

# Console handler — INFO+ only (clean terminal output)
ch = logging.StreamHandler(sys.stdout)
ch.setLevel(logging.INFO)
ch.setFormatter(logging.Formatter("%(message)s"))
logger.addHandler(ch)

# ─────────────────────────────────────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────────────────────────────────────
LINE  = "-" * 54
DLINE = "=" * 54


def banner():
    print(f"""
{DLINE}
  INVINCIA 2026 -- SPONSOR EMAIL SENDER
  Gmail  |  {datetime.now().strftime("%d %b %Y  %H:%M:%S")}
{DLINE}""")
    logger.debug(f"=== SESSION START: {datetime.now().isoformat()} ===")


def section(title):
    print(f"\n{LINE}\n  {title}\n{LINE}")


def get_subject(company):
    return f"Exclusive Title Partnership - Invincia 2026 | {company}"


def validate():
    """Pre-flight checks. Aborts on critical errors, warns on missing PDF."""
    load_dotenv(ENV_FILE)
    email    = os.getenv("GMAIL_SENDER_EMAIL", "").strip()
    password = os.getenv("GMAIL_SENDER_PASSWORD", "").strip()

    ok = True

    if not email or not password:
        logger.error("  GMAIL_SENDER_EMAIL or GMAIL_SENDER_PASSWORD missing in .env")
        ok = False

    if not os.path.exists(EXCEL_FILE):
        logger.error(f"  Recipients file not found: {EXCEL_FILE}")
        ok = False

    if not os.path.exists(TEMPLATE):
        logger.error(f"  Template not found: {TEMPLATE}")
        ok = False

    if not os.path.exists(ATTACHMENT):
        logger.warning(f"  Attachment not found: {ATTACHMENT}")
        logger.warning("  Emails will send WITHOUT the PDF attachment.")

    if not ok:
        logger.error("\n  Fix the above errors and re-run.")
        sys.exit(1)

    return email, password


def load_recipients():
    """Load Excel file, add Status column if missing, return DataFrame."""
    df = pd.read_excel(EXCEL_FILE)

    required = {"Name", "Company", "Email"}
    missing  = required - set(df.columns)
    if missing:
        logger.error(f"  Excel is missing required columns: {missing}")
        logger.error(f"  Expected columns: Name, Company, Email")
        sys.exit(1)

    if "Status" not in df.columns:
        df["Status"] = "Pending"
        df.to_excel(EXCEL_FILE, index=False)
        logger.debug("Added 'Status' column to Excel")

    return df


def build_message(sender_email, name, company, recipient_email, html_template):
    """Build MIME email with HTML body and optional PDF attachment."""
    html = html_template.replace("{Name}", name).replace("{Company}", company)

    msg = MIMEMultipart("mixed")
    msg["From"]    = sender_email
    msg["To"]      = recipient_email
    msg["Subject"] = get_subject(company)
    msg.attach(MIMEText(html, "html", "utf-8"))

    if os.path.exists(ATTACHMENT):
        with open(ATTACHMENT, "rb") as f:
            part = MIMEApplication(f.read(), Name=os.path.basename(ATTACHMENT))
            part["Content-Disposition"] = (
                f'attachment; filename="{os.path.basename(ATTACHMENT)}"'
            )
            msg.attach(part)

    return msg


def connect_smtp(email, password):
    """Connect and authenticate to Gmail SMTP. Returns server object."""
    logger.info(f"  Connecting to {SMTP_SERVER}:{SMTP_PORT} ...")
    logger.debug(f"SMTP connect: {SMTP_SERVER}:{SMTP_PORT} as {email}")
    server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30)
    server.ehlo()
    server.starttls()
    server.ehlo()
    server.login(email, password)
    logger.info("  Connected and authenticated.\n")
    logger.debug(f"SMTP login success: {email}")
    return server


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────────────────────
def main():
    banner()

    # 1. Validate setup
    section("PRE-FLIGHT CHECK")
    email, password = validate()
    logger.info(f"  Sender      : {email}")
    logger.info(f"  SMTP        : {SMTP_SERVER}:{SMTP_PORT}")
    logger.info(f"  Recipients  : {os.path.basename(EXCEL_FILE)}")
    logger.info(f"  Template    : {os.path.basename(TEMPLATE)}")
    logger.info(f"  Attachment  : {os.path.basename(ATTACHMENT) if os.path.exists(ATTACHMENT) else 'NOT FOUND (no PDF)'}")
    logger.info(f"  Log file    : {os.path.basename(LOG_FILE)}")

    # 2. Load recipients from Excel
    section("LOADING RECIPIENTS")
    df      = load_recipients()
    total   = len(df)
    skipped = int((df["Status"] == "Sent").sum())
    to_send = total - skipped

    logger.info(f"  Total rows  : {total}")
    logger.info(f"  Already sent: {skipped}  (will skip)")
    logger.info(f"  To send now : {to_send}")

    if to_send == 0:
        logger.info("\n  All emails already sent. Nothing to do.")
        logger.debug("Session ended: nothing to send.")
        sys.exit(0)

    # 3. Connect SMTP
    section("SMTP CONNECTION")
    try:
        server = connect_smtp(email, password)
    except Exception as e:
        logger.error(f"  Connection failed: {e}")
        logger.debug(f"SMTP error: {type(e).__name__}: {e}")
        sys.exit(1)

    # 4. Load HTML template
    with open(TEMPLATE, "r", encoding="utf-8") as f:
        html_template = f.read()

    # 5. Send loop
    section("SENDING")
    sent_count = 0
    fail_count = 0
    w          = len(str(to_send))  # digit width for aligned counter

    for index, row in df.iterrows():
        if str(row.get("Status", "")).strip() == "Sent":
            continue

        name    = str(row["Name"]).strip()
        company = str(row["Company"]).strip()
        to_addr = str(row["Email"]).strip()
        counter = f"[{sent_count + fail_count + 1:{w}d}/{to_send}]"

        try:
            msg = build_message(email, name, company, to_addr, html_template)
            server.sendmail(email, to_addr, msg.as_string())

            df.at[index, "Status"] = "Sent"
            df.to_excel(EXCEL_FILE, index=False)   # save progress after every send

            logger.info(f"  {counter}  OK    {name} ({company})  <{to_addr}>")
            logger.debug(f"SUCCESS | {to_addr} | name={name} | company={company}")
            sent_count += 1

        except smtplib.SMTPServerDisconnected:
            # Auto-reconnect once and retry
            logger.warning(f"  {counter}  Connection dropped — reconnecting ...")
            logger.debug("SMTPServerDisconnected: attempting reconnect")
            try:
                server = connect_smtp(email, password)
                server.sendmail(email, to_addr, msg.as_string())
                df.at[index, "Status"] = "Sent"
                df.to_excel(EXCEL_FILE, index=False)
                logger.info(f"  {counter}  OK    {name}  <{to_addr}>  (retry)")
                logger.debug(f"Retry SUCCESS | {to_addr}")
                sent_count += 1
            except Exception as e2:
                logger.error(f"  {counter}  FAIL  {to_addr}  |  {e2}")
                logger.debug(f"Retry FAILED | {to_addr} | {type(e2).__name__}: {e2}")
                fail_count += 1

        except Exception as e:
            logger.error(f"  {counter}  FAIL  {to_addr}  |  {e}")
            logger.debug(f"FAILED | {to_addr} | {type(e).__name__}: {e}")
            fail_count += 1

        # Delay between sends (skip delay after the very last one)
        if (sent_count + fail_count) < to_send:
            time.sleep(DELAY)

    # 6. Quit SMTP cleanly
    try:
        server.quit()
    except Exception:
        pass

    # 7. Summary
    section("SESSION SUMMARY")
    logger.info(f"  Sent        : {sent_count}")
    logger.info(f"  Failed      : {fail_count}")
    logger.info(f"  Skipped     : {skipped}")
    logger.info(f"  Log saved   : {LOG_FILE}")
    logger.debug(
        f"=== SESSION END | sent={sent_count} failed={fail_count} "
        f"skipped={skipped} | {datetime.now().isoformat()} ==="
    )
    print(f"\n{DLINE}\n")


if __name__ == "__main__":
    main()
