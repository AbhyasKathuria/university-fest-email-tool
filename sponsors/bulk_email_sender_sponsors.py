import pandas as pd
import smtplib
import os
import time
import logging
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from dotenv import load_dotenv

# Initialize
load_dotenv()
logging.basicConfig(
    filename="email_log_sponsors.txt", 
    level=logging.INFO, 
    format="%(asctime)s - %(levelname)s - %(message)s"
)

# Fetch GMAIL credentials specifically
SENDER_EMAIL = os.getenv("GMAIL_SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("GMAIL_SENDER_PASSWORD")

TEMPLATE_FILE = "template_sponsors.html"
EXCEL_FILE = "recipients_sponsors.xlsx"
ATTACHMENT = "Invincia_2026_Sponsorship.pdf"

def send_emails():
    if not os.path.exists(ATTACHMENT):
        print(f"❌ Attachment {ATTACHMENT} missing! Please add the PDF to the folder.")
        return

    df = pd.read_excel(EXCEL_FILE)
    if "Status" not in df.columns: 
        df["Status"] = "Pending"
    
    with open(TEMPLATE_FILE, "r", encoding="utf-8") as f:
        template = f.read()

    # Gmail SMTP Settings
    print(f"🚀 Connecting to Gmail as {SENDER_EMAIL}...")
    server = smtplib.SMTP("smtp.gmail.com", 587)
    server.starttls()
    server.login(SENDER_EMAIL, SENDER_PASSWORD)

    for index, row in df.iterrows():
        if row["Status"] == "Sent": 
            continue
        
        email = str(row["Email"]).strip()
        name = str(row["Name"]).strip()
        company = str(row["Company"]).strip()

        msg = MIMEMultipart()
        msg["From"] = SENDER_EMAIL
        msg["To"] = email
        msg["Subject"] = f"Exclusive Title Partnership – Invincia 2026 | {company}"
        
        html = template.replace("{Name}", name).replace("{Company}", company)
        msg.attach(MIMEText(html, "html"))

        # Attach PDF
        with open(ATTACHMENT, "rb") as f:
            part = MIMEApplication(f.read(), Name=ATTACHMENT)
            part["Content-Disposition"] = f'attachment; filename="{ATTACHMENT}"'
            msg.attach(part)

        try:
            server.sendmail(SENDER_EMAIL, email, msg.as_string())
            df.at[index, "Status"] = "Sent"
            df.to_excel(EXCEL_FILE, index=False)
            print(f"✅ Successfully sent to {name} ({company})")
            logging.info(f"SUCCESS: {email}")
        except Exception as e:
            logging.error(f"FAILED: {email} - {e}")
            print(f"❌ Failed to send to {email}. Check logs.")
        
        # 5-second delay to avoid Gmail spam flagging
        time.sleep(5) 

    server.quit()
    print("🎉 Sponsorship email process complete.")

if __name__ == "__main__":
    send_emails()