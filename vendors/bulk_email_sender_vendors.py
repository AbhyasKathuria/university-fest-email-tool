import os
import pandas as pd
import smtplib
from dotenv import load_dotenv
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication

# Ensure .env loads from project root
BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
load_dotenv(os.path.join(BASE_DIR, ".env"))

EMAIL = os.getenv("UNIVERSITY_EMAIL")
PASSWORD = os.getenv("UNIVERSITY_PASSWORD")

print("EMAIL LOADED:", EMAIL)

if not EMAIL or not PASSWORD:
    raise Exception("❌ EMAIL or PASSWORD not loaded from .env")


class BulkEmailSenderVendors:

    def __init__(self):
        self.smtp_server = "smtp.office365.com"
        self.smtp_port = 587
        self.attachment = "Invincia_2026_Stalls.pdf"

    def load_template(self):
        with open("template_vendors.html", "r", encoding="utf-8") as file:
            return file.read()

    def load_recipients(self):
        return pd.read_excel("recipients_vendors.xlsx")

    def send_emails(self):

        template = self.load_template()
        df = self.load_recipients()

        print(f"📊 {len(df)} recipients loaded")

        server = smtplib.SMTP(self.smtp_server, self.smtp_port)
        server.starttls()
        server.login(EMAIL, PASSWORD)

        for index, row in df.iterrows():

            name = row["Name"]
            company = row["Company"]
            email = row["Email"]

            html = template.replace("{Name}", str(name)).replace("{Company}", str(company))

            msg = MIMEMultipart()
            msg["From"] = EMAIL
            msg["To"] = email
            msg["Subject"] = "Invincia 2026 – Vendor Stall Opportunity"

            msg.attach(MIMEText(html, "html"))

            # Attach stall brochure
            if os.path.exists(self.attachment):
                with open(self.attachment, "rb") as f:
                    part = MIMEApplication(f.read(), Name=self.attachment)
                    part["Content-Disposition"] = f'attachment; filename="{self.attachment}"'
                    msg.attach(part)
            else:
                print("⚠ Attachment not found")

            try:
                server.sendmail(EMAIL, email, msg.as_string())
                print(f"✅ Sent to {name} <{email}>")
            except Exception as e:
                print(f"❌ Failed to send to {email} : {e}")

        server.quit()
        print("🎉 All emails processed")


if __name__ == "__main__":
    sender = BulkEmailSenderVendors()
    sender.send_emails()