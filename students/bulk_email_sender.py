import pandas as pd
import smtplib
import time
import os
import logging
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from dotenv import load_dotenv

logging.basicConfig(
    filename='email_log.txt',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

class BulkEmailSender:

    def __init__(self, excel_file, template_file='template.html', pdf_attachment=None):

        load_dotenv()

        self.excel_file = excel_file
        self.template_file = template_file
        self.pdf_attachment = pdf_attachment

        EMAIL = os.getenv("UNIVERSITY_EMAIL")
        PASSWORD = os.getenv("UNIVERSITY_PASSWORD")

        if not self.sender_email or not self.sender_password:
            raise ValueError("Missing SENDER_EMAIL or SENDER_PASSWORD in .env file")

        self.smtp_host = None
        self.smtp_port = None
        self.use_ssl = False
        self.server = None


    def load_template(self):

        with open(self.template_file, 'r', encoding='utf-8') as f:
            return f.read()


    def replace_placeholders(self, template, name, company, custom):

        body = template.replace("{Name}", str(name))
        body = body.replace("{Company}", str(company))
        body = body.replace("{Custom_Content}", str(custom) if custom else "")

        return body


    def create_message(self, email, name, company, custom):

        template = self.load_template()

        html_body = self.replace_placeholders(
            template, name, company, custom
        )

        msg = MIMEMultipart("alternative")

        msg["From"] = f"Invincia Team <{self.sender_email}>"
        msg["To"] = email
        msg["Subject"] = "Invitation to Invincia 2026 | Presidency University"

        msg.attach(MIMEText(html_body, "html"))

        return msg


    def add_attachment(self, msg):

        if not self.pdf_attachment:
            return

        if not os.path.exists(self.pdf_attachment):
            logging.warning("Attachment not found")
            return

        with open(self.pdf_attachment, "rb") as f:

            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())

        encoders.encode_base64(part)

        part.add_header(
            "Content-Disposition",
            f'attachment; filename="{os.path.basename(self.pdf_attachment)}"'
        )

        msg.attach(part)


    def get_working_smtp(self):

        configs = [

            ("smtp.presidencyuniversity.in",587,False),
            ("mail.presidencyuniversity.in",587,False),
            ("presidencyuniversity.in",587,False),

            ("smtp.presidencyuniversity.in",465,True),
            ("mail.presidencyuniversity.in",465,True),

            ("outlook.office365.com",587,False)
        ]

        print("🔍 Detecting SMTP server...")

        for host,port,ssl in configs:

            try:

                if ssl:
                    server = smtplib.SMTP_SSL(host,port,timeout=10)
                else:
                    server = smtplib.SMTP(host,port,timeout=10)
                    server.starttls()

                server.login(self.sender_email,self.sender_password)
                server.quit()

                print(f"✅ Using SMTP: {host}:{port}")

                self.smtp_host = host
                self.smtp_port = port
                self.use_ssl = ssl

                return

            except:
                continue

        raise Exception("No working SMTP server found")


    def open_connection(self):

        if self.use_ssl:
            self.server = smtplib.SMTP_SSL(self.smtp_host,self.smtp_port)
        else:
            self.server = smtplib.SMTP(self.smtp_host,self.smtp_port)
            self.server.starttls()

        self.server.login(self.sender_email,self.sender_password)


    def send_email(self,email,name,company,custom):

        try:

            msg = self.create_message(email,name,company,custom)

            self.add_attachment(msg)

            self.server.sendmail(
                self.sender_email,
                email,
                msg.as_string()
            )

            logging.info(f"SUCCESS: {email}")
            print(f"✅ Sent to {name} <{email}>")

            return True

        except Exception as e:

            logging.error(f"FAILED {email} : {str(e)}")
            print(f"❌ Failed: {email}")

            return False


    def send_bulk_emails(self):

        df = pd.read_excel(self.excel_file)

        print(f"📊 {len(df)} recipients loaded")

        self.get_working_smtp()
        self.open_connection()

        success = 0
        failed = 0

        for i,row in df.iterrows():

            name = str(row.get("Name",""))
            company = str(row.get("Company",""))
            email = str(row.get("Email",""))
            custom = str(row.get("Custom_Content",""))

            print(f"\n📧 {i+1}/{len(df)} Sending to {name}")

            if self.send_email(email,name,company,custom):
                success += 1
            else:
                failed += 1

            time.sleep(2)

        self.server.quit()

        print("\n🎉 SUMMARY")
        print("Sent:",success)
        print("Failed:",failed)


if __name__ == "__main__":

    sender = BulkEmailSender(

        excel_file="recipients.xlsx",
        template_file="template.html",
        pdf_attachment="fest_brochure.pdf"

    )

    sender.send_bulk_emails()