# Invincia 2026 — Bulk Email Mailer

Two separate mailers: one for **Vendors** (Office365) and one for **Sponsors** (Gmail).

---

## 📁 Folder Structure

```
invincia_mailer/
├── .env                            ← credentials (NEVER share/commit)
├── .gitignore
├── requirements.txt
│
├── bulk_email_sender_vendors.py    ← Vendor mailer (Office365)
├── template_vendors.html           ← Vendor email template
├── recipients_vendors.xlsx         ← Vendor recipient list
├── Invincia_2026_Stalls.pdf        ← ⚠️ YOU MUST ADD THIS FILE
│
├── bulk_email_sender_sponsors.py   ← Sponsor mailer (Gmail)
├── template_sponsors.html          ← Sponsor email template
├── recipients_sponsors.xlsx        ← Sponsor recipient list
└── Invincia_2026_Sponsorship.pdf   ← ⚠️ YOU MUST ADD THIS FILE
```

---

## ⚙️ One-Time Setup

```bash
pip install -r requirements.txt
```

---

## ▶️ How to Run

### Send Vendor Emails
```bash
python bulk_email_sender_vendors.py
```

### Send Sponsor Emails
```bash
python bulk_email_sender_sponsors.py
```

---

## 📋 Recipients Excel Format

Both Excel files must have these exact column headers:

| Name   | Company    | Email                    | Status  |
|--------|------------|--------------------------|---------|
| Rahul  | Acme Corp  | rahul@acmecorp.com       | Pending |

- **Status** column is auto-managed by the script.
- `Sent` = skip on next run (safe to re-run, no duplicates).
- `Pending` = will send.
- ⚠️ **Close the Excel file before running the script** — open file = Permission error.

---

## ⚠️ Before Running — Checklist

- [ ] `.env` has correct credentials
- [ ] PDF attachment files are in the same folder as the script
- [ ] Excel recipient file is **closed** (not open in Excel)
- [ ] Internet connection is working
- [ ] For Gmail: App Password is used (not your regular password)

---

## 🔑 .env Credentials

```
UNIVERSITY_EMAIL=invincia@presidencyuniversity.in
UNIVERSITY_PASSWORD=your_office365_password

GMAIL_SENDER_EMAIL=INVINCIA.PRESIDENCYUNIVERSITY@gmail.com
GMAIL_SENDER_PASSWORD=xxxx xxxx xxxx xxxx   ← Gmail App Password
```

### Getting a Gmail App Password
1. Go to myaccount.google.com → Security
2. Enable 2-Step Verification
3. Search "App passwords" → Create one for "Mail"
4. Paste the 16-character password into .env

---

## 📄 Logs

- `email_log_vendors.txt` — vendors send log
- `email_log_sponsors.txt` — sponsors send log

---

## ❓ Common Errors

| Error | Cause | Fix |
|-------|-------|-----|
| `Username and Password not accepted` | Wrong credentials | Check .env, use App Password for Gmail |
| `getaddrinfo failed` | No internet | Check your connection |
| `Permission denied: recipients.xlsx` | Excel file is open | Close the Excel file first |
| `Attachment not found` | PDF missing from folder | Add the PDF to the same folder |
| `cannot access local variable 'server'` | Old script bug | Fixed in current version |
