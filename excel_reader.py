# email_reader.py

import os
import re
import imaplib
import email
from email.header import decode_header
from bs4 import BeautifulSoup
import datetime
from typing import List, Dict, Any


def decode_mime_words(s):
    """Decode MIME-encoded text (used in subject, sender, filenames)."""
    if not s:
        return ""
    decoded = decode_header(s)
    parts = []
    for part, enc in decoded:
        if isinstance(part, bytes):
            try:
                parts.append(part.decode(enc or "utf-8", errors="ignore"))
            except:
                parts.append(part.decode("utf-8", errors="ignore"))
        else:
            parts.append(part)
    return " ".join(parts)


class EmailReader:
    """Reads emails via IMAP, extracts sender, subject, date, attachments, and Google Form links."""

    def __init__(self, email_user: str, email_pass: str, imap_server: str = "imap.gmail.com"):
        self.email_user = email_user
        self.email_pass = email_pass
        self.imap_server = imap_server
        self.mail = None
        self.attachments_folder = os.path.join(os.getcwd(), "attachments")
        os.makedirs(self.attachments_folder, exist_ok=True) # Creates a folder to save attachments

    def connect(self):
        """Login to the mail server and select inbox."""
        self.mail = imaplib.IMAP4_SSL(self.imap_server)
        self.mail.login(self.email_user, self.email_pass)
        self.mail.select("inbox")

    def _safe_filename(self, name: str) -> str:
        """Clean filename for saving attachments safely."""
        if not name:
            return "attachment"
        return re.sub(r'[^A-Za-z0-9_.\- ]+', '_', name)

    def fetch_emails(self, limit: int = 10, since_days: int | None = None) -> List[Dict[str, Any]]:
        """
        Fetch latest emails with sender, subject, date, attachments, and form links.
        """
        # Filter emails by date if needed
        if since_days is not None:
            today = datetime.date.today()
            since_date = (today - datetime.timedelta(days=since_days)).strftime("%d-%b-%Y")
            status, data = self.mail.search(None, f'(SINCE {since_date})')
        else:
            status, data = self.mail.search(None, "ALL")

        if status != 'OK':
            return []

        mail_ids = data[0].split()
        emails: List[Dict[str, Any]] = []

        # Fetch emails from newest to oldest (limited by 'limit')
        for raw_id in reversed(mail_ids[-limit:]):
            msg_id = raw_id.decode() if isinstance(raw_id, bytes) else str(raw_id)
            status, msg_data = self.mail.fetch(raw_id, "(RFC822)")
            if status != 'OK' or not msg_data:
                continue

            msg = None
            for part in msg_data:
                if isinstance(part, tuple):
                    try:
                        msg = email.message_from_bytes(part[1])
                    except:
                        msg = email.message_from_string(part[1].decode(errors="ignore"))
            if msg is None:
                continue

            # Extract sender, subject, and date
            from_ = decode_mime_words(msg.get("From", "")).strip()
            subject = decode_mime_words(msg.get("Subject", "")).strip()
            date_ = msg.get("Date", "").strip()

            attachments: List[Dict[str, str]] = []
            google_forms: List[str] = []

            # Go through all message parts
            if msg.is_multipart():
                for part in msg.walk():
                    content_type = part.get_content_type()
                    content_disp = str(part.get("Content-Disposition") or "").lower()
                    filename = part.get_filename()

                    # Save attachments
                    if filename or "attachment" in content_disp:
                        fname = decode_mime_words(filename) if filename else "attachment"
                        payload = part.get_payload(decode=True)
                        if payload:
                            safe_name = self._safe_filename(fname)
                            save_name = f"{msg_id}_{safe_name}"
                            save_path = os.path.join(self.attachments_folder, save_name)
                            try:
                                with open(save_path, "wb") as fh:
                                    fh.write(payload)
                                attachments.append({
                                    "name": fname,
                                    "path": os.path.abspath(save_path),
                                    "type": "local"
                                })
                            except:
                                attachments.append({"name": fname, "path": "", "type": "local"})
                        else:
                            attachments.append({"name": fname, "path": "", "type": "local"})

                    # Extract links from HTML body
                    elif content_type == "text/html":
                        raw = part.get_payload(decode=True)
                        if not raw:
                            continue
                        html = raw.decode(errors="ignore")
                        soup = BeautifulSoup(html, "html.parser")
                        for a in soup.find_all("a", href=True):
                            href = a["href"].lower()
                            if ("drive.google.com" in href or
                                "docs.google.com" in href or
                                "drive.googleusercontent.com" in href):
                                name = a.get_text(strip=True) or href
                                attachments.append({"name": name, "path": href, "type": "remote"})
                            if ("forms.gle" in href or "docs.google.com/forms" in href):
                                google_forms.append(a["href"])

            # Handle non-multipart emails (single HTML/text)
            else:
                if msg.get_content_type() == "text/html":
                    raw = msg.get_payload(decode=True)
                    if raw:
                        html = raw.decode(errors="ignore")
                        soup = BeautifulSoup(html, "html.parser")
                        for a in soup.find_all("a", href=True):
                            href = a["href"].lower()
                            if ("drive.google.com" in href or
                                "docs.google.com" in href or
                                "drive.googleusercontent.com" in href):
                                name = a.get_text(strip=True) or href
                                attachments.append({"name": name, "path": href, "type": "remote"})
                            if ("forms.gle" in href or "docs.google.com/forms" in href):
                                google_forms.append(a["href"])

            # Store all extracted data
            emails.append({
                "from": from_,
                "subject": subject,
                "date": date_,
                "attachments": attachments,
                "attachment_count": len(attachments),
                "google_forms": google_forms
            })

        return emails


# Example usage (uncomment for test)
# if __name__ == "__main__":
#     reader = EmailReader("youremail@gmail.com", "your_app_password")
#     reader.connect()
#     data = reader.fetch_emails(limit=5, since_days=7)
#     import pprint
#     pprint.pprint(data)
