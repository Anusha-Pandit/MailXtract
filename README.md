# MailXtract

MailXtract is a simple Python tool that connects to an email inbox using IMAP, extracts recent email details, and saves them into an Excel file. It also detects attachments, Google Drive links, Google Form links, and counts the number of attachments per email.

## Features
- Fetch recent emails from Gmail (or any IMAP server)
- Extract sender, subject, date
- Detect and download attachments (saved in the `attachments/` folder)
- Extract Google Drive links
- Extract Google Form links
- Count number of attachments
- Export all data to `emails.xlsx`

## Setup

### 1. Clone the repository
git clone https://github.com/<your-username>/MailXtract.git
cd MailXtract

### 2. Create and activate a virtual environment
python -m venv .venv
.venv\Scripts\activate    # Windows
source .venv/bin/activate # macOS/Linux

### 3. Install dependencies
pip install -r requirements.txt

### 4. Add your credentials
Create a .env file inside the project folder and add:

MY_EMAIL=your_email@gmail.com
MY_APP_PASSWORD=your_app_password
IMAP_SERVER=imap.gmail.com

(Note: Gmail requires an App Password, not your normal password.)

### 5. Run the project
python main.py

## Output
- All attachments will be saved in the attachments/ folder
- All extracted email details will be saved into emails.xlsx
