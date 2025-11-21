import os
from excel_reader import EmailReader
from excel_writer import ExcelWriter

# 1. LOGIN CREDENTIALS (READ FROM ENVIRONMENT VARIABLES)
EMAIL = os.getenv("MY_EMAIL")
PASSWORD = os.getenv("MY_APP_PASSWORD")

if not EMAIL or not PASSWORD:
    raise ValueError("Email credentials not found in environment variables.")

# 2. FETCH EMAILS
reader = EmailReader(EMAIL, PASSWORD)
reader.connect()
emails = reader.fetch_emails(limit=10)

# 3. SAVE TO EXCEL
writer = ExcelWriter("emails.xlsx")
writer.add_emails(emails)
writer.save()

print("Completed successfully.")
