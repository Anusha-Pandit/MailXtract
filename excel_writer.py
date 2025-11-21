# excel_writer.py
import os
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

class ExcelWriter:
    def __init__(self, filename="emails.xlsx"):
        self.filename = filename
        self.wb = Workbook()
        self.ws = self.wb.active
        # Updated header: attachments + attachment links columns
        self.ws.append(
            ["From", "Subject", "Date", "Attachments", "Attachment Links", "No. of Attachments", "Google Form Links"])

    def _make_file_uri(self, path):
        # Converts an absolute Windows path to file:/// URI for Excel hyperlinks
        if not path:
            return ""
        path = os.path.abspath(path)
        # replace backslashes and ensure slashes
        uri = "file:///" + path.replace("\\", "/")
        return uri

    def add_emails(self, emails):
        for email_data in emails:
            attachments = email_data.get("attachments", [])
            names = [att.get("name", "") for att in attachments]
            links_raw = []
            for att in attachments:
                p = att.get("path", "")
                if not p:
                    links_raw.append("")  # placeholder
                else:
                    # if it's a local file path -> convert to file URI
                    if os.path.isabs(p) and os.path.exists(p):
                        links_raw.append(self._make_file_uri(p))
                    else:
                        # treat as remote URL (drive link etc.)
                        links_raw.append(p)

            attachments_cell = "\n".join([n for n in names if n])
            links_cell = "\n".join([l for l in links_raw if l])

            self.ws.append([
                email_data.get("from", ""),
                email_data.get("subject", ""),
                email_data.get("date", ""),
                attachments_cell,
                links_cell,
                email_data.get("attachment_count", 0),
                "\n".join(email_data.get("google_forms", []))
            ])

        # Apply wrapping and alignment to all cells (except header)
        for row in self.ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")

        # Auto-adjust widths
        self.auto_adjust_column_widths()

        # Optionally: set hyperlink for single-link rows (only if exactly one link)
        for r_idx in range(2, self.ws.max_row + 1):
            link_cell = self.ws.cell(row=r_idx, column=5)  # Attachment Links column
            if link_cell.value:
                # if there's exactly one link (no newline), set as hyperlink
                if "\n" not in str(link_cell.value):
                    link = str(link_cell.value).strip()
                    # assign hyperlink — Excel will open file:/// or http(s) links
                    link_cell.hyperlink = link
                    # hyperlink style is optional; leaving default

    def auto_adjust_column_widths(self):
        for col in self.ws.columns:
            max_length = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                try:
                    if cell.value:
                        # count newlines as part of width (approx)
                        val = str(cell.value)
                        longest_line = max([len(x) for x in val.splitlines()]) if "\n" in val else len(val)
                        max_length = max(max_length, longest_line)
                except:
                    pass
            adjusted_width = max(15, max_length + 2)
            self.ws.column_dimensions[col_letter].width = adjusted_width

    def save(self):
        self.wb.save(self.filename)
        print(f"Data saved to {self.filename}")

