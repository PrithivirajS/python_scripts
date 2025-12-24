import os
import re
import pandas as pd
from datetime import datetime
import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Alignment

# Folder containing PDFs
folder_path = os.path.join(os.getcwd(), "Raw_PDF")

# Data storage
po_numbers = []
delivered_to_list = []

# Loop through all PDF files in folder
for file in os.listdir(folder_path):
    if file.lower().endswith(".pdf"):
        pdf_path = os.path.join(folder_path, file)
        with pdfplumber.open(pdf_path) as pdf:
            text = ""
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"

            # Extract P.O. Number
            po_match = re.search(r"P\.?\s*O\.?\s*Number\s*[:\-]?\s*(.+)", text, re.IGNORECASE)
            po_number = po_match.group(1).strip() if po_match else ""

            # Extract multi-line Delivered To
            delivered_match = re.search(
                r"Delivered\s*\n*To\s*[:\-]?\s*((?:.+\n)+?)(?=\n\S+ ?:|GST No\.|Reference|# Item|$)",
                text,
                re.IGNORECASE
            )
            if delivered_match:
                delivered_to_raw = delivered_match.group(1)
                delivered_to_clean = "\n".join(
                    line.strip() for line in delivered_to_raw.splitlines() if line.strip()
                )
            else:
                delivered_to_clean = ""

            po_numbers.append(po_number)
            delivered_to_list.append(delivered_to_clean)

# Create DataFrame
df = pd.DataFrame({
    "P.O. Number": po_numbers,
    "Delivered To": delivered_to_list
})

# Save Excel with current date & time
current_time = datetime.now().strftime("%Y%m%d_%H%M%S")
excel_path = os.path.join(folder_path, f"{current_time}.xlsx")
df.to_excel(excel_path, index=False)

# Apply Wrap Text & Auto Row Height
wb = load_workbook(excel_path)
ws = wb.active

for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):  # Column B only
    for cell in row:
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        # Auto row height based on number of lines
        if cell.value:
            line_count = str(cell.value).count("\n") + 1
            ws.row_dimensions[cell.row].height = line_count * 15  # 15px per line approx.

wb.save(excel_path)

print(f"Excel file saved with wrap text and auto-adjusted row heights: {excel_path}")
