import os
import re
import pandas as pd
from datetime import datetime
import pdfplumber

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
                text += page.extract_text() + "\n"

            # Extract P.O. Number
            po_match = re.search(r"P\.?O\.? Number\s*[:\-]?\s*(.+)", text, re.IGNORECASE)
            po_number = po_match.group(1).strip() if po_match else ""

            # Extract multi-line Delivered To # Extract multi-line Delivered To
            delivered_match = re.search(
                r"Delivered\s*\n*To\s*[:\-]?\s*((?:.+\n)+?)(?=\n\S|$)",
                text,
                re.IGNORECASE
            )
            if delivered_match:
                delivered_to_raw = delivered_match.group(1)
                delivered_to_clean = " ".join(line.strip() for line in delivered_to_raw.splitlines() if line.strip())
            else:
                delivered_to_clean = ""
                       

            # Create DataFrame
            df = pd.DataFrame({
                "P.O. Number": po_numbers,
                "Delivered To": delivered_to_list
            })

# Save Excel with current date & time
current_time = datetime.now().strftime("%Y%m%d_%H%M%S")
excel_path = os.path.join(folder_path, f"{current_time}.xlsx")
df.to_excel(excel_path, index=False)

print(f"Excel file saved: {excel_path}")
