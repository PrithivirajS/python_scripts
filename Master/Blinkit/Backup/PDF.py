import os
import re
from datetime import datetime
import pandas as pd
import fitz  # PyMuPDF

# Path to folder containing PDFs
folder_path = "Raw_PDF"

# List to store extracted data
data = []

# Loop over all files in folder
for file_name in os.listdir(folder_path):
    if file_name.lower().endswith(".pdf"):
        file_path = os.path.join(folder_path, file_name)

        # Open PDF
        pdf_document = fitz.open(file_path)

        # Extract all text from PDF
        full_text = ""
        for page in pdf_document:
            full_text += page.get_text()

        pdf_document.close()

        # Extract P.O. Number
        po_match = re.search(r"P\.O\. Number\s*:\s*([^\n\r]+)", full_text, re.I)
        po_number = po_match.group(1).strip() if po_match else ""

        # Extract Moonstone
        moonstone_match = re.search(r"Moonstone\s*-\s*([^\n\r]+)", full_text, re.I)
        moonstone = moonstone_match.group(1).strip() if moonstone_match else ""

        # Append to results
        data.append({
            "P.O. Number": po_number,
            "Moonstone": moonstone
        })

# Create DataFrame
df = pd.DataFrame(data)

# Generate Excel file name with timestamp
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
output_file = os.path.join(folder_path, f"PO_Moonstone_{timestamp}.xlsx")

# Save to Excel
df.to_excel(output_file, index=False)

print(f"Extraction complete! File saved as: {output_file}")
