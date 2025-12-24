import os
import re
from datetime import datetime
import pandas as pd
import fitz  # PyMuPDF

# Folder path
folder_path = "Raw_PDF"

# Storage for results
data = []

# Iterate over all PDFs in the folder
for file_name in os.listdir(folder_path):
    if file_name.lower().endswith(".pdf"):
        file_path = os.path.join(folder_path, file_name)

        # Open PDF file
        pdf_document = fitz.open(file_path)

        # Extract text from all pages
        full_text = ""
        for page_num in range(len(pdf_document)):
            page = pdf_document[page_num]
            full_text += page.get_text()

        pdf_document.close()

        # Extract P.O. Number
        po_match = re.search(r"P\.O\. Number\s*:\s*([^\n\r]+)", full_text)
        po_number = po_match.group(1).strip() if po_match else ""

        # Extract Delivered To (multiline until GST No.)
        delivered_to_match = re.search(r"Delivered\s*To\s*:(.*?)GST No\.", full_text, re.S)
        delivered_to = delivered_to_match.group(1).strip().replace("\n", " ") if delivered_to_match else ""

        # Extract Moonstone (first occurrence of MOONSTONE ... line)
        moonstone_match = re.search(r"(MOONSTONE[^\n\r]*)", full_text, re.IGNORECASE)
        moonstone = moonstone_match.group(1).strip() if moonstone_match else ""

        # Extract table rows for Item Code, HSN Code, Product Description, Qty, MRP
        item_rows = []
        table_pattern = re.compile(
            r"(\d+)\s+(\d+)\s+(\d+)\s+([^\n\r]+?)\s+([\d,]+\.\d+)\s+\d+\.\d+\s+\d+\.\d+\s+\d+\.\d+\s+[\d,]+\.\d+\s+\d+\s+([\d,]+\.\d+)",
            re.MULTILINE
        )
        for match in table_pattern.finditer(full_text):
            item_code = match.group(2)
            hsn_code = match.group(3)
            description = match.group(4).strip()
            qty = match.group(5)
            mrp = match.group(6)

            item_rows.append({
                "P.O. Number": po_number,
                "Delivered To": delivered_to,
                "Moonstone": moonstone,
                "Item Code": item_code,
                "HSN Code": hsn_code,
                "Product Description": description,
                "Qty.": qty,
                "MRP": mrp
            })

        # If no table found, still store PO info without items
        if not item_rows:
            data.append({
                "P.O. Number": po_number,
                "Delivered To": delivered_to,
                "Moonstone": moonstone,
                "Item Code": "",
                "HSN Code": "",
                "Product Description": "",
                "Qty.": "",
                "MRP": ""
            })
        else:
            data.extend(item_rows)

# Create DataFrame
df = pd.DataFrame(data)

# Generate output filename with date and time
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
output_file = os.path.join(folder_path, f"PO_Extract_{timestamp}.xlsx")

# Save to Excel
df.to_excel(output_file, index=False)

print(f"Extraction complete! File saved as: {output_file}")

