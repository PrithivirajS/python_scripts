import os
import re
from datetime import datetime
import pandas as pd
import fitz  # PyMuPDF

# Folder containing your PDFs
folder_path = "Raw_PDF"

# Store results for all PDFs
data = []

# Loop through all PDF files in the folder
for file_name in os.listdir(folder_path):
    if file_name.lower().endswith(".pdf"):
        file_path = os.path.join(folder_path, file_name)
        print(f"Processing: {file_name}")

        # Open and read PDF text
        pdf_document = fitz.open(file_path)
        full_text = ""
        for page in pdf_document:
            full_text += page.get_text()
        pdf_document.close()

        # -------- HEADER EXTRACTION --------
        # 1. P.O. Number
        po_match = re.search(r"P\.O\. Number\s*:\s*([^\n\r]+)", full_text)
        po_number = po_match.group(1).strip() if po_match else ""

        # 2. Delivered To — formatted as "First line - Last line"
        delivered_to_match = re.search(r"Delivered\s*To\s*:(.*?)GST No", full_text, re.S)
        if delivered_to_match:
            block = delivered_to_match.group(1).strip()
            lines = [l.strip() for l in block.splitlines() if l.strip()]
            if len(lines) >= 2:
                delivered_to = f"{lines[0]} - {lines[-1]}"
            elif lines:
                delivered_to = lines[0]
            else:
                delivered_to = ""
        else:
            delivered_to = ""

        # 3. Moonstone (company name)
        moonstone_match = re.search(r"(Moonstone[^\n\r]*)", full_text, re.I)
        moonstone_name = moonstone_match.group(1).strip() if moonstone_match else ""

        # -------- TABLE EXTRACTION --------
        lines = full_text.splitlines()
        table_start_index = None

        # Find table header
        for idx, line in enumerate(lines):
            if ("Item" in line and "Code" in line) and "HSN" in " ".join(lines[idx:idx+2]):
                table_start_index = idx + 1
                break

        if not table_start_index:
            print(f"⚠ Could not find table header in {file_name}")
            continue

        # Loop through each row below the header
        for row in lines[table_start_index:]:
            if not row.strip() or "Total" in row:
                break

            parts = row.split()
            if len(parts) < 5:
                continue  # Skip incomplete lines

            # Assume: ItemCode HSNCode Desc... Qty MRP
            item_code = parts[0]
            hsn_code = parts[1]
            qty = parts[-2]
            mrp = parts[-1]
            product_desc = " ".join(parts[2:-2])

            data.append({
                "P.O. Number": po_number,
                "Delivered To": delivered_to,
                "Moonstone": moonstone_name,
                "Item Code": item_code,
                "HSN Code": hsn_code,
                "Product Description": product_desc,
                "Qty.": qty,
                "MRP": mrp
            })

# -------- SAVE TO EXCEL --------
if data:
    df = pd.DataFrame(data)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    output_file = os.path.join(folder_path, f"PO_Extract_{timestamp}.xlsx")
    df.to_excel(output_file, index=False)
    print(f"\n✅ Extraction complete! File saved: {output_file}")
else:
    print("\n⚠ No data extracted. Check your PDF text layout.")
