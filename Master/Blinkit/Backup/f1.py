import os
import re
from datetime import datetime
import pandas as pd
import fitz  # PyMuPDF
from openpyxl import load_workbook
from openpyxl.styles import Alignment

folder_path = "Raw_PDF"
data = []

for file_name in os.listdir(folder_path):
    if not file_name.lower().endswith(".pdf"):
        continue

    file_path = os.path.join(folder_path, file_name)
    print(f"Processing: {file_name}")

    # ---- Extract PDF text lines ----
    pdf_document = fitz.open(file_path)
    text_lines = []
    for page in pdf_document:
        text_lines.extend(page.get_text().splitlines())
    pdf_document.close()

    full_text = "\n".join(text_lines)

    # ---- Extract P.O. Number ----
    po_match = re.search(r"P\.O\. Number\s*:\s*(\d+)", full_text)
    po_number = po_match.group(1) if po_match else ""

    # ---- Auto-detect Moonstone branch/location ----
    branch_value = "Moonstone"
    for line in text_lines:
        if re.match(r"(?i)^Moonstone\s*-\s*.*", line.strip()):
            branch_value = line.strip()
            break

    # ---- Find table start (row number followed by item code) ----
    start_idx = None
    for i, line in enumerate(text_lines):
        if re.match(r"^\d+\s+\d{5,}", line.strip()):  # number + 5+ digit item code
            start_idx = i
            break

    # ---- Find table end ----
    end_idx = None
    for i, line in enumerate(text_lines):
        if re.search(r"(?i)Total\s+Quantity", line):
            end_idx = i
            break

    if start_idx is None or end_idx is None:
        print(f"⚠ Could not locate table for {file_name}")
        continue

    # ---- Parse rows ----
    current_row_parts = []
    current_row_desc_lines = []
    for line in text_lines[start_idx:end_idx]:
        if re.match(r"^\d+\s+\d{5,}", line):  # New row start
            if current_row_parts:
                parts = current_row_parts
                # Save the previous row
                data.append({
                    "P.O. Number": po_number,
                    "Moonstone": branch_value,
                    "#": parts[0],
                    "ItemCode": parts[1],
                    "HSNCode": parts[2],
                    "Product UPC": parts[3],
                    "Product Description": "\n".join(current_row_desc_lines).strip(),
                    "Basic Cost Price": parts[-10],
                    "IGST %": parts[-9],
                    "CESS %": parts[-8],
                    "ADDT.CESS": parts[-7],
                    "Tax Amt": parts[-6],
                    "Landing Rate": parts[-5],
                    "Qty.": parts[-4],
                    "MRP": parts[-3],
                    "Margin %": parts[-2],
                    "Total Amt": parts[-1],
                })
            current_row_parts = line.split()
            desc_start = 4
            desc_end = len(current_row_parts) - 10
            current_row_desc_lines = [" ".join(current_row_parts[desc_start:desc_end])]
        else:
            # Continuation of description
            current_row_parts.extend(line.split())
            current_row_desc_lines.append(line.strip())

    # Save last row
    if current_row_parts:
        parts = current_row_parts
        data.append({
            "P.O. Number": po_number,
            "Moonstone": branch_value,
            "#": parts[0],
            "ItemCode": parts[1],
            "HSNCode": parts[2],
            "Product UPC": parts[3],
            "Product Description": "\n".join(current_row_desc_lines).strip(),
            "Basic Cost Price": parts[-10],
            "IGST %": parts[-9],
            "CESS %": parts[-8],
            "ADDT.CESS": parts[-7],
            "Tax Amt": parts[-6],
            "Landing Rate": parts[-5],
            "Qty.": parts[-4],
            "MRP": parts[-3],
            "Margin %": parts[-2],
            "Total Amt": parts[-1],
        })

# ---- Save to Excel ----
if data:
    columns_order = [
        "P.O. Number", "Moonstone", "#", "ItemCode", "HSNCode",
        "Product UPC", "Product Description", "Basic Cost Price",
        "IGST %", "CESS %", "ADDT.CESS", "Tax Amt",
        "Landing Rate", "Qty.", "MRP", "Margin %", "Total Amt"
    ]
    df = pd.DataFrame(data, columns=columns_order)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    output_file = os.path.join(folder_path, f"PO_Extract_{timestamp}.xlsx")
    df.to_excel(output_file, index=False)

    # Wrap text in Product Description
    wb = load_workbook(output_file)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=7):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True)
    wb.save(output_file)

    print(f"\n✅ Extraction complete! Saved to: {output_file}")
else:
    print("\n⚠ No data extracted — check PDF formatting differences.")
