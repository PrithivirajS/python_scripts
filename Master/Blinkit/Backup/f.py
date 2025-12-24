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

    # Extract all text from PDF
    pdf_document = fitz.open(file_path)
    pages_text = [page.get_text() for page in pdf_document]
    pdf_document.close()

    full_text = "\n".join(pages_text)
    lines = full_text.splitlines()

    # --- Extract P.O. Number
    po_match = re.search(r"P\.O\. Number\s*:\s*([0-9]+)", full_text)
    po_number = po_match.group(1) if po_match else ""

    # --- Second column fixed value
    moonstone_value = "Moonstone - Patna Bajrangpuri ES24"

    # --- Locate table start
    start_idx = None
    for i, line in enumerate(lines):
        if line.strip().startswith("1"):  # first product row starts with indexing number
            start_idx = i
            break

    # --- Locate table end
    end_idx = None
    for i, line in enumerate(lines):
        if "Total Quantity" in line:
            end_idx = i
            break

    if start_idx is None or end_idx is None:
        print(f"⚠ Could not find table in {file_name}")
        continue

    # --- Parse table rows preserving line breaks in description
    current_row_parts = []
    current_row_lines = []
    for line in lines[start_idx:end_idx]:
        if re.match(r"^\d+\s+\d+", line):  # New product row detected
            if current_row_parts:  # Save previous row
                item_code = current_row_parts[1]
                hsn_code = current_row_parts[2]
                qty = current_row_parts[-2]
                mrp = current_row_parts[-3] if current_row_parts[-3].replace('.', '', 1).isdigit() else current_row_parts[-1]
                product_desc = "\n".join(current_row_lines)
                data.append({
                    "P.O. Number": po_number,
                    "Moonstone": moonstone_value,
                    "Item Code": item_code,
                    "HSN Code": hsn_code,
                    "Product Description": product_desc,
                    "Qty.": qty,
                    "MRP": mrp
                })
            current_row_parts = line.split()
            current_row_lines = [" ".join(current_row_parts[4:-4])] if len(current_row_parts) > 8 else []
        else:
            current_row_parts.extend(line.split())
            current_row_lines.append(line.strip())

    # --- Save the last row
    if current_row_parts:
        item_code = current_row_parts[1]
        hsn_code = current_row_parts[2]
        qty = current_row_parts[-2]
        mrp = current_row_parts[-3] if current_row_parts[-3].replace('.', '', 1).isdigit() else current_row_parts[-1]
        product_desc = "\n".join(current_row_lines)
        data.append({
            "P.O. Number": po_number,
            "Moonstone": moonstone_value,
            "Item Code": item_code,
            "HSN Code": hsn_code,
            "Product Description": product_desc,
            "Qty.": qty,
            "MRP": mrp
        })

# --- Save to Excel with fixed column order and wrap text
if data:
    df = pd.DataFrame(data, columns=[
        "P.O. Number", "Moonstone", "Item Code",
        "HSN Code", "Product Description", "Qty.", "MRP"
    ])

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    output_file = os.path.join(folder_path, f"PO_Extract_{timestamp}.xlsx")
    df.to_excel(output_file, index=False)

    # Apply wrap text formatting
    wb = load_workbook(output_file)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):  # Column E: Product Description
        for cell in row:
            cell.alignment = Alignment(wrap_text=True)

    wb.save(output_file)
    print(f"\n✅ Extraction complete! File saved with proper column order and wrapped descriptions: {output_file}")

else:
    print("\n⚠ No data extracted. Please check table detection logic.")
