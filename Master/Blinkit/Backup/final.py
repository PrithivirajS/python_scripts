import os
import re
from datetime import datetime
import pandas as pd
import fitz  # PyMuPDF
from openpyxl import load_workbook
from openpyxl.styles import Alignment

folder_path = "Raw_PDF"
data = []

def normalize_number(num_str):
    """Remove spaces inside numbers, e.g., '0 .0' -> '0.0'"""
    return re.sub(r"(\d)\s+\.(\d)", r"\1.\2", num_str.strip())

def parse_po_pdf(file_path):
    pdf_document = fitz.open(file_path)
    text_lines = []
    for page in pdf_document:
        text_lines.extend(page.get_text().splitlines())
    pdf_document.close()

    # Normalize spaces in each line
    text_lines = [line.strip() for line in text_lines if line.strip()]

    # Extract PO number
    po_match = re.search(r"P\.O\. Number\s*:\s*(\d+)", "\n".join(text_lines))
    po_number = po_match.group(1) if po_match else ""

    # Extract Moonstone branch/location
    branch_value = "Moonstone"
    for line in text_lines:
        if re.match(r"(?i)^Moonstone\s*-\s*.+", line):
            branch_value = line.strip()
            break

    # Locate table start after "# Item"
    # start_idx = None
    # for i, line in enumerate(text_lines):
    #     if "# Item" in line:
    #         start_idx = i + 1
    #         break
    # if start_idx is None:
    #     print(f"⚠ Could not find table start in {os.path.basename(file_path)}")
    #     return []
    # Locate table start
    start_idx = None
    for i, line in enumerate(text_lines):
        if "# Item" in line or re.search(r"^#\s*Item", line):
            start_idx = i + 1
            break
        # Handle split headers like "#" in one line and "Item Code" next
        if re.match(r"^#\s*$", line) and i + 1 < len(text_lines):
            if re.search(r"(?i)Item\s+Code", text_lines[i+1]):
                start_idx = i + 2
                break
    if start_idx is None:
        # Fallback: detect first row that looks like a table data row
        for i, line in enumerate(text_lines):
            if re.match(r"^\d+\s+\d+\s+\d+\s+\d+", line):
                start_idx = i
                break

    # Locate table end before "Total Quantity"
    end_idx = None
    for i in range(start_idx, len(text_lines)):
        if re.search(r"(?i)Total\s+Quantity", text_lines[i]):
            end_idx = i
            break
    if end_idx is None:
        print(f"⚠ Could not find table end in {os.path.basename(file_path)}")
        return []

    # Parse rows
    rows = []
    buffer = []
    for line in text_lines[start_idx:end_idx]:
        # New row starts with: RowNo ItemCode HSNCode UPC (all numbers)
        if re.match(r"^\d+\s+\d+\s+\d+\s+\d+", line):
            if buffer:
                rows.append(" ".join(buffer))
                buffer = []
            buffer.append(line)
        else:
            buffer.append(line)
    if buffer:
        rows.append(" ".join(buffer))

    # Extract columns from each merged row
    extracted = []
    for row in rows:
        # Normalize numbers inside the row
        row = normalize_number(row)
        parts = row.split()

        try:
            extracted.append({
                "P.O. Number": po_number,
                "Moonstone": branch_value,
                "#": parts[0],
                "ItemCode": parts[1],
                "HSNCode": parts[2],
                "Product UPC": parts[3],
                "Product Description": " ".join(parts[4:-10]),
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
        except Exception as e:
            print(f"⚠ Row parse error in {os.path.basename(file_path)}: {e}")

    return extracted

# Process all PDFs
for file_name in os.listdir(folder_path):
    if file_name.lower().endswith(".pdf"):
        file_path = os.path.join(folder_path, file_name)
        print(f"Processing: {file_name}")
        try:
            data.extend(parse_po_pdf(file_path))
        except Exception as e:
            print(f"⚠ Error processing {file_name}: {e}")

# Save to Excel
if data:
    columns_order = [
        "P.O. Number", "Moonstone", "#", "ItemCode", "HSNCode",
        "Product UPC", "Product Description", "Basic Cost Price",
        "IGST %", "CESS %", "ADDT.CESS", "Tax Amt",
        "Landing Rate", "Qty.", "MRP", "Margin %", "Total Amt"
    ]
    df = pd.DataFrame(data, columns=columns_order)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    output_path = os.path.join(folder_path, f"PO_Extract_{timestamp}.xlsx")
    df.to_excel(output_path, index=False)

    # Wrap text for Product Description
    wb = load_workbook(output_path)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=7):  # column 7 = Product Description
        for cell in row:
            cell.alignment = Alignment(wrap_text=True)
    wb.save(output_path)

    print(f"\n✅ Extraction complete! Saved to: {output_path}")
else:
    print("\n⚠ No data extracted — please check PDF text layout.")
