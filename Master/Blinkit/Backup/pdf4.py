import pdfplumber
import pandas as pd
import re
import os
from datetime import datetime

# 📂 Input folder containing PDFs
input_folder = r"C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\python\Master\Blinkit\Raw_Blinkit_PDF"

# 📂 Subfolder "merge" inside input folder
merge_folder = os.path.join(input_folder, "merge")
os.makedirs(merge_folder, exist_ok=True)

# 📄 Output file with timestamp
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
excel_file = os.path.join(merge_folder, f"purchase_order_items_{timestamp}.xlsx")

# Full column set including SGST %
columns = ["#", "Item Code", "HSN Code", "Product UPC", "Product Description",
           "Basic Cost Price", "SGST %", "IGST %", "CESS %", "ADDT.CESS", "Tax Amt",
           "Landing Rate", "Qty.", "MRP", "Margin%", "Total Amt"]

# Final required columns
final_columns = ["HSN Code", "Product Description", "Qty.", "MRP",
                 "Margin%", "Total Amt", "Location", "PO Number"]

all_data = []

# Loop through all PDF files in folder
for file in os.listdir(input_folder):
    if file.lower().endswith(".pdf"):
        pdf_path = os.path.join(input_folder, file)
        rows = []
        moonstone_value = None
        po_number_value = None

        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()

                # 🔹 Extract Location
                if text and "Moonstone -" in text and "Contact Name:" in text and moonstone_value is None:
                    match = re.search(r"(Moonstone\s*-\s*.*?)(?=\s*Contact Name:)", text, re.S)
                    if match:
                        moonstone_value = match.group(1).strip()

                # 🔹 Extract PO Number
                if text and "P.O. Number" in text and "Date :" in text and po_number_value is None:
                    match = re.search(r"P\.O\. Number\s*:\s*(.*?)(?=\s*Date\s*:)", text, re.S)
                    if match:
                        po_number_value = match.group(1).strip()

                # 🔹 Extract table
                table = page.extract_table()
                if table:
                    for row in table:
                        if row[0] == "#" or "Total Quantity" in str(row[0]):
                            continue

                        # Handle SGST % missing
                        if len(row) == len(columns) - 1:
                            row = row[:6] + ["0.00"] + row[6:]

                        if len(row) >= len(columns):
                            rows.append(row[:len(columns)])

        # Build DataFrame for this PDF
        df = pd.DataFrame(rows, columns=columns)

        # Remove first 5 rows
        if len(df) > 5:
            df = df.iloc[5:].reset_index(drop=True)

        # Add Location and PO Number
        if moonstone_value:
            df["Location"] = moonstone_value
        else:
            df["Location"] = "N/A"

        if po_number_value:
            df["PO Number"] = po_number_value
        else:
            df["PO Number"] = "N/A"

        # Keep only final required columns
        df = df[final_columns]

        # Append to master list
        all_data.append(df)

# Merge all PDFs into one DataFrame
if all_data:
    final_df = pd.concat(all_data, ignore_index=True)
    final_df.to_excel(excel_file, index=False)
    print(f"✅ Merged {len(all_data)} PDF files. Final file saved at {excel_file}")
    print(final_df.head())
else:
    print("⚠ No PDF data found in folder.")
