import pdfplumber
import pandas as pd
import re
import os
from datetime import datetime

# Base folder containing your PDFs
base_folder = r"C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\python\Master\Blinkit\Raw_Blinkit_PDF"

# Create subfolder with date & time stamp
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_folder = os.path.join(base_folder, timestamp)
os.makedirs(output_folder, exist_ok=True)

# Output merged Excel file
excel_file = os.path.join(output_folder, f"merged_{timestamp}.xlsx")

columns = ["#", "Item Code", "HSN Code", "Product UPC", "Product Description",
           "Basic Cost Price", "IGST %", "CESS %", "ADDT.CESS", "Tax Amt",
           "Landing Rate", "Qty.", "MRP", "Margin%", "Total Amt"]

all_data = []

# Loop through all PDFs in the folder
for pdf_file in os.listdir(base_folder):
    if pdf_file.lower().endswith(".pdf"):
        pdf_path = os.path.join(base_folder, pdf_file)
        rows = []
        moonstone_value = None

        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                # Extract "Moonstone - ..." text
                text = page.extract_text()
                if text and "Moonstone -" in text and "Contact Name:" in text and moonstone_value is None:
                    match = re.search(r"(Moonstone\s*-\s*.*?)(?=\s*Contact Name:)", text, re.S)
                    if match:
                        moonstone_value = match.group(1).strip()

                # Extract table
                table = page.extract_table()
                if table:
                    for row in table:
                        if row[0] == "#" or "Total Quantity" in str(row[0]):
                            continue
                        if len(row) >= len(columns):
                            rows.append(row[:len(columns)])

        # Convert PDF rows into DataFrame
        if rows:
            df = pd.DataFrame(rows, columns=columns)
            # Remove first 5 rows if present
            if len(df) > 5:
                df = df.iloc[5:].reset_index(drop=True)
            # Add Moonstone value column
            if moonstone_value:
                df["Location"] = moonstone_value
            # Add source PDF filename column (optional, good for tracking)
            df["Source File"] = pdf_file
            # Append to master list
            all_data.append(df)

# Merge all DataFrames
if all_data:
    final_df = pd.concat(all_data, ignore_index=True)
    final_df.to_excel(excel_file, index=False)
    print(f"✅ Processed {len(all_data)} PDFs and saved merged file: {excel_file}")
else:
    print("⚠ No valid tables found in PDFs.")
