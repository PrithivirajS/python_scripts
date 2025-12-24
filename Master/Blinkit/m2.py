import pdfplumber
import pandas as pd
import re
import os
from datetime import datetime

# 📂 Use script directory as base path
script_dir = os.path.dirname(os.path.abspath(__file__))
input_folder = os.path.join(script_dir, "Raw_Blinkit_PDF")

# 📂 Create Blinkit_data folder (no timestamp)
result_folder = os.path.join(script_dir, "Blinkit_data")
os.makedirs(result_folder, exist_ok=True)

# 📄 Output file with timestamp (only in file name, not folder)
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
excel_file = os.path.join(result_folder, f"Blinkit_final_{timestamp}.xlsx")

# 📄 Master file path
master_file = os.path.join(script_dir, "Blinkit_Master.xlsx")

# Sheet names
item_master_sheet = "Item Master"
customer_master_sheet = "Customer master"
billing_master_sheet = "Customer Billing Name"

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
            df["Location"] = re.sub(r"^Moonstone\s*-\s*", "", moonstone_value).strip()
        else:
            df["Location"] = "N/A"

        if po_number_value:
            # 🔹 Keep only the first line (drop "PAN ..." if present)
            first_line = po_number_value.splitlines()[0].strip()
            df["PO Number"] = first_line
        else:
            df["PO Number"] = "N/A"

        # Keep only required columns
        df = df[final_columns]

        # 🔹 Clean Location → remove "SS " prefix
        df["Location"] = df["Location"].astype(str).str.replace(r"^SS\s+", "", regex=True)

        # 🔹 Add Location Name column
        df["Location Name"] = "Moonstone Ventures LLP - " + df["Location"].str.split().str[0]

        # 🔹 Clean Product Description (remove line breaks, extra spaces)
        df["Product Description"] = df["Product Description"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()

        # 🔹 Clean HSN Code (remove spaces & newlines)
        df["HSN Code"] = df["HSN Code"].astype(str).str.replace(r"\s+", "", regex=True)

        # Append to master list
        all_data.append(df)

# Merge all PDFs into one DataFrame
if all_data:
    final_df = pd.concat(all_data, ignore_index=True)

    # 🔹 Load Item Master
    item_master_df = pd.read_excel(master_file, sheet_name=item_master_sheet)

    # 🔹 Merge with Item Master
    merged_df = pd.merge(
        final_df,
        item_master_df[["Partner Name", "D365 Name", "Item Id"]],
        how="left",
        left_on="Product Description",
        right_on="Partner Name"
    )
    merged_df.rename(columns={
        "D365 Name": "SKU name",
        "Item Id": "Item Code"
    }, inplace=True)
    if "Partner Name" in merged_df.columns:
        merged_df.drop(columns=["Partner Name"], inplace=True)

    # 🔹 Load Customer Master
    customer_master_df = pd.read_excel(master_file, sheet_name=customer_master_sheet)

    # 🔹 Merge with Customer Master
    merged_df = pd.merge(
        merged_df,
        customer_master_df[["Name", "D365 Code"]],
        how="left",
        left_on="Location Name",
        right_on="Name"
    )
    merged_df.rename(columns={
        "D365 Code": "D365 Customer Code"
    }, inplace=True)
    if "Name" in merged_df.columns:
        merged_df.drop(columns=["Name"], inplace=True)

    # 🔹 Load Customer Billing Name
    billing_master_df = pd.read_excel(master_file, sheet_name=billing_master_sheet)

    # 🔹 Merge with Billing Master
    merged_df = pd.merge(
        merged_df,
        billing_master_df[["Client Area", "Billing Name"]],
        how="left",
        left_on="Location",
        right_on="Client Area"
    )
    merged_df.rename(columns={
        "Billing Name": "Store Location"
    }, inplace=True)
    if "Client Area" in merged_df.columns:
        merged_df.drop(columns=["Client Area"], inplace=True)

    # Save to Excel
    merged_df.to_excel(excel_file, index=False)
    print(f"✅ Merged {len(all_data)} PDF files with clean Location & HSN Code, plus Item, Customer & Billing lookups. Final file saved at {excel_file}")
    print(merged_df.head())

else:
    print("⚠ No PDF data found in folder.")
