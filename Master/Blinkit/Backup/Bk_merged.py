import pandas as pd
import os
from datetime import datetime

# --- CONFIG ---
master_folder = "Master_Blinkit"
excel_prefix = "Blinkit_Excel"
pdf_prefix = "Blinkit_PDF"
final_prefix = "Blinkit_Final"

# --- Step 1: Find latest Excel & PDF files ---
def get_latest_file(folder, prefix):
    files = [f for f in os.listdir(folder) if f.startswith(prefix) and f.endswith(".xlsx")]
    if not files:
        raise FileNotFoundError(f"No file found for prefix: {prefix}")
    files.sort(key=lambda x: os.path.getmtime(os.path.join(folder, x)), reverse=True)
    return os.path.join(folder, files[0])

excel_file = get_latest_file(master_folder, excel_prefix)
pdf_file = get_latest_file(master_folder, pdf_prefix)

print(f"📂 Latest Excel file: {excel_file}")
print(f"📂 Latest PDF file: {pdf_file}")

# --- Step 2: Read Excel & PDF data ---
excel_cols = ["File name", "HSN Code", "Quantity", "MRP", "Amount", "D365 Name", "Item Id"]
pdf_cols = ["P.O. Number", "Client_Name", "D365 Code", "Billing Name"]

df_excel = pd.read_excel(excel_file, usecols=excel_cols)
df_pdf = pd.read_excel(pdf_file, usecols=pdf_cols)

# --- Step 3: Create matching keys for VLOOKUP ---
df_excel["merge_key"] = df_excel["File name"].astype(str) + df_excel["Item Id"].astype(str)
df_pdf["merge_key"] = df_pdf["P.O. Number"].astype(str) + df_pdf["D365 Code"].astype(str)

# --- Step 4: Merge using new keys ---
merged_df = pd.merge(
    df_excel,
    df_pdf[["merge_key", "Client_Name", "D365 Code", "Billing Name"]],
    on="merge_key",
    how="left"
)

# Drop merge_key column from final output
merged_df.drop(columns=["merge_key"], inplace=True)

# --- Step 5: Save with timestamp ---
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
final_filename = f"{final_prefix}_{timestamp}.xlsx"
final_path = os.path.join(master_folder, final_filename)

merged_df.to_excel(final_path, index=False)
print(f"✅ Final file saved: {final_path}")
