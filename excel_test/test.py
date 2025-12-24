import pandas as pd
import os

# =========================
# INPUT EXCEL FILE NAME
# =========================
input_file = "sales_swiggy.xlsx"   # <-- Change your Excel file name here

# =========================
# OUTPUT FILE NAME
# =========================
file_name, ext = os.path.splitext(input_file)
output_file = f"{file_name}_cleaned{ext}"

# =========================
# READ EXCEL
# =========================
df = pd.read_excel(input_file)

# =========================
# CHECK COLUMN
# =========================
if "id" not in df.columns:
    raise ValueError("Column 'id' not found in the Excel file")

# =========================
# CLEAN DATA
# =========================

# Remove rows where id is empty / NaN
df = df[df["id"].notna()]

# Convert id to string (safe check)
df["id"] = df["id"].astype(str)

# Remove rows where id contains backslash '\'
df = df[~df["id"].str.contains("\\\\", regex=True)]

# =========================
# SAVE OUTPUT
# =========================
df.to_excel(output_file, index=False)

print("[INFO] Excel cleanup completed successfully")
print(f"[INFO] Output file: {output_file}")
print(f"[INFO] Remaining rows: {len(df)}")
