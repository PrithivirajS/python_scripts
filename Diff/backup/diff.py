import pandas as pd
import os

# ==============================
# CONFIG
# ==============================
# Excel file name (change if needed)
input_file = "D365_sales_report_20251201_074504_30_1.xlsx"

# Output file name
output_file = "Warehouse_LineAmount_Differences.xlsx"

# Sheet names (as per your file)
AVES_SHEET = "Aves_Sales_Merged"
D365_SHEET = "D365_Merged"

# Column names (as per your description)
WAREHOUSE_COL = "WarehouseId"
AMOUNT_COL = "lineAmount"

# ==============================
# READ EXCEL SHEETS
# ==============================
print(f"Reading file: {input_file}")

df_aves = pd.read_excel(input_file, sheet_name=AVES_SHEET)
df_d365 = pd.read_excel(input_file, sheet_name=D365_SHEET)

# ==============================
# GROUP & SUM BY WarehouseId
# ==============================
aves_sum = (
    df_aves
    .groupby(WAREHOUSE_COL, as_index=False)[AMOUNT_COL]
    .sum()
    .rename(columns={AMOUNT_COL: "Aves_lineAmount"})
)

d365_sum = (
    df_d365
    .groupby(WAREHOUSE_COL, as_index=False)[AMOUNT_COL]
    .sum()
    .rename(columns={AMOUNT_COL: "D365_lineAmount"})
)

# ==============================
# MERGE BOTH SUMMARY TABLES
# ==============================
merged = pd.merge(aves_sum, d365_sum, on=WAREHOUSE_COL, how="outer")

# Replace NaN with 0 for missing warehouses on either side
merged[["Aves_lineAmount", "D365_lineAmount"]] = merged[
    ["Aves_lineAmount", "D365_lineAmount"]
].fillna(0)

# Calculate Difference: Aves - D365
merged["Difference"] = merged["Aves_lineAmount"] - merged["D365_lineAmount"]

# ==============================
# FILTER ONLY MISMATCHED WAREHOUSES
# ==============================
diff_only = merged[merged["Difference"] != 0].copy()

# If you want to see in console
print("Warehouses with lineAmount differences:")
print(diff_only)

# Get list of WarehouseIds which have mismatched totals
mismatch_warehouses = diff_only[WAREHOUSE_COL].unique()

# ==============================
# FETCH DETAILED ROWS FOR ONLY MISMATCHED WAREHOUSES
# ==============================
aves_detail_mismatch = df_aves[df_aves[WAREHOUSE_COL].isin(mismatch_warehouses)].copy()
d365_detail_mismatch = df_d365[df_d365[WAREHOUSE_COL].isin(mismatch_warehouses)].copy()

# ==============================
# WRITE OUTPUT TO EXCEL
# ==============================
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    diff_only.to_excel(writer, sheet_name="SummaryByWarehouse_Diff", index=False)
    aves_detail_mismatch.to_excel(writer, sheet_name="Aves_Mismatch_Detail", index=False)
    d365_detail_mismatch.to_excel(writer, sheet_name="D365_Mismatch_Detail", index=False)

print(f"\n✅ Completed.")
print(f"📁 Output file created: {os.path.abspath(output_file)}")
