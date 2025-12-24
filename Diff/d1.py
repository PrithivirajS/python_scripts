import pandas as pd
import os

# ==============================
# CONFIG
# ==============================
input_file = "D365_sales_report_20251201_074504_30_1.xlsx"
output_file = "Unique_Item_LineAmount_Comparison.xlsx"

AVES_SHEET = "Aves_merged"
D365_SHEET = "D365_merged"

AVES_ITEM_COL = "itemCode"
D365_ITEM_COL = "ItemId"

AVES_AMOUNT_COL = "lineAmount"   # in Aves_merged
D365_AMOUNT_COL = "LineAmount"   # in D365_merged

D365_NAME_COL = "Name"           # ✅ NEW COLUMN TO ADD

# ==============================
# READ SHEETS
# ==============================
df_aves = pd.read_excel(input_file, sheet_name=AVES_SHEET)
df_d365 = pd.read_excel(input_file, sheet_name=D365_SHEET)

# ==============================
# UNIQUE ROWS PER ITEM
# ==============================
aves_unique_df = df_aves.drop_duplicates(subset=[AVES_ITEM_COL]).copy()
d365_unique_df = df_d365.drop_duplicates(subset=[D365_ITEM_COL]).copy()

aves_items = set(aves_unique_df[AVES_ITEM_COL])
d365_items = set(d365_unique_df[D365_ITEM_COL])

# ==============================
# FIND COMMON & UNIQUE ITEMS
# ==============================
common_items = aves_items & d365_items
only_in_aves_items = aves_items - d365_items
only_in_d365_items = d365_items - aves_items

aves_common = aves_unique_df[aves_unique_df[AVES_ITEM_COL].isin(common_items)].copy()
d365_common = d365_unique_df[d365_unique_df[D365_ITEM_COL].isin(common_items)].copy()

only_in_aves_df = aves_unique_df[aves_unique_df[AVES_ITEM_COL].isin(only_in_aves_items)].copy()
only_in_d365_df = d365_unique_df[d365_unique_df[D365_ITEM_COL].isin(only_in_d365_items)].copy()

# ==============================
# BUILD COMPARISON DATAFRAME FOR LineAmount + Name
# ==============================
aves_cmp = aves_common[[AVES_ITEM_COL, AVES_AMOUNT_COL]].copy()
aves_cmp.rename(columns={
    AVES_ITEM_COL: "ItemCode",
    AVES_AMOUNT_COL: "Aves_lineAmount"
}, inplace=True)

d365_cmp = d365_common[[D365_ITEM_COL, D365_AMOUNT_COL, D365_NAME_COL]].copy()
d365_cmp.rename(columns={
    D365_ITEM_COL: "ItemCode",
    D365_AMOUNT_COL: "D365_lineAmount",
    D365_NAME_COL: "Name"
}, inplace=True)

# ==============================
# MERGE FOR COMPARISON
# ==============================
amount_compare = pd.merge(
    aves_cmp,
    d365_cmp,
    on="ItemCode",
    how="inner"
)

# Ensure numeric
amount_compare["Aves_lineAmount"] = pd.to_numeric(amount_compare["Aves_lineAmount"], errors="coerce")
amount_compare["D365_lineAmount"] = pd.to_numeric(amount_compare["D365_lineAmount"], errors="coerce")

# Add difference column
amount_compare["Difference"] = amount_compare["Aves_lineAmount"] - amount_compare["D365_lineAmount"]

# Filter only mismatched LineAmount rows
amount_mismatch = amount_compare[amount_compare["Difference"] != 0].copy()

# ==============================
# WRITE TO EXCEL
# ==============================
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    aves_common.to_excel(writer, sheet_name="Aves_Common_Unique", index=False)
    d365_common.to_excel(writer, sheet_name="D365_Common_Unique", index=False)

    only_in_aves_df.to_excel(writer, sheet_name="Only_In_Aves_Unique", index=False)
    only_in_d365_df.to_excel(writer, sheet_name="Only_In_D365_Unique", index=False)

    # ✅ FINAL MISMATCH SHEET WITH NAME COLUMN
    amount_mismatch.to_excel(writer, sheet_name="LineAmount_Mismatch", index=False)

print("✅ Completed: LineAmount_Mismatch sheet updated with Name column.")
print(f"📁 Output file created: {os.path.abspath(output_file)}")
