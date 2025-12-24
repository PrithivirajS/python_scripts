import pandas as pd
import os

# ==============================
# CONFIG
# ==============================
input_file = "D365_sales_report_20251201_074504_30_1.xlsx"
output_file = "Unique_Item_Comparison_Output.xlsx"

AVES_SHEET = "Aves_merged"
D365_SHEET = "D365_merged"

AVES_ITEM_COL = "itemCode"
D365_ITEM_COL = "ItemId"

# ==============================
# READ SHEETS
# ==============================
df_aves = pd.read_excel(input_file, sheet_name=AVES_SHEET)
df_d365 = pd.read_excel(input_file, sheet_name=D365_SHEET)

# ==============================
# GET UNIQUE ROWS (REMOVE DUPLICATES)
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
# MERGE COMMON ITEMS SIDE-BY-SIDE
# ==============================
common_merged = pd.merge(
    aves_common,
    d365_common,
    left_on=AVES_ITEM_COL,
    right_on=D365_ITEM_COL,
    suffixes=("_Aves", "_D365")
)

# ==============================
# WRITE TO EXCEL
# ==============================
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    common_merged.to_excel(writer, sheet_name="Common_Unique_Items", index=False)
    only_in_aves_df.to_excel(writer, sheet_name="Only_In_Aves_Unique", index=False)
    only_in_d365_df.to_excel(writer, sheet_name="Only_In_D365_Unique", index=False)

print("✅ Completed: UNIQUE row comparison done.")
print(f"📁 Output file created: {os.path.abspath(output_file)}")
