import pandas as pd
import os

# ==============================
# CONFIG
# ==============================
input_file = "D365_sales_report_20251203_074603_02.xlsx"
output_file = "Unique_Item_LineAmount_Comparison.xlsx"

AVES_SHEET = "Aves_merged"
D365_SHEET = "D365_merged"

AVES_ITEM_COL = "itemCode"
D365_ITEM_COL = "ItemId"

AVES_AMOUNT_COL = "lineAmount"
AVES_DISCOUNT_COL = "discountAmount"
AVES_UNITPRICE_COL = "unitPrice"      # ✅ NEW
AVES_QTY_COL = "quantity"             # ✅ NEW

D365_AMOUNT_COL = "LineAmount"
D365_NAME_COL = "Name"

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
# BUILD COMPARISON DATAFRAME
# ==============================
aves_cmp = aves_common[
    [AVES_ITEM_COL, AVES_AMOUNT_COL, AVES_DISCOUNT_COL,
     AVES_UNITPRICE_COL, AVES_QTY_COL]
].copy()

aves_cmp.rename(columns={
    AVES_ITEM_COL: "ItemCode",
    AVES_AMOUNT_COL: "Aves_lineAmount",
    AVES_DISCOUNT_COL: "discountAmount",
    AVES_UNITPRICE_COL: "unitPrice",
    AVES_QTY_COL: "quantity"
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

# ==============================
# ENSURE NUMERIC
# ==============================
num_cols = [
    "Aves_lineAmount", "discountAmount",
    "unitPrice", "quantity",
    "D365_lineAmount"
]

for col in num_cols:
    amount_compare[col] = pd.to_numeric(amount_compare[col], errors="coerce").fillna(0)

# ==============================
# ✅ CALCULATED COLUMNS
# ==============================
# 1️⃣ Existing Discount Logic
amount_compare["Aves_with_discount_value"] = (
    amount_compare["Aves_lineAmount"] - amount_compare["discountAmount"]
)

amount_compare["Diff_Aves_Discount_vs_D365"] = (
    amount_compare["Aves_with_discount_value"] - amount_compare["D365_lineAmount"]
)

amount_compare["Diff_Aves_vs_D365"] = (
    amount_compare["Aves_lineAmount"] - amount_compare["D365_lineAmount"]
)

# ==============================
# ✅ ✅ NEW REQUIRED CALCULATION
# final_line_amount = unitPrice - (discountAmount * quantity)
# ==============================
amount_compare["final_line_amount"] = (
    amount_compare["unitPrice"] -
    (amount_compare["discountAmount"] * amount_compare["quantity"])
)

amount_compare["Diff_Final_vs_D365"] = (
    amount_compare["final_line_amount"] - amount_compare["D365_lineAmount"]
)

# ==============================
# ✅ FILTER ONLY MISMATCH ROWS
# ==============================
amount_mismatch = amount_compare[
    (amount_compare["Diff_Aves_Discount_vs_D365"] != 0) |
    (amount_compare["Diff_Aves_vs_D365"] != 0) |
    (amount_compare["Diff_Final_vs_D365"] != 0)
].copy()

# ==============================
# WRITE TO EXCEL
# ==============================
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    aves_common.to_excel(writer, sheet_name="Aves_Common_Unique", index=False)
    d365_common.to_excel(writer, sheet_name="D365_Common_Unique", index=False)

    only_in_aves_df.to_excel(writer, sheet_name="Only_In_Aves_Unique", index=False)
    only_in_d365_df.to_excel(writer, sheet_name="Only_In_D365_Unique", index=False)

    # ✅ FINAL MISMATCH SHEET WITH ALL DIFFERENCE COLUMNS
    amount_mismatch.to_excel(writer, sheet_name="LineAmount_Mismatch", index=False)

print("✅ Completed: final_line_amount and Diff_Final_vs_D365 added successfully.")
print(f"📁 Output file created: {os.path.abspath(output_file)}")
