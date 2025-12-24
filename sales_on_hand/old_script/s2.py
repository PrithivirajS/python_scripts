import pandas as pd
import glob
from datetime import datetime
import os

# -----------------------------
# Step 1: Find the sales_invoice CSV
# -----------------------------
sales_files = glob.glob("sales_invoice*.csv")
if not sales_files:
    raise FileNotFoundError("No file starting with 'sales_invoice' found.")
sales_file = sales_files[0]

# -----------------------------
# Step 2: Read the sales_invoice CSV
# -----------------------------
df_sales = pd.read_csv(sales_file)

# -----------------------------
# Step 3: Create 'sales_unique_qty' before 'quantity', handle empty batch with underscores
# -----------------------------
required_cols = ['store_code', 'item_code', 'batch']

# Check if all required columns exist
missing_cols = [col for col in required_cols if col not in df_sales.columns]
if missing_cols:
    raise KeyError(f"Missing columns in CSV: {missing_cols}")

# Function to create sales_unique_qty
def create_unique_qty(row):
    parts = [str(row[col]).strip() for col in required_cols if str(row[col]).strip() and str(row[col]).strip().lower() != 'nan']
    return '_'.join(parts)

# Insert 'sales_unique_qty' before 'quantity'
df_sales.insert(
    loc=df_sales.columns.get_loc('quantity'),
    column='sales_unique_qty',
    value=df_sales.apply(create_unique_qty, axis=1)
)

# -----------------------------
# Step 4: Save intermediate Excel with timestamp
# -----------------------------
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
sales_updated_file = f"stores_updated_{timestamp}.xlsx"
df_sales.to_excel(sales_updated_file, index=False)
print(f"Intermediate sales file saved as '{sales_updated_file}'")

# -----------------------------
# Step 5: Find D365_Onhand Excel file
# -----------------------------
d365_files = glob.glob("D365_Onhand*.xlsx")
if not d365_files:
    raise FileNotFoundError("No file starting with 'D365_Onhand' found.")
d365_file = d365_files[0]

# -----------------------------
# Step 6: Read D365_Onhand Excel
# -----------------------------
df_d365 = pd.read_excel(d365_file)
if 'unique_id' not in df_d365.columns or 'System_Qty' not in df_d365.columns:
    raise KeyError("D365_Onhand file must contain 'unique_id' and 'System_Qty' columns")

# -----------------------------
# # Step 7: Clean keys and merge
# # -----------------------------
# # Strip spaces and convert to string
# df_sales['sales_unique_qty'] = df_sales['sales_unique_qty'].astype(str).str.strip()
# df_d365['unique_id'] = df_d365['unique_id'].astype(str).str.strip()

# # Merge to get System_Qty
# df_sales = df_sales.merge(
#     df_d365[['unique_id', 'System_Qty']],
#     left_on='sales_unique_qty',
#     right_on='unique_id',
#     how='left'
# )
# -----------------------------
# Step 7: Clean keys and merge
# -----------------------------
# Strip spaces, convert to string, and remove trailing underscores
df_sales['sales_unique_qty'] = df_sales['sales_unique_qty'].astype(str).str.strip()
df_d365['unique_id'] = df_d365['unique_id'].astype(str).str.strip().str.rstrip('_')

# Merge to get System_Qty
df_sales = df_sales.merge(
    df_d365[['unique_id', 'System_Qty']],
    left_on='sales_unique_qty',
    right_on='unique_id',
    how='left'
)

# -----------------------------
# Step 8: Insert 'on_hand_quantity' after 'quantity'
# -----------------------------
quantity_index = df_sales.columns.get_loc('quantity')
df_sales.insert(quantity_index + 1, 'on_hand_quantity', df_sales['System_Qty'])

# Fill missing matches with 0
df_sales['on_hand_quantity'] = df_sales['on_hand_quantity'].fillna(0)

# -----------------------------
# Step 9: Insert 'onhand_qty/Salesqty' as difference column
# -----------------------------
df_sales.insert(
    quantity_index + 2,  # right after 'on_hand_quantity'
    'onhand_qty/Salesqty',
    df_sales['on_hand_quantity'] - df_sales['quantity']
)

# Drop extra columns from merge
df_sales.drop(columns=['unique_id', 'System_Qty'], inplace=True, errors='ignore')

# -----------------------------
# Step 10: Save final Excel with timestamp
# -----------------------------
final_file = f"stores_updated_final_{timestamp}.xlsx"
df_sales.to_excel(final_file, index=False)
print(f"Final updated file saved as '{final_file}'")
