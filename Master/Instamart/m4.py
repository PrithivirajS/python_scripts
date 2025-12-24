import os
import pandas as pd
from datetime import datetime
import re

# Get current script directory
script_dir = os.path.dirname(os.path.abspath(__file__))

# Define the Raw folder path
raw_folder = os.path.join(script_dir, "Raw")

# Check if Raw folder exists
if not os.path.exists(raw_folder):
    print(f"'Raw' folder not found in path: {script_dir}")
    exit(1)

# Timestamp for folder and file naming
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

# Create the output subfolder inside Raw
output_folder = os.path.join(raw_folder, f"raw_file_merged_{timestamp}")
os.makedirs(output_folder, exist_ok=True)

# Output file paths
merged_file = os.path.join(output_folder, f"raw_file_merged_{timestamp}.xlsx")
filtered_file = os.path.join(output_folder, f"filtered_data_{timestamp}.xlsx")

# Initialize list to store DataFrames
all_dataframes = []

# === STEP 1: Read and merge raw Excel files ===
for file_name in os.listdir(raw_folder):
    if file_name.endswith(".xlsx"):
        file_path = os.path.join(raw_folder, file_name)
        try:
            df = pd.read_excel(file_path, skiprows=6)
            df_cleaned = df.dropna(subset=[df.columns[0], df.columns[1]], how='all')
            all_dataframes.append(df_cleaned)
            print(f"Processed: {file_name}")
        except Exception as e:
            print(f"Failed to process {file_name}: {e}")

if not all_dataframes:
    print("No Excel files were processed.")
    exit(1)

merged_df = pd.concat(all_dataframes, ignore_index=True)
merged_df.to_excel(merged_file, index=False)
print(f"\nFull merged file saved at:\n{merged_file}")

# === STEP 2: Filter required columns ===
required_columns = [
    "PO Number", "Item Code", "Item Desc", "Hsn Code",
    "Qty", "MRP", "POD ID", "POD Name"
]
missing_columns = [col for col in required_columns if col not in merged_df.columns]
if missing_columns:
    print(f"Missing columns in merged data: {missing_columns}")
    exit(1)

filtered_df = merged_df[required_columns].copy()

# Ensure numeric types
filtered_df["Qty"] = pd.to_numeric(filtered_df["Qty"], errors="coerce")
filtered_df["MRP"] = pd.to_numeric(filtered_df["MRP"], errors="coerce")

# Add Amount column
filtered_df["Amount"] = filtered_df["Qty"] * filtered_df["MRP"]

# Path to master data file
master_file = os.path.join(script_dir, "Master_data.xlsx")
if not os.path.exists(master_file):
    print(f"Master_data.xlsx not found at {script_dir}")
    exit(1)

# === STEP 3: First VLOOKUP from QC - Insta Item Master ===
try:
    item_master_df = pd.read_excel(master_file, sheet_name="QC - Insta Item Master")
except Exception as e:
    print(f"Failed to read QC - Insta Item Master: {e}")
    exit(1)

item_lookup = item_master_df[["Patner SKU Name", "D365 Name", "Item Id"]].drop_duplicates()

filtered_df = filtered_df.merge(
    item_lookup,
    how="left",
    left_on="Item Desc",
    right_on="Patner SKU Name"
)
filtered_df.drop(columns=["Patner SKU Name"], inplace=True, errors="ignore")

# === STEP 4: Second VLOOKUP from QC - Insta Location Master ===
try:
    location_master_df = pd.read_excel(master_file, sheet_name="QC - Insta Location Master")
except Exception as e:
    print(f"Failed to read QC - Insta Location Master: {e}")
    exit(1)

location_lookup = location_master_df[
    ["Partner Customer Name", "D365 Code", "D365 Name", "City", "D365 Billing Name"]
].drop_duplicates()

filtered_df = filtered_df.merge(
    location_lookup,
    how="left",
    left_on="POD Name",
    right_on="Partner Customer Name"
)
filtered_df.drop(columns=["Partner Customer Name"], inplace=True, errors="ignore")

# === STEP 5: Drop unwanted columns ===
cols_to_drop = ["Item Code", "POD ID", "POD Name", "Item Desc"]
filtered_df.drop(columns=[c for c in cols_to_drop if c in filtered_df.columns], inplace=True)


# === STEP 6: Rename columns ===
rename_map = {
    "D365 Name_x": "SKU name",
    "D365 Code": "D365 Customer Code",
    "D365 Name_y": "Customer Name",
    "City": "City Name",
    "Hsn Code": "HSN",
    "Item Id": "Item Codes",
    "D365 Billing Name": "Billing Name",
}
filtered_df.rename(columns=rename_map, inplace=True)

# Clean Customer Name
if "Customer Name" in filtered_df.columns:
    filtered_df["Customer Name"] = (
        filtered_df["Customer Name"]
        .astype(str)
        .str.split(" - ")
        .str[0]
        .str.strip()
    )

# === STEP 6.1: Extract UOM and clean SKU name ===
uom_list = ["100g", "200g", "250g", "450g", "500g"]

def extract_uom_and_clean(sku):
    if not isinstance(sku, str):
        return pd.Series([sku, None])
    for uom in uom_list:
        if uom in sku:
            # Split only on the first occurrence of UOM
            before = sku.split(uom)[0].strip(" -")
            return pd.Series([before, uom])
    return pd.Series([sku, None])

filtered_df[["SKU name", "UOM"]] = filtered_df["SKU name"].apply(extract_uom_and_clean)


# === STEP 7: Save final file ===
filtered_df.to_excel(filtered_file, index=False)
print(f"Filtered file with renamed columns saved at:\n{filtered_file}")


# === STEP 8: Save final file ===
filtered_df.to_excel(filtered_file, index=False)
print(f"✅ Filtered file with SKU cleaning saved at:\n{filtered_file}")
