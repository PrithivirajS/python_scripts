import os
import pandas as pd
from datetime import datetime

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

# Read all Excel files from Raw folder
for file_name in os.listdir(raw_folder):
    if file_name.endswith(".xlsx"):
        file_path = os.path.join(raw_folder, file_name)

        try:
            # Skip first 6 rows
            df = pd.read_excel(file_path, skiprows=6)

            # Drop rows where both Column A and Column B are empty
            df_cleaned = df.dropna(subset=[df.columns[0], df.columns[1]], how='all')

            all_dataframes.append(df_cleaned)
            print(f"Processed: {file_name}")
        except Exception as e:
            print(f"Failed to process {file_name}: {e}")

# Merge and save files
if all_dataframes:
    merged_df = pd.concat(all_dataframes, ignore_index=True)
    merged_df.to_excel(merged_file, index=False)
    print(f"\nFull merged file saved at:\n{merged_file}")

    # Define required columns for filtered file
    required_columns = [
        "PO Number", "Item Code", "Item Desc", "Hsn Code",
        "Qty", "MRP", "POD ID", "POD Name"
    ]

    # Check if all required columns exist
    missing_columns = [col for col in required_columns if col not in merged_df.columns]
    if missing_columns:
        print(f"Missing columns in merged data: {missing_columns}")
        exit(1)

    # Extract and copy only required columns
    filtered_df = merged_df[required_columns].copy()

    # Ensure Qty and MRP are numeric
    filtered_df["Qty"] = pd.to_numeric(filtered_df["Qty"], errors="coerce")
    filtered_df["MRP"] = pd.to_numeric(filtered_df["MRP"], errors="coerce")

    # Add Amount column (Qty * MRP)
    filtered_df["Amount"] = filtered_df["Qty"] * filtered_df["MRP"]

    # =========================
    # VLOOKUP from Master_data.xlsx
    # =========================
    master_file = os.path.join(script_dir, "Master_data.xlsx")
    if not os.path.exists(master_file):
        print(f"Master_data.xlsx not found at {script_dir}")
        exit(1)

    try:
        master_df = pd.read_excel(master_file, sheet_name="QC - Insta Item Master")
    except Exception as e:
        print(f"Failed to read Master_data.xlsx: {e}")
        exit(1)

    # Ensure matching column exists in master
    if "Patner SKU Name" not in master_df.columns:
        print("'Patner SKU Name' column missing in Master_data.xlsx")
        exit(1)

    # Select only relevant columns from master
    master_lookup = master_df[["Patner SKU Name", "D365 Name", "Item Id"]].drop_duplicates()

    # Merge like VLOOKUP: Item Desc (filtered) → Patner SKU Name (master)
    filtered_df = filtered_df.merge(
        master_lookup,
        how="left",
        left_on="Item Desc",
        right_on="Patner SKU Name"
    )

    # Drop 'Patner SKU Name' column after merge
    if "Patner SKU Name" in filtered_df.columns:
        filtered_df.drop(columns=["Patner SKU Name"], inplace=True)

    # =========================
    # Save final filtered file
    # =========================
    filtered_df.to_excel(filtered_file, index=False)
    print(f"Filtered file with VLOOKUP data saved at:\n{filtered_file}")

else:
    print("No Excel files were processed.")
