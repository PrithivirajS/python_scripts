import pandas as pd
import os
from pathlib import Path
from datetime import datetime
import re

# Function to normalize text (lowercase, strip spaces, collapse multiple spaces)
def normalize_text(s):
    return re.sub(r"\s+", " ", str(s).strip().lower())

# Get script directory and Raw_Blinkit folder path
script_dir = os.path.dirname(os.path.abspath(__file__))
selected_folder = os.path.join(script_dir, "Raw_Blinkit_Excel")

# Check if Raw_Blinkit folder exists
if not os.path.isdir(selected_folder):
    print(f"❌ 'Raw_Blinkit_Excel' folder not found at: {selected_folder}")
    exit()

processed_data = []
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

# Step 1: Process all Excel files in Raw_Blinkit
files = [f for f in os.listdir(selected_folder) if f.endswith(".xlsx") and not f.startswith("~$")]
if not files:
    print("❌ No Excel files found in the 'Raw_Blinkit_Excel' folder.")
    exit()

for file in files:
    file_path = os.path.join(selected_folder, file)
    file_name = Path(file).stem
    try:
        df = pd.read_excel(file_path)

        # Drop column J (index 9) if exists
        if df.shape[1] > 9:
            df.drop(df.columns[9], axis=1, inplace=True)

        # Add 'File name' column
        file_name_column = [file_name] * len(df)
        if "File name" in df.columns:
            df["File name"] = file_name_column
        else:
            df.insert(0, "File name", file_name_column)

        processed_data.append(df)
        print(f"✅ Processed: {file}")
    except Exception as e:
        print(f"⚠️ Error reading {file}: {e}")

if not processed_data:
    print("❌ No files processed.")
    exit()

# Step 2: Merge all data
merged_df = pd.concat(processed_data, ignore_index=True)
merged_df = merged_df[~(merged_df.iloc[:, 1].isna() & merged_df.iloc[:, 2].isna())]

# Step 3: Create Master Folder and Final_Blinkit file
master_folder_name = "Master_Blinkit"
master_folder_path = os.path.join(script_dir, master_folder_name)
os.makedirs(master_folder_path, exist_ok=True)

final_file_name = f"Blinkit_Excel_{timestamp}.xlsx"
final_file_path = os.path.join(master_folder_path, final_file_name)

# Ensure required columns exist
required_cols = ["File name", "HSN Code", "Quantity", "MRP", "Product Description", "Grammage"]
for col in required_cols:
    if col not in merged_df.columns:
        merged_df[col] = ""

# Calculate Amount
merged_df["Amount"] = merged_df["Quantity"] * merged_df["MRP"]

# Merge Product Description and Grammage into one column
merged_df["Product Description"] = (
    merged_df["Product Description"].astype(str).str.strip()
    + " "
    + merged_df["Grammage"].astype(str).str.strip()
)

# Select final columns
final_df = merged_df[["File name", "HSN Code", "Quantity", "MRP", "Amount", "Product Description"]].copy()

# Step 4: VLOOKUP from Blinkit_Master (case-insensitive, trim, collapse spaces)
master_file_path = os.path.join(script_dir, "Blinkit_Master.xlsx")

if not os.path.exists(master_file_path):
    print(f"⚠️ Master file not found: {master_file_path}")
else:
    try:
        master_df = pd.read_excel(master_file_path, sheet_name="Item Master")

        # Ensure required columns exist in master
        if all(col in master_df.columns for col in ["Partner Name", "D365 Name", "Item Id"]):

            # Normalize text for matching
            final_df["lookup_key"] = final_df["Product Description"].apply(normalize_text)
            master_df["lookup_key"] = master_df["Partner Name"].apply(normalize_text)

            # Perform merge (VLOOKUP equivalent)
            final_df = final_df.merge(
                master_df[["lookup_key", "D365 Name", "Item Id"]],
                on="lookup_key",
                how="left"
            )

            # Drop the temporary lookup_key column
            final_df.drop(columns=["lookup_key"], inplace=True)
             # ✅ Add new column at first position: "file and item id"
            final_df.insert(
                0,
                "file and item id",
                final_df["File name"].astype(str) + "-" + final_df["Item Id"].astype(str)
            )

        else:
            print("⚠️ Required columns missing in Blinkit_Master file.")

    except Exception as e:
        print(f"⚠️ Error reading Blinkit_Master: {e}")

# Save final file directly into Master_Blinkit folder
final_df.to_excel(final_file_path, index=False)
print(f"✅ Final file with VLOOKUP saved to Master folder: {final_file_path}")
