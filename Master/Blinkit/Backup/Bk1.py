import pandas as pd
import os
from pathlib import Path
from datetime import datetime

# Get script directory and Raw_Blinkit folder path
script_dir = os.path.dirname(os.path.abspath(__file__))
selected_folder = os.path.join(script_dir, "Raw_Blinkit")

# Check if Raw_Blinkit folder exists
if not os.path.isdir(selected_folder):
    print(f"❌ 'Raw_Blinkit' folder not found at: {selected_folder}")
    exit()

processed_data = []
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

# Step 1: Apply Formula
files = [f for f in os.listdir(selected_folder) if f.endswith(".xlsx") and not f.startswith("~$")]
if not files:
    print("❌ No Excel files found in the 'Raw_Blinkit' folder.")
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

# Step 2: Merge and Save inside Raw_Blinkit
output_folder_name = f"Merged_{timestamp}"
output_folder_path = os.path.join(selected_folder, output_folder_name)
os.makedirs(output_folder_path, exist_ok=True)
merged_file_path = os.path.join(output_folder_path, f"{output_folder_name}.xlsx")

merged_df = pd.concat(processed_data, ignore_index=True)
merged_df = merged_df[~(merged_df.iloc[:, 1].isna() & merged_df.iloc[:, 2].isna())]
merged_df.to_excel(merged_file_path, index=False)

print(f"\n✅ Merged file saved to: {merged_file_path}")

# Step 3: Create Final_Blinkit file
final_file_name = f"Final_Blinkit_{timestamp}.xlsx"
final_file_path = os.path.join(output_folder_path, final_file_name)

# Ensure required columns exist
required_cols = ["File name", "HSN Code", "Quantity", "MRP", "Product Description", "Grammage"]
for col in required_cols:
    if col not in merged_df.columns:
        merged_df[col] = ""

# Calculate Amount
merged_df["Amount"] = merged_df["Quantity"] * merged_df["MRP"]

# Merge Product Description and Grammage into one column
merged_df["Product Description"] = merged_df["Product Description"].astype(str) + " " + merged_df["Grammage"].astype(str)

# Select final columns
final_df = merged_df[["File name", "HSN Code", "Quantity", "MRP", "Amount", "Product Description"]]

# Save final file
final_df.to_excel(final_file_path, index=False)

print(f"✅ Final file saved to: {final_file_path}")
