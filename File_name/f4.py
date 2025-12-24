import pandas as pd
import os
from pathlib import Path
from datetime import datetime

# Input folder containing Excel files
input_folder = r"C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\python\File_name"

# Generate timestamp for folder and file naming
timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
output_folder_name = f"Merged_{timestamp}"
output_folder_path = os.path.join(input_folder, output_folder_name)
os.makedirs(output_folder_path, exist_ok=True)

# Path for final merged Excel file
merged_file_path = os.path.join(output_folder_path, f"{output_folder_name}.xlsx")

# Collect all DataFrames
merged_data = []

# Loop through each Excel file
for file in os.listdir(input_folder):
    if file.endswith(".xlsx") and not file.startswith("~$"):
        file_path = os.path.join(input_folder, file)
        file_name = Path(file).stem

        try:
            # Read Excel file
            df = pd.read_excel(file_path)

            # Drop Column J (index 9) if it exists
            if df.shape[1] > 9:
                df.drop(df.columns[9], axis=1, inplace=True)

            # Add 'File name' column
            file_name_column = [file_name] * len(df)
            if "File name" in df.columns:
                df["File name"] = file_name_column
            else:
                df.insert(0, "File name", file_name_column)

            merged_data.append(df)
            print(f"✔ Added: {file}")

        except Exception as e:
            print(f"❌ Error in {file}: {e}")

# Merge and clean
if merged_data:
    merged_df = pd.concat(merged_data, ignore_index=True)

    # Now remove rows where Column B (index 1) is empty or blank
    merged_df = merged_df[merged_df.iloc[:, 1].astype(str).str.strip() != ""]

    # Save the final cleaned merged file
    merged_df.to_excel(merged_file_path, index=False)
    print(f"\n✅ Final merged file saved to:\n{merged_file_path}")
else:
    print("⚠ No valid Excel data to merge.")
