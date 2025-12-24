import pandas as pd
import os
from pathlib import Path

# Folder with Excel files
input_folder = r"C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\python\File_name"

# Output folder to store the merged Excel
merged_folder = os.path.join(input_folder, "Merged_Files")
os.makedirs(merged_folder, exist_ok=True)

# To store DataFrames for merging
merged_data = []

# Loop through Excel files
for file in os.listdir(input_folder):
    if file.endswith(".xlsx") and not file.startswith("~$"):
        file_path = os.path.join(input_folder, file)
        file_name = Path(file).stem

        try:
            # Read Excel file
            df = pd.read_excel(file_path)

            # Drop Column J (index 9) if exists
            if df.shape[1] > 9:
                df.drop(df.columns[9], axis=1, inplace=True)

            # Generate "File name" column based on Column B content
            file_name_column = [
                file_name if pd.notna(row_val) and str(row_val).strip() != "" else ""
                for row_val in df.iloc[:, 1]  # Column B
            ]

            # Insert or replace 'File name' column
            if "File name" in df.columns:
                df["File name"] = file_name_column
            else:
                df.insert(0, "File name", file_name_column)

            # Save cleaned individual file
            df.to_excel(file_path, index=False)
            print(f"✔ Cleaned: {file}")

            # Append to merged data
            merged_data.append(df)

        except Exception as e:
            print(f"❌ Error in {file}: {e}")

# Merge and save
if merged_data:
    merged_df = pd.concat(merged_data, ignore_index=True)
    merged_path = os.path.join(merged_folder, "All_Merged_Data.xlsx")
    merged_df.to_excel(merged_path, index=False)
    print(f"\n✅ Merged file saved to: {merged_path}")
else:
    print("⚠ No valid files found to merge.")
