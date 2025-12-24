import pandas as pd
import os
from pathlib import Path

# Folder containing Excel files
folder_path = r"C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\python\File_name"

# Loop through each Excel file
for file in os.listdir(folder_path):
    if file.endswith(".xlsx") and not file.startswith("~$"):  # Skip temp files
        file_path = os.path.join(folder_path, file)
        file_name = Path(file).stem

        try:
            # Read Excel file
            df = pd.read_excel(file_path)

            # Skip if 'File name' column already exists
            if "File name" in df.columns:
                print(f"Skipped (already has 'File name'): {file}")
                continue

            # Check values in Column B (index 1), fill only where data exists
            file_name_column = [
                file_name if pd.notna(val) and str(val).strip() != "" else ""
                for val in df.iloc[:, 1]
            ]

            # Insert as first column
            df.insert(0, "File name", file_name_column)

            # Save updated file (overwrite or modify if needed)
            df.to_excel(file_path, index=False)
            print(f"Updated: {file}")

        except Exception as e:
            print(f"Error processing {file}: {e}")
