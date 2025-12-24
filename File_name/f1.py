import pandas as pd
import os
from pathlib import Path

# Folder path containing the Excel files
folder_path = r"C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\python\File_name"

for file in os.listdir(folder_path):
    if file.endswith(".xlsx") and not file.startswith("~$"):
        file_path = os.path.join(folder_path, file)
        file_name = Path(file).stem

        try:
            # Load the Excel file
            df = pd.read_excel(file_path)

            # Step 1: Drop rows where Column B (index 1 — "Item Code") is empty or whitespace
            df = df[df.iloc[:, 1].astype(str).str.strip() != ""]

            # Step 2: Drop Column J (index 9) if needed (optional)
            if df.shape[1] > 9:
                df.drop(df.columns[9], axis=1, inplace=True)

            # Step 3: Add 'File name' column only if it doesn't already exist
            if "File name" not in df.columns:
                df.insert(0, "File name", [file_name] * len(df))

            # Step 4: Save updated file (overwrite original)
            df.to_excel(file_path, index=False)
            print(f"Cleaned and updated: {file}")

        except Exception as e:
            print(f"Error processing {file}: {e}")
