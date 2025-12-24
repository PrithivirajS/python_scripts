import pandas as pd
import os
from pathlib import Path
from datetime import datetime

# Get the directory where the script is located
base_path = Path(__file__).parent

# Loop through all subfolders in the script directory
for folder in base_path.iterdir():
    if folder.is_dir():
        merged_data = []
        print(f"📂 Processing folder: {folder.name}")

        for file in folder.iterdir():
            if (file.suffix in [".xlsx", ".xls"]) and not file.name.startswith("~$"):
                try:
                    df = pd.read_excel(file, sheet_name='Sheet1', dtype=str, header=0)

                    # Clean column names
                    df.columns = [str(col).strip() for col in df.columns]

                    # Only strip string-type cells (avoid converting all types to string)
                    for col in df.select_dtypes(include='object').columns:
                        df[col] = df[col].map(lambda x: x.strip() if isinstance(x, str) else x)

                    # Drop rows where both first two columns are empty
                    if df.shape[1] >= 2:
                        df = df[~(df.iloc[:, 0].isna() & df.iloc[:, 1].isna())]

                    # Drop completely empty rows and columns
                    df = df.dropna(axis=0, how='all')
                    df = df.dropna(axis=1, how='all')

                    if not df.empty:
                        merged_data.append(df)

                except Exception as e:
                    print(f"⚠️ Error reading {file.name}: {e}")

        if merged_data:
            try:
                final_df = pd.concat(merged_data, ignore_index=True)

                # Create output folder
                output_folder = folder / "merged_files"
                output_folder.mkdir(exist_ok=True)

                # Output file name with timestamp
                timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
                output_file = output_folder / f"Inventory_merge_{timestamp}.xlsx"

                final_df.to_excel(output_file, index=False)
                print(f"✅ Merged file saved: {output_file}")

            except Exception as merge_error:
                print(f"❌ Error merging data in folder {folder.name}: {merge_error}")
        else:
            print(f"⚠️ No usable data found in folder: {folder.name}")
