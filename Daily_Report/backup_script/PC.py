import os
import glob
import pandas as pd


#     return real_files[0]
def find_single_excel_file(folder: str) -> str:
    """
    Find exactly one real .xlsx file in the given folder.
    Ignore temporary Excel files that start with '~$'.
    """
    pattern = os.path.join(folder, "*.xlsx")
    files = glob.glob(pattern)

    # Ignore Excel temporary lock files
    real_files = [f for f in files if not os.path.basename(f).startswith("~$")]

    if not real_files:
        raise FileNotFoundError(f"No valid .xlsx files found in folder: {folder}")
    if len(real_files) > 1:
        raise RuntimeError(
            f"More than one .xlsx file found in folder: {folder}\nFiles: {real_files}"
        )

    return real_files[0]


def main():
    # Script folder
    script_folder = os.path.dirname(os.path.abspath(__file__))

    # Find the Excel file
    excel_path = find_single_excel_file(script_folder)
    print(f"Using Excel file: {excel_path}")

    # Read the first sheet (data sheet)
    df = pd.read_excel(excel_path)

    # Clean column names
    df.columns = [str(c).strip() for c in df.columns]

    # Required columns
    required_cols = ["WarehouseName", "ChannelsName", "LineAmount"]
    missing = [c for c in required_cols if c not in df.columns]

    if missing:
        raise ValueError(
            f"Missing columns: {missing}\n"
            f"Available columns: {list(df.columns)}"
        )

    # Create pivot table
    pivot = pd.pivot_table(
        df,
        index="WarehouseName",
        columns="ChannelsName",
        values="LineAmount",
        aggfunc="sum",
        fill_value=0,
        margins=True,           # add totals
        margins_name="Total",   # name for total row/column instead of 'All'
    )

    # Bring index back as a normal column
    pivot = pivot.reset_index()

    # Pivot sheet name
    pivot_sheet_name = "Pivot_Warehouse_Channel"

    # Write back to same file
    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace",
    ) as writer:
        pivot.to_excel(writer, sheet_name=pivot_sheet_name, index=False)

    print(f"Pivot table saved to sheet: {pivot_sheet_name}")
    print("Completed successfully.")


if __name__ == "__main__":
    main()
