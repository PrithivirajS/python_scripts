#!/usr/bin/env python3
"""
item_wise_and_asm_report.py

Input:
  - Excel file you specify manually (must contain sheet "Raw Data")
Output:
  - Item_Wise_and_ASM_Output.xlsx with sheets:
      1) Raw Data        (original Raw Data)
      2) Item Wise       (rows = Item Name, avg Availability%)
      3) ASM             (rows = ASM NAME, columns = Item Name, avg Availability%)
"""

import os
import pandas as pd
import numpy as np

# ------------------ USER CONFIG ------------------
INPUT_FILE = "Fresh Marinades Availablity Report.xlsx"  # <-- set your file here
RAW_SHEET = "Raw Data"
OUTPUT_FILE = "Item_Wise_and_ASM_Output.xlsx"
ITEM_COL = "Item Name"
ASM_COL = "ASM NAME"
AVAIL_COL = "Availability%"
# -------------------------------------------------

def parse_availability(val):
    """Convert raw Availability values to numeric percent (0-100)."""
    if pd.isna(val):
        return np.nan
    s = str(val).strip()
    if s == "":
        return np.nan
    s_low = s.lower()
    # textual positives -> 100%
    if s_low in ("ok", "available", "yes", "true", "up", "in stock", "y", "online", "on"):
        return 100.0
    if s_low in ("no", "not available", "down", "false", "n", "off"):
        return 0.0
    # strip percent sign
    if s.endswith("%"):
        s = s[:-1].strip()
    # numeric parse
    try:
        num = float(s)
        if 0 <= num <= 1.05:
            return num * 100.0
        return num
    except Exception:
        return np.nan

def format_pct_series(s):
    """Return a formatted percent column (string) from numeric percent series (0-100)."""
    return s.apply(lambda v: f"{v:.2f}%" if pd.notna(v) else "")

def main():
    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

    xls = pd.ExcelFile(INPUT_FILE)
    if RAW_SHEET not in xls.sheet_names:
        raise KeyError(f"Sheet '{RAW_SHEET}' not found in {INPUT_FILE}. Sheets present: {xls.sheet_names}")

    # Read Raw Data
    raw_df = pd.read_excel(xls, sheet_name=RAW_SHEET)

    # Basic cleanup: strip string columns
    for c in raw_df.select_dtypes(include=['object']).columns:
        raw_df[c] = raw_df[c].astype(str).str.strip()

    # Validate columns
    if ITEM_COL not in raw_df.columns:
        raise KeyError(f"Column '{ITEM_COL}' not found in Raw Data.")
    if AVAIL_COL not in raw_df.columns:
        # try to auto-detect similar column
        candidates = [c for c in raw_df.columns if "avail" in c.lower() or "availability" in c.lower() or "%" in c]
        if candidates:
            print(f"Warning: '{AVAIL_COL}' not found; using '{candidates[0]}' instead.")
            avail_use = candidates[0]
        else:
            raise KeyError(f"Column '{AVAIL_COL}' not found and no candidate detected.")
    else:
        avail_use = AVAIL_COL

    # Parse availability -> numeric percent (0-100)
    raw_df["_avail_pct"] = raw_df[avail_use].apply(parse_availability)

    # -------------------- ITEM WISE (rows = Item Name) --------------------
    # average availability per item (across all rows)
    item_avg = raw_df.groupby(ITEM_COL)["_avail_pct"].mean().reset_index().rename(columns={"_avail_pct": "Availability (%)"})
    item_avg["Availability (Formatted)"] = format_pct_series(item_avg["Availability (%)"])

    # -------------------- ASM PIVOT (rows = ASM NAME, columns = Item Name) --------------------
    if ASM_COL in raw_df.columns:
        # pivot table with average availability
        asm_pivot = raw_df.pivot_table(index=ASM_COL, columns=ITEM_COL, values="_avail_pct", aggfunc="mean")
        # create a formatted version for human readability
        asm_pivot_fmt = asm_pivot.copy()
        for col in asm_pivot_fmt.columns:
            asm_pivot_fmt[col] = asm_pivot_fmt[col].apply(lambda v: f"{v:.2f}%" if pd.notna(v) else "")
    else:
        asm_pivot = None
        asm_pivot_fmt = None

    # -------------------- WRITE OUTPUT --------------------
    # remove if exists
    if os.path.exists(OUTPUT_FILE):
        try:
            os.remove(OUTPUT_FILE)
        except Exception:
            pass

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        # 1) Raw Data (write original raw dataframe, without helper column)
        raw_write = raw_df.copy()
        # drop helper column before saving
        if "_avail_pct" in raw_write.columns:
            raw_write = raw_write.drop(columns=["_avail_pct"])
        raw_write.to_excel(writer, sheet_name="Raw Data", index=False)

        # 2) Item Wise
        item_avg.to_excel(writer, sheet_name="Item Wise", index=False)

        # 3) ASM
        if asm_pivot_fmt is not None:
            # write formatted pivot
            asm_pivot_fmt.to_excel(writer, sheet_name="ASM")
        else:
            # if ASM not present, write a note sheet
            pd.DataFrame({"Note": [f"Column '{ASM_COL}' not present in Raw Data; ASM pivot not generated."]}).to_excel(writer, sheet_name="ASM", index=False)

    print(f"Output written to: {OUTPUT_FILE}")
    print("Sheets included: Raw Data, Item Wise, ASM")

if __name__ == "__main__":
    main()
