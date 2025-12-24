#!/usr/bin/env python3
"""
item_wise_asm_stocktime_report.py

Input:
  - Excel file you specify manually (must contain sheet "Raw Data")
Output:
  - Item_Wise_ASM_StockTime_Output.xlsx with sheets:
      1) Raw Data
      2) Item Wise
      3) ASM
      4) Stock Time   <-- new sheet (with hourly columns)
"""

import os
import re
import pandas as pd
import numpy as np
from datetime import datetime

# ------------------ USER CONFIG ------------------
INPUT_FILE = "Fresh Marinades Availablity Report.xlsx"  # <-- set your file here
RAW_SHEET = "Raw Data"
OUTPUT_FILE = "Item_Wise_ASM_StockTime_Output.xlsx"
ITEM_COL = "Item Name"
ASM_COL = "ASM NAME"
AVAIL_COL = "Availability%"
QTY_COL = "GRN Qty"
STORE_COL = "Outlet"
CATEGORY_COL = "Category"
FIRST_GRN_COL = "First grn time"
STOCKOUT_COL = "Stock-Out Time"
# business rules
availability_threshold_pct = 50.0
# hourly columns required (in desired order)
HOUR_COLS = [
    "8:00:00 AM","9:00:00 AM","10:00:00 AM","11:00:00 AM",
    "12:00:00 PM","1:00:00 PM","2:00:00 PM","3:00:00 PM",
    "4:00:00 PM","5:00:00 PM","6:00:00 PM","7:00:00 PM","8:00:00 PM"
]
# -------------------------------------------------

def parse_avail_percent(val):
    if pd.isna(val):
        return np.nan
    s = str(val).strip()
    if s == "":
        return np.nan
    if s.endswith("%"):
        s = s[:-1].strip()
    low = s.lower()
    if low in ("ok", "up", "in stock", "available", "yes", "y", "true", "1", "online", "on"):
        return 100.0
    if low in ("no", "down", "not available", "na", "n", "0", "false", "off"):
        return 0.0
    try:
        f = float(s)
        if 0 <= f <= 1.05:
            return f * 100.0
        return f
    except Exception:
        return np.nan

def safe_hour_label(ts):
    """Return hour label like '8:00:00 AM' without leading zero."""
    if pd.isna(ts):
        return "Unknown"
    try:
        lab = ts.strftime("%I:00:00 %p")
        if lab.startswith("0"):
            lab = lab[1:]
        return lab
    except Exception:
        try:
            return ts.strftime("%-I:00:00 %p")
        except Exception:
            return "Unknown"

def format_pct_series(s):
    return s.apply(lambda v: f"{v:.2f}%" if pd.notna(v) else "")

def main():
    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

    # Read Raw Data
    xls = pd.ExcelFile(INPUT_FILE)
    if RAW_SHEET not in xls.sheet_names:
        raise KeyError(f"Sheet '{RAW_SHEET}' not found. Available sheets: {xls.sheet_names}")
    raw_df = pd.read_excel(xls, sheet_name=RAW_SHEET)

    # Basic cleanup: strip strings
    for c in raw_df.select_dtypes(include=['object']).columns:
        raw_df[c] = raw_df[c].astype(str).str.strip()

    # Parse availability -> numeric percent (0-100)
    if AVAIL_COL in raw_df.columns:
        raw_df["_avail_pct"] = raw_df[AVAIL_COL].apply(parse_avail_percent)
    else:
        raw_df["_avail_pct"] = np.nan

    # parse qty numeric
    if QTY_COL in raw_df.columns:
        raw_df["_qty_num"] = pd.to_numeric(raw_df[QTY_COL], errors="coerce").fillna(0.0)
    else:
        raw_df["_qty_num"] = 0.0

    # -------------------- Item Wise (rows = Item Name) --------------------
    item_avg = raw_df.groupby(ITEM_COL)["_avail_pct"].mean().reset_index().rename(columns={"_avail_pct": "Availability (%)"})
    item_avg["Availability (Formatted)"] = format_pct_series(item_avg["Availability (%)"])

    # -------------------- ASM pivot (rows = ASM NAME, cols = Item Name) --------------------
    asm_pivot = None
    asm_pivot_fmt = None
    if ASM_COL in raw_df.columns:
        asm_pivot = raw_df.pivot_table(index=ASM_COL, columns=ITEM_COL, values="_avail_pct", aggfunc="mean")
        asm_pivot_fmt = asm_pivot.copy()
        for col in asm_pivot_fmt.columns:
            asm_pivot_fmt[col] = asm_pivot_fmt[col].apply(lambda v: f"{v:.2f}%" if pd.notna(v) else "")

    # -------------------- Stock Time sheet --------------------
    # Required base columns in exact order:
    base_cols_order = [
        "Date", ASM_COL, STORE_COL, CATEGORY_COL, ITEM_COL,
        AVAIL_COL, QTY_COL, FIRST_GRN_COL, STOCKOUT_COL
    ]
    # ensure Date parsed as timestamp if exists
    if "Date" in raw_df.columns:
        raw_df["Date_parsed"] = pd.to_datetime(raw_df["Date"], errors="coerce")
    else:
        raw_df["Date_parsed"] = pd.NaT

    # compute is_out flag per sample: avail pct < threshold OR qty == 0
    raw_df["_is_out"] = False
    raw_df.loc[raw_df["_avail_pct"].notna(), "_is_out"] = raw_df.loc[raw_df["_avail_pct"].notna(), "_avail_pct"] < availability_threshold_pct
    # treat zero qty as out as well
    raw_df.loc[raw_df["_qty_num"] == 0, "_is_out"] = True

    # derive hour label
    raw_df["_hour_label"] = raw_df["Date_parsed"].apply(safe_hour_label)

    # group by base columns + hour label, count out-samples (sum of booleans)
    # choose grouping columns present in the data for robust grouping
    present_base_cols = [c for c in base_cols_order if c in raw_df.columns]
    group_cols = present_base_cols + ["_hour_label"]
    grouped = raw_df.groupby(group_cols)["_is_out"].sum().reset_index(name="Out_Count")

    # pivot hour labels into columns
    pivot = grouped.pivot_table(index=present_base_cols, columns="_hour_label", values="Out_Count", fill_value=0).reset_index().infer_objects()

    # ensure all requested HOUR_COLS exist in pivot; if missing, add with 0
    for h in HOUR_COLS:
        if h not in pivot.columns:
            pivot[h] = 0

    # reorder columns: base cols then the HOUR_COLS in requested order
    final_cols = present_base_cols + HOUR_COLS
    # If pivot contains other hour columns (like "Unknown") they will remain after final_cols
    cols_to_write = [c for c in final_cols if c in pivot.columns] + [c for c in pivot.columns if c not in final_cols]
    stock_time_df = pivot[cols_to_write].copy()

    # For user clarity, put the Availability% and GRN Qty and Stock-Out Time columns in the base columns if they exist:
    # If the exact requested ordering is required (Date,ASM,Outlet,Category,Item Name,Availability%,GRN Qty,First grn time,Stock-Out Time,...)
    requested_order = [
        "Date", ASM_COL, STORE_COL, CATEGORY_COL, ITEM_COL, AVAIL_COL, QTY_COL, FIRST_GRN_COL, STOCKOUT_COL
    ]
    # Build final Stock Time df ensuring requested_order columns appear first (if present)
    pre_cols = [c for c in requested_order if c in stock_time_df.columns]
    # then add remaining columns (hours and others)
    other_cols = [c for c in stock_time_df.columns if c not in pre_cols]
    stock_time_df = stock_time_df[pre_cols + other_cols]

    # NOTE: pivot index values (like Date) may be full dates; ensure Date column is in readable form
    if "Date" in stock_time_df.columns:
        try:
            stock_time_df["Date"] = pd.to_datetime(stock_time_df["Date"]).dt.date
        except Exception:
            pass

    # -------------------- WRITE OUTPUT --------------------
    if os.path.exists(OUTPUT_FILE):
        try:
            os.remove(OUTPUT_FILE)
        except Exception:
            pass

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        # Raw Data (original raw dataframe)
        raw_write = raw_df.copy()
        # drop helper cols before writing raw
        for c in ["_avail_pct", "_qty_num", "Date_parsed", "_is_out", "_hour_label"]:
            if c in raw_write.columns:
                raw_write = raw_write.drop(columns=[c])
        raw_write.to_excel(writer, sheet_name="Raw Data", index=False)

        # Item Wise
        item_avg.to_excel(writer, sheet_name="Item Wise", index=False)

        # ASM (formatted)
        if asm_pivot_fmt is not None:
            asm_pivot_fmt.to_excel(writer, sheet_name="ASM")
        else:
            pd.DataFrame({"Note": [f"Column '{ASM_COL}' not present in Raw Data; ASM pivot not generated."]}).to_excel(writer, sheet_name="ASM", index=False)

        # Stock Time (final)
        stock_time_df.to_excel(writer, sheet_name="Stock Time", index=False)

    print(f"Output written to: {OUTPUT_FILE}")
    print("Sheets included: Raw Data, Item Wise, ASM, Stock Time")

if __name__ == "__main__":
    main()
