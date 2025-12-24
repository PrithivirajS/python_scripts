#!/usr/bin/env python3
"""
generate_stockout_time.py

Reads the input Excel (Raw Data sheet) and generates:
 - Raw Data (copied)
 - Item Wise (rows = Item Name, avg Availability%)
 - ASM (rows = ASM NAME, cols = Item Name, avg Availability%)
 - Stockout Time (base cols + hourly flags 8AM..8PM -> 1: available, 0: not)

This reproduces the method used in your original 'Stockout Time' sheet:
  - bucket samples into hour labels (e.g. '8:00:00 AM')
  - compute per-sample availability (Availability% parsed OR GRN Qty > 0)
  - pivot with aggfunc = max to get 1/0 hourly flags
"""
import os
import re
import pandas as pd
import numpy as np
from datetime import datetime

# ------------------- CONFIG -------------------
INPUT_FILE = "Fresh Marinades Availablity Report-- 06-12-2025 to 10-12-2025.xlsx"
RAW_SHEET = "Raw Data"
OUTPUT_FILE = "Recreated_Report_with_StockoutTime.xlsx"

# Column names in your file (adjust if different)
DATE_COL = "Date"
ITEM_COL = "Item Name"
ASM_COL = "ASM NAME"
STORE_COL = "Outlet"
CATEGORY_COL = "Category"
AVAIL_COL = "Availability%"
QTY_COL = "GRN Qty"
FIRST_GRN_COL = "First grn time"
STOCKOUT_COL = "Stock-Out Time"

# Hours (exact labels and order you requested)
HOUR_COLS = [
    "8:00:00 AM","9:00:00 AM","10:00:00 AM","11:00:00 AM",
    "12:00:00 PM","1:00:00 PM","2:00:00 PM","3:00:00 PM",
    "4:00:00 PM","5:00:00 PM","6:00:00 PM","7:00:00 PM","8:00:00 PM"
]

# availability threshold: if you want to treat availability% < this as "not available"
# In the original file hourly flags appear to have used direct snapshots (1=available), but we
# parse Availability% and treat textual 'OK' as 100% and use GRN Qty > 0 as fallback.
AVAIL_THRESHOLD_PCT = 50.0
# ------------------------------------------------

def parse_avail_percent(val):
    """Parse Availability% from values like '83.08%', '0.8308', '83.08', 'OK' etc -> numeric percent 0..100 or NaN."""
    if pd.isna(val):
        return np.nan
    s = str(val).strip()
    if s == "":
        return np.nan
    # textual positives
    low = s.lower()
    if low in ("ok", "up", "in stock", "available", "yes", "y", "true", "1", "online", "on"):
        return 100.0
    if low in ("no", "down", "not available", "na", "n", "0", "false", "off"):
        return 0.0
    # remove percent sign if present
    if s.endswith("%"):
        s = s[:-1].strip()
    try:
        f = float(s)
        # if 0..1 fractional
        if 0 <= f <= 1.05:
            return f * 100.0
        return f
    except Exception:
        return np.nan

def hour_label_from_ts(ts):
    """Return label like '8:00:00 AM' from a pandas Timestamp (or NaT -> 'Unknown')."""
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

def compute_stockout_time_sheet(df_raw):
    """Build stockout time pivot DataFrame from raw DataFrame (parsed)."""
    df = df_raw.copy()

    # Parse date/time column into pandas datetime if present
    if DATE_COL in df.columns:
        df["_ts"] = pd.to_datetime(df[DATE_COL], errors="coerce")
    else:
        df["_ts"] = pd.NaT

    # Parse Availability% numeric
    if AVAIL_COL in df.columns:
        df["_avail_pct"] = df[AVAIL_COL].apply(parse_avail_percent)
    else:
        df["_avail_pct"] = np.nan

    # Parse GRN Qty numeric fallback
    if QTY_COL in df.columns:
        df["_qty_num"] = pd.to_numeric(df[QTY_COL], errors="coerce").fillna(0)
    else:
        df["_qty_num"] = 0

    # Per-sample availability boolean:
    # Prefer numeric Availability% if available (>= AVAIL_THRESHOLD_PCT -> available)
    # Otherwise treat GRN Qty > 0 as available; textual 'OK' already handled in parse_avail_percent
    df["_is_available"] = False
    # where we successfully parsed availability number:
    has_avail_num = ~df["_avail_pct"].isna()
    df.loc[has_avail_num, "_is_available"] = df.loc[has_avail_num, "_avail_pct"] >= AVAIL_THRESHOLD_PCT
    # where availability not parsed, fallback to qty>0
    no_avail_num = df["_avail_pct"].isna()
    df.loc[no_avail_num, "_is_available"] = df.loc[no_avail_num, "_qty_num"] > 0

    # derive hour label
    df["_hour_label"] = df["_ts"].apply(hour_label_from_ts)

    # select base grouping columns (use only columns that exist in df, in requested order)
    base_cols = [c for c in [DATE_COL, ASM_COL, STORE_COL, CATEGORY_COL, ITEM_COL, AVAIL_COL, QTY_COL, FIRST_GRN_COL, STOCKOUT_COL] if c in df.columns]

    # For pivot we need values for those base_cols (they are part of index). Keep exactly one row per unique combination.
    # Group by base cols + hour_label and compute max of _is_available (so any available sample in hour -> 1)
    group_cols = base_cols + ["_hour_label"]
    # ensure grouping columns exist in dataframe
    grouped = df.groupby(group_cols)["_is_available"].max().reset_index(name="is_available_max")

    # Pivot: index=base_cols, columns=_hour_label, values=is_available_max, aggfunc=max (already aggregated)
    pivot = grouped.pivot(index=base_cols, columns="_hour_label", values="is_available_max").reset_index()

    # The pivot columns are booleans (True/False) -> convert to 1/0 floats (match original)
    # Some hours may be missing, add them all and fill 0
    for h in HOUR_COLS:
        if h not in pivot.columns:
            pivot[h] = 0
    # convert any other hour columns too but keep requested order first
    # convert boolean -> int (and NaN to 0)
    pivot[HOUR_COLS] = pivot[HOUR_COLS].fillna(False).astype(int)

    # Reorder columns: requested base columns order then HOUR_COLS
    final_base = base_cols  # already in desired order
    final_cols = final_base + HOUR_COLS
    # Ensure any requested base col not in pivot (unlikely) is skipped
    final_cols = [c for c in final_cols if c in pivot.columns]
    # Also append any leftover columns from pivot that weren't expected
    leftover = [c for c in pivot.columns if c not in final_cols]
    final_cols = final_cols + leftover

    pivot = pivot[final_cols]

    # A bit of cleanup for Date column: convert datetime to date if full timestamp present
    if DATE_COL in pivot.columns:
        try:
            pivot[DATE_COL] = pd.to_datetime(pivot[DATE_COL], errors="coerce").dt.date
        except Exception:
            pass

    return pivot

def main():
    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

    xls = pd.ExcelFile(INPUT_FILE)
    sheet = RAW_SHEET if RAW_SHEET in xls.sheet_names else xls.sheet_names[0]
    raw_df = pd.read_excel(xls, sheet_name=sheet)

    # basic trim
    for c in raw_df.select_dtypes(include=['object']).columns:
        raw_df[c] = raw_df[c].astype(str).str.strip()

    # Build Item Wise and ASM (simple average of parsed Availability%)
    raw_df["_avail_pct"] = raw_df[AVAIL_COL].apply(parse_avail_percent) if AVAIL_COL in raw_df.columns else np.nan
    item_wise = raw_df.groupby(ITEM_COL)["_avail_pct"].mean().reset_index().rename(columns={"_avail_pct": "Availability (%)"})
    item_wise["Availability (Formatted)"] = item_wise["Availability (%)"].apply(lambda v: f"{v:.2f}%" if pd.notna(v) else "")

    asm_pivot = None
    if ASM_COL in raw_df.columns:
        asm_pivot = raw_df.pivot_table(index=ASM_COL, columns=ITEM_COL, values="_avail_pct", aggfunc="mean")
        # formatted version
        asm_pivot_fmt = asm_pivot.copy()
        for col in asm_pivot_fmt.columns:
            asm_pivot_fmt[col] = asm_pivot_fmt[col].apply(lambda v: f"{v:.2f}%" if pd.notna(v) else "")

    # Build stockout time pivot to match your sheet
    stockout_df = compute_stockout_time_sheet(raw_df)

    # Write output workbook with sheets: Raw Data, Item Wise, ASM, Stockout Time
    if os.path.exists(OUTPUT_FILE):
        try:
            os.remove(OUTPUT_FILE)
        except Exception:
            pass

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        # Raw Data (write original, without helper columns)
        raw_write = raw_df.copy()
        # drop internal helper cols if present
        for c in ["_avail_pct", "_qty_num", "_ts", "_is_available", "_hour_label"]:
            if c in raw_write.columns:
                raw_write = raw_write.drop(columns=[c])
        raw_write.to_excel(writer, sheet_name="Raw Data", index=False)

        # Item Wise
        item_wise.to_excel(writer, sheet_name="Item Wise", index=False)

        # ASM (formatted)
        if asm_pivot is not None:
            asm_pivot_fmt.to_excel(writer, sheet_name="ASM")
        else:
            pd.DataFrame({"Note": [f"Column '{ASM_COL}' not present; ASM not generated"]}).to_excel(writer, sheet_name="ASM", index=False)

        # Stockout Time (final)
        stockout_df.to_excel(writer, sheet_name="Stockout Time", index=False)

    print(f"Recreated report written to: {OUTPUT_FILE}")
    print("Sheets: Raw Data, Item Wise, ASM, Stockout Time")

if __name__ == "__main__":
    main()
