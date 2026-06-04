"""
diagnose_columns.py
───────────────────
Prints the exact column names and first non-empty value from your .xlsx
so we can fix the column map in run_local.py.

Usage:
    python diagnose_columns.py --file volunteer_responses.xlsx
"""

import sys
import argparse
import pandas as pd

parser = argparse.ArgumentParser()
parser.add_argument("--file", "-f", required=True)
args = parser.parse_args()

df = pd.read_excel(args.file, dtype=str)

print(f"\nFound {len(df.columns)} columns, {len(df)} rows\n")
print(f"{'#':<4} {'EXACT COLUMN NAME':<80} {'FIRST NON-EMPTY VALUE'}")
print("─" * 120)

for i, col in enumerate(df.columns):
    # Show repr so invisible chars (\xa0, \n, spaces) are visible
    sample = ""
    for val in df[col]:
        if pd.notna(val) and str(val).strip():
            sample = str(val)[:60]
            break
    print(f"{i:<4} {repr(col):<80} {sample}")

print()
print("── Raw column list (copy-paste ready) ──")
for col in df.columns:
    print(repr(col))