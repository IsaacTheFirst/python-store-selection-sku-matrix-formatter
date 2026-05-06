"""
SKU Data Matrix Formatter
=========================
Reads a CSV or Excel file and pivots three selected columns into a matrix:
  - One column becomes ROW headers (vertical)
  - One column becomes COLUMN headers (horizontal)
  - One column supplies the VALUES at each intersection

Output is written to a new Excel (.xlsx) file with two sheets:
  - Sheet 1 ("X Matrix"):    an X marks every cell that has a value
  - Sheet 2 ("Rank Matrix"): the raw rank numbers at each intersection

Usage:
    python sku_matrix_formatter.py

Requirements:
    pip install pandas openpyxl
"""

import os
import sys
import pandas as pd


# ──────────────────────────────────────────────
#  Configuration — edit these to match your file
# ──────────────────────────────────────────────
INPUT_FILE  = "sku_data.csv"                        # .csv or .xlsx
ROW_COLUMN  = "STORES"                              # column whose values become row headers
COL_COLUMN  = "ENDCAP"                              # column whose values become column headers
VAL_COLUMN  = "STORE PRIORITY RANK"                 # column whose values fill the matrix cells
OUTPUT_FILE = "sku_matrix_output-mayjune2026.xlsx"  # must be .xlsx for dual-sheet output


def load_file(path: str) -> pd.DataFrame:
    """Load a CSV or Excel file into a DataFrame."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return pd.read_csv(path)
    elif ext in (".xls", ".xlsx"):
        return pd.read_excel(path)
    else:
        sys.exit(f"Unsupported file type: {ext}  (use .csv or .xlsx)")


def build_matrix(df: pd.DataFrame, row_col: str, col_col: str, val_col: str) -> pd.DataFrame:
    """Pivot the data into a matrix with raw values (no aggregation formula)."""
    for col_name in (row_col, col_col, val_col):
        if col_name not in df.columns:
            sys.exit(
                f"Column '{col_name}' not found in file.\n"
                f"Available columns: {list(df.columns)}"
            )

    # If there are duplicate row/col pairs, keep the first occurrence
    matrix = df.pivot_table(
        index=row_col,
        columns=col_col,
        values=val_col,
        aggfunc="first",
    )

    # Remove the axis name labels pandas adds (cleaner output)
    matrix.columns.name = None
    matrix.index.name = None

    return matrix


def build_x_matrix(rank_matrix: pd.DataFrame) -> pd.DataFrame:
    """Return a copy of the matrix with 'X' wherever there is a value, blank elsewhere."""
    return rank_matrix.applymap(lambda v: "X" if pd.notna(v) else "")


def save_dual_sheet_excel(rank_matrix: pd.DataFrame, path: str) -> None:
    """Write both the X matrix and the rank matrix to separate sheets in one .xlsx file."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".xls", ".xlsx"):
        sys.exit(f"Dual-sheet output requires an .xlsx output file, got: {ext}")

    x_matrix = build_x_matrix(rank_matrix)

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        x_matrix.to_excel(writer, sheet_name="X Matrix")
        rank_matrix.to_excel(writer, sheet_name="Rank Matrix")


def main():
    # ── 1. Load ──────────────────────────────
    if not os.path.isfile(INPUT_FILE):
        sys.exit(f"File not found: {INPUT_FILE}")

    print(f"Reading {INPUT_FILE} ...")
    df = load_file(INPUT_FILE)
    print(f"  Rows loaded : {len(df)}")
    print(f"  Columns     : {list(df.columns)}")

    # ── 2. Build matrix ──────────────────────
    print(f"\nBuilding matrix ...")
    print(f"  Row headers : {ROW_COLUMN}")
    print(f"  Col headers : {COL_COLUMN}")
    print(f"  Values      : {VAL_COLUMN}")

    rank_matrix = build_matrix(df, ROW_COLUMN, COL_COLUMN, VAL_COLUMN)

    print(f"\nMatrix shape: {rank_matrix.shape[0]} rows x {rank_matrix.shape[1]} columns")
    print("\nPreview (rank values):")
    print(rank_matrix.to_string())

    # ── 3. Save ──────────────────────────────
    save_dual_sheet_excel(rank_matrix, OUTPUT_FILE)
    print(f"\nSaved to {OUTPUT_FILE}")
    print("  Sheet 1 — 'X Matrix'   : X marks every filled cell")
    print("  Sheet 2 — 'Rank Matrix': raw rank numbers")


if __name__ == "__main__":
    main()
