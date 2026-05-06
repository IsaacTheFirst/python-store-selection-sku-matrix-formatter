# SKU Matrix Formatter — How-To Guide

## What It Does

This script takes a flat CSV or Excel file containing store/SKU selection data and reorganizes it into a pivot-style matrix. The result is a single Excel workbook with **two sheets**:

| Sheet | Name | Contents |
|-------|------|----------|
| 1 | X Matrix | An **X** in every cell where a store carries that SKU/endcap — blank otherwise |
| 2 | Rank Matrix | The **store priority rank number** at each intersection (same as the raw data) |

The X Matrix sheet is useful for a quick visual read of which stores carry which items. The Rank Matrix sheet preserves the actual priority numbers for sorting or scoring.

---

## Requirements

Python 3.8+ with two libraries:

```bash
pip install pandas openpyxl
```

---

## Setup

1. Place `sku_matrix_formatter.py` in the same folder as your data file.
2. Open the script and edit the four configuration variables near the top:

```python
INPUT_FILE  = "sku_data.csv"                        # your input file (.csv or .xlsx)
ROW_COLUMN  = "STORES"                              # column that becomes row headers
COL_COLUMN  = "ENDCAP"                              # column that becomes column headers
VAL_COLUMN  = "STORE PRIORITY RANK"                 # column with the values to pivot
OUTPUT_FILE = "sku_matrix_output-mayjune2026.xlsx"  # name for the output file
```

Match `ROW_COLUMN`, `COL_COLUMN`, and `VAL_COLUMN` exactly to the column headers in your file (case-sensitive).

---

## Running the Script

```bash
python sku_matrix_formatter.py
```

The terminal will print a preview of the rank matrix and confirm where the file was saved:

```
Reading sku_data.csv ...
  Rows loaded : 240
  Columns     : ['STORES', 'ENDCAP', 'STORE PRIORITY RANK']

Building matrix ...
  Row headers : STORES
  Col headers : ENDCAP
  Values      : STORE PRIORITY RANK

Matrix shape: 48 rows x 5 columns

Preview (rank values):
...

Saved to sku_matrix_output-mayjune2026.xlsx
  Sheet 1 — 'X Matrix'   : X marks every filled cell
  Sheet 2 — 'Rank Matrix': raw rank numbers
```

---

## Input File Format

Your input file should be a flat table with one row per store-SKU combination, for example:

| STORES | ENDCAP | STORE PRIORITY RANK |
|--------|--------|---------------------|
| Store A | Cap 1 | 1 |
| Store A | Cap 3 | 2 |
| Store B | Cap 1 | 1 |
| Store B | Cap 2 | 3 |

If the same store/endcap pair appears more than once, the script keeps the first occurrence.

---

## Output

A single `.xlsx` file with two sheets. Open it in Excel or Google Sheets — no additional formatting is applied, so you can style it however you like.

---

## Troubleshooting

| Error | Fix |
|-------|-----|
| `File not found: sku_data.csv` | Make sure the input file is in the same folder as the script, or provide the full path in `INPUT_FILE`. |
| `Column 'X' not found in file` | Check spelling and capitalization of `ROW_COLUMN`, `COL_COLUMN`, and `VAL_COLUMN` against your actual column headers. |
| `Unsupported file type` | Input must be `.csv`, `.xls`, or `.xlsx`. Output must be `.xlsx` for the dual-sheet format. |
| Blank output cells | Those store/endcap combinations simply don't exist in the source data — that's expected. |
