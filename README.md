# Messy monthly Excel files → one clean table + summary

Merges sales workbooks that each use different column names and orders, title rows, date formats and amount formats ("$1.234.567", "249k", "COP 89000"). It also fixes inconsistent spellings ("bogota", "BOGOTA D.C." → "Bogotá"). The output is one workbook with 3 sheets:

| Sheet | Contents |
|---|---|
| Clean data | One row per sale with real dates and numbers, plus the source file and Excel row for traceability |
| Summary by city | Total sales by city and month, with totals |
| Issues log | Every row removed or excluded and why (duplicates, unparseable values) |

## Run
```bash
pip install -r requirements.txt
python make_sample_data.py                 # creates 3 messy demo files in input/
python clean.py input/*.xlsx --out ventas_limpias.xlsx
```
Demo result (included here as `ventas_limpias.xlsx`): 195 input rows → 179 clean rows, 16 duplicates logged.

Nothing is deleted silently: every removed row appears in the Issues log with its file and row number.
