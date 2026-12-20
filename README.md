# PIF 2026 Processor

A Windows command-line tool that takes the **PIF MONITORING 2026** workbook, enriches it with data from several lookup files, and exports a formatted **PIF PEN RATE** workbook (`.xlsb`, or `.xlsx`).

## About

> Automates the PIF 2026 monitoring report: loads the main workbook and 8 lookup files in parallel, applies the field result, pullout, masterlist, criteria, payment, tagging, printing and field man rules, then exports a formatted Excel file (XLSB/XLSX) with a live progress display in the console.

Suggested GitHub topics: `python` `pandas` `excel` `xlsxwriter` `data-processing` `automation` `windows` `cli`

## Features

- Reads the main file and all lookup files **at the same time** (xlsx / xls / csv).
- Vectorized pandas processing (no row-by-row loops) for large workbooks.
- Fast Excel export with **xlsxwriter**; number formats are applied per column.
- Optional **XLSB** export through Microsoft Excel (COM), with automatic fallback to `.xlsx`.
- Console progress bar with ETA, per-stage timings and `[WARN]` messages for missing lookup files.

## Requirements

- Windows (the XLSB export needs Microsoft Excel installed)
- Python 3.10+
- Packages in `requirements.txt` (`pandas>=2.2`, `openpyxl`, `xlsxwriter`, `python-calamine`, `pywin32`)

## Folder layout

```
pif_2026.py
requirements.txt
run_pif_2026.bat
data/
  PIF MONITORING 2026*.xlsx        <- main file (required)
  FIELD RESULT 2026*               <- lookups (xlsx / xls / csv)
  PULLOUT 2026*
  MASTERLIST 2026*
  CRITERIA 2026*
  PAYMENT 2026*
  NEW VRP ACCOUNTS FOR TAG_RELEASED WITH PIF_JOREM*
  NEW VRP ACCOUNTS FOR TAG_PRINTED WITH PIF_JOREM*
  fieldman*
```

Files are matched by name prefix. If several files match, the newest one is used. Files starting with `~$` (Excel temp files) are ignored. A missing lookup file does not stop the run; it is skipped and a `[WARN]` line is printed.

## Usage

Double-click `run_pif_2026.bat`. On first run it installs the required packages.

Or from a terminal:

```
python pif_2026.py          # exports PIF PEN RATE.xlsb (needs Microsoft Excel)
python pif_2026.py --xlsx   # exports PIF PEN RATE.xlsx only (faster, no Excel needed)
```

The output is saved in the same folder as the main file. If the XLSB export fails (no Excel, no pywin32, or the output file is open), the result is saved as `PIF PEN RATE.xlsx` instead.

## What it adds

Columns appended to the main data:

| Column | Source / rule |
| --- | --- |
| FIELD RESULT, SUB STATUS, FIELD RESULT DATE | FIELD RESULT 2026 (matched by reference code) |
| POUT DATE | PULLOUT 2026 (matched by CH CODE); blank becomes `ACTIVE` |
| POUT / ACTIVE, DISPO STATUS, DISPO SUB-STATUS | MASTERLIST 2026 (matched by CH CODE) |
| CURED/CANCEL | CRITERIA 2026 (DISPO STATUS + SUB-STATUS), default `0` |
| PROCESS COUNT | Running count per `UNIQ` |
| PAYMENT REMARKS | `Payment` if the CH CODE is in PAYMENT 2026, else `No Payment` |
| TAGGED, TAGGED TO | NEW VRP ... RELEASED file, plus the rules below |
| PRINTED | NEW VRP ... PRINTED file, plus the rules below |
| FIELD MAN | fieldman file (matched by reference code), default `UNKNOWN` |

## Business rules

- **Pullout accounts** (`POUT / ACTIVE` = `PULLOUT`) with blank values get `RETURNS` / `PULLOUT` / `PULLOUT` for FIELD RESULT / FIELD RESULT DATE / SUB STATUS.
- **No match in FIELD RESULT 2026** (still blank, not pullout): FIELD RESULT = `NO RESULT`, FIELD RESULT DATE = `PENDING`, SUB STATUS = `PENDING`.
- **CURED + NO RESULT**: FIELD RESULT becomes `CANCEL`.
- **Visited results** (`POS`, `POS W/C`, `PTP`, `TP`, `NEG`): TAGGED and PRINTED are set automatically.
- **CANCEL with a real date** (`PENDING` does not count as a date): TAGGED and PRINTED.
- Anything `TAGGED` is also marked `PRINTED`.
- **TAGGED TO** is filled from the FIELD MAN when it is blank, unless FIELD MAN is `UNKNOWN`.
- Text columns are uppercased, except `REFERENCE CODE`, dates and amounts.

## Output formatting

- Font size 9 for the whole sheet (`EXCEL_FONT_SIZE` in `pif_2026.py`)
- Dates (`AUTOFIELD DATE`, `ENDO DATE`, `FIELD RESULT DATE`, `POUT DATE`): `MM/DD/YYYY`
- Amounts (`OB`, `AMOUNT DUE`): `#,##0.00`
- Sheet name: `PIF 2026`

## Notes

- The `data/` folder contains account data. Do not commit it or the generated reports (see `.gitignore`).
- XLSB conversion through Excel is usually the slowest step. Use `--xlsx` if you do not need XLSB.
- The tool can be packaged with PyInstaller; when frozen it looks for a `data` folder next to the executable.
