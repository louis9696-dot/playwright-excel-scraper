# Offline Messy Log Cleaner & Auto Reconciler (v0.1)

A lightweight Python desktop utility that parses unstructured/messy log lines, normalizes amounts and reference IDs, reconciles records against a master ledger Excel file, and exports a multi-sheet reconciliation report.

## Features
- Paste raw log text directly or import `.txt` files.
- Extract structured fields and flag unparsed/corrupted lines without losing data.
- Reconcile against a master ledger (`Matched`, `Amount Mismatch`, `Missing in Ledger`, `Extra in Ledger`, `Unparsed Lines`).
- Export structured results to `.xlsx` and open the output report in one click.

## Project Files
- `main_ui_en.py` — Desktop UI (`Offline Messy Log Cleaner & Auto Reconciler v0.1`)
- `engine.py` — Parsing, cleaning, and ledger reconciliation engine
- `make_demo_en.py` — Sample ledger and messy log generator
- `sample_ledger_en.xlsx` — Sample master ledger input
- `reconcile_result.xlsx` — Sample reconciliation output workbook
