# Local tax working-paper tool

A local/offline, one-client-at-a-time organizer for Indian tax working papers based on the supported Morgan Stanley/E*TRADE PDF and Excel layouts in this repository. It creates a review workbook, not an ITR or a filing-ready tax computation. It does not send source files anywhere.

## Use it for another client

For a desktop window, install the dependencies as below, then run `python tax_workpaper_gui.py`. Select the calculation workbook, one or more G&L Expanded workbooks, one or more ByStatus workbooks, and one or more PDFs individually—no input folder selection is required. Choose an output workbook path, client label and periods, then click **Generate workpaper**. The window shows progress and a shortcut to the output folder. Only the selected files are staged temporarily for the run. Tkinter is included with many Python installers; on Linux install the OS package that provides `python3-tk` if it is missing. If the GUI cannot start, use the CLI instructions below.

1. Install Python 3.10+ on the machine.
2. Put **only one client’s** PDFs and Excel exports in a separate local folder. Supported Excel layouts are: a calculation workbook with `FA VALUATION`, `G&L`, `dividend`, and `exchangerate` tabs; one or more `G&L_Expanded` exports; and one or more `Sellable`/ByStatus exports. PDF extraction supports the supplied E*TRADE cash activity layout.
3. From this project directory, install dependencies once:

```sh
python3 -m venv .venv
. .venv/bin/activate          # Windows PowerShell: .venv\\Scripts\\Activate.ps1
pip install -r requirements.txt
```

4. Generate that client’s workpaper, changing folder, neutral label and year parameters as needed:

```sh
python build_tax_working.py \
  --input-dir client-data/client-001 \
  --output workpapers/client-001.xlsx \
  --client-label "Client 001" \
  --financial-year-start 2025 \
  --fa-calendar-year 2025
```

`--financial-year-start 2025` means 1 Apr 2025–31 Mar 2026. `--fa-calendar-year 2025` means 1 Jan–31 Dec 2025. The default periods are those same years. These arguments filter the workpaper; they do not rewrite fixed dates embedded in a source Excel workbook. Use a calculation workbook built for the selected period and review any source-cutoff mismatch reported on the Exceptions tab. Keep each client’s source folder and output separate; use a neutral label, not a PAN or other sensitive identifier. The generated workbook retains file/sheet/page provenance and flags unmatched or uncertain rows.

The browser `index.html` is a separate manual-entry organizer. Its browser storage is not separated by client, so do **not** use one browser profile to retain multiple clients’ records. For separate people, use a distinct local input folder and generated file for each run.

## What the generated workbook contains

- Raw G&L, PDF activity, ByStatus lots, source INR G&L, FA, and income records.
- Period-filtered capital gains/other-income work for the selected financial year and foreign-asset work for the selected calendar year.
- Lot-level ByStatus comparison, PDF-to-G&L sale reconciliation, embedded-Excel FX lookup checks, formula arithmetic checks, and an Exceptions tab.
- The output starts from the selected calculation workbook: its first three sheets (`FA VALUATION`, `G&L`, `dividend`), stock-wise price history, `exchangerate` tab, formulas and saved formula results are preserved. Import/reconciliation tabs are appended. The workbook is set to recalculate when opened in Excel/LibreOffice.

## Limitations and tax review

- The PDF parser is designed for the supplied E*TRADE cash-activity pages. Verify every extracted line against its cited page; different layouts, encrypted files, scans, and image-only pages may not parse.
- G&L/ByStatus matching is not a complete lot-accounting engine. It does not reliably handle every corporate action, partial sale, duplicate row or missing acquisition record.
- It reads FX data from the provided calculation workbook’s `exchangerate` sheet. It does not fetch exchange rates from a government or bank service. Formula agreement with that sheet is not proof that the data source/date is legally appropriate.
- Formula audits test arithmetic and selected workbook lookup mechanics; they do not certify treatment under the applicable Income-tax Act/Rules, classification, residency, cost basis, foreign tax credit, or return schedules.
- Peak/closing foreign-asset amounts, ownership and reporting fields must be reconciled to the correct period and statements. Schedule FA working is not the final Schedule FA form.
- No total tax, surcharge, cess, advance tax, treaty relief, Form 67, or ITR filing is produced. Have an Indian tax professional review the workpaper before filing.

## Privacy and safety

The source documents in this repository include personal financial data. Do not publish this repository or its preview. For use with other people, use separate local folders, do not commit client files, and store generated workpapers securely. `client-data/`, `workpapers/`, `.venv/` and Python cache folders are git-ignored.
