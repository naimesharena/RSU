# Local tax working-paper tool

A local/offline, one-client-at-a-time organizer for Indian tax working papers based on the supported Morgan Stanley/E*TRADE PDF and Excel layouts in this repository. It creates a review workbook, not an ITR or a filing-ready tax computation. It does not send source files anywhere.

## Use it for another client

For a desktop window, install the dependencies as below, then run `python tax_workpaper_gui.py`. Select the calculation workbook, one or more G&L Expanded workbooks, one or more ByStatus workbooks, and one or more PDFs individually—no input folder selection is required. Choose an output workbook path, client label and periods, then click **Generate workpaper**. The window shows progress and a shortcut to the output folder. Only the selected files are staged temporarily for the run. Tkinter is included with many Python installers; on Linux install the OS package that provides `python3-tk` if it is missing. If the GUI cannot start, use the CLI instructions below.

1. Install Python 3.10+ on the machine.
2. Select one client’s files individually in the desktop window. Supported inputs are a calculation workbook with stock-price histories and optional FA/G&L/dividend sheets, one or more `G&L_Expanded` exports, one or more `Sellable`/ByStatus exports, and supported E*TRADE text-based PDF statements. An optional separate INR workbook is available through the CLI.
3. From this project directory, install dependencies once:

```sh
python3 -m venv .venv
. .venv/bin/activate          # Windows PowerShell: .venv\\Scripts\\Activate.ps1
pip install -r requirements.txt
```

4. Or run the generator directly, passing individual file paths (repeat paths after each multi-file option):

```sh
python build_tax_working.py \
  --stock-workbook client-data/client-001/calculation.xlsx \
  --inr-workbook client-data/client-001/inr.xlsx \
  --gl client-data/client-001/GL.xlsx \
  --bystatus client-data/client-001/holdings.xlsx \
  --pdf client-data/client-001/statement.pdf \
  --output workpapers/client-001.xlsx \
  --client-label "Client 001" --fy-start 2025 --fa-year 2025
```

Omit `--inr-workbook` to use the embedded FX table. `--fy-start 2025` means capital gains for 1 Apr 2025–31 Mar 2026; Schedule FA defaults to calendar year 2025 (1 Jan–31 Dec), while AL declaration shares/cost are measured at FY end, 31 Mar 2026. The GUI updates the FA year with FY start by default; the year fields can be changed. Optional `--price-sheets AMD QCOM` and `--fx-sheet exchangerate` select exact sheets; omit them for header-based detection. The GUI exposes these sheet selections. Use a neutral label, not a PAN or other sensitive identifier. Inputs are staged temporarily by the GUI; generated workbooks retain source references and flag review items.

The browser `index.html` is a separate manual-entry organizer. Its browser storage is not separated by client, so do **not** use one browser profile to retain multiple clients’ records. For separate people, use a distinct local input folder and generated file for each run.

## What the generated workbook contains

- Raw G&L, PDF activity, ByStatus lots, source INR G&L, FA, and income records.
- Period-filtered capital gains/other-income work for the selected financial year and foreign-asset work for the selected calendar year.
- Lot-level ByStatus comparison, PDF-to-G&L sale reconciliation, embedded-Excel FX lookup checks, formula arithmetic checks, and an Exceptions tab.
- The workbook is newly built; no source calculation sheet is copied into it. Selected source formula/cached values are compared with a subset of independent recalculations in a Formula Validation tab. This audit is partial and does not imply tax-method validation.

## Limitations and tax review

- The PDF parser is designed for the supplied E*TRADE cash-activity pages. Verify every extracted line against its cited page. Scanned/image-only files may not parse reliably; OCR support is not validated.
- The FA valuation formulas are implemented independently from stock-specific daily close sheets and the exchange-rate table, including prior-month-end acquisition/sale/peak FX lookups, the CY closing-date rules, peak price date window, closing shares, and FY-end AL shares/cost. The included sample workbook was compared row-by-row for 21 source FA lot rows and the requested numeric fields matched its cached values. This is a sample-specific logic check, not universal validation.
- G&L transaction/basis/proceeds data comes from the selected G&L_Expanded exports; this tool adds INR conversion using the exchange-rate lookup and does not rebuild source USD basis. Lot linking and ByStatus matching remain reviewable and are not a complete corporate-action or partial-sale engine.
- It reads FX data from the provided calculation workbook’s `exchangerate` sheet. It does not fetch exchange rates from a government or bank service. Formula agreement with that sheet is not proof that the data source/date is legally appropriate.
- Formula audits test arithmetic and selected workbook lookup mechanics; they do not certify treatment under the applicable Income-tax Act/Rules, classification, residency, cost basis, foreign tax credit, or return schedules.
- Peak/closing foreign-asset amounts, ownership and reporting fields must be reconciled to the correct period and statements. Schedule FA working is not the final Schedule FA form.
- No total tax, surcharge, cess, advance tax, treaty relief, Form 67, or ITR filing is produced. Have an Indian tax professional review the workpaper before filing.

## Privacy and safety

The source documents in this repository include personal financial data. Do not publish this repository or its preview. For use with other people, use separate local folders, do not commit client files, and store generated workpapers securely. `client-data/`, `workpapers/`, `.venv/` and Python cache folders are git-ignored.
