# Foreign Assets & Income Tax Working Tool

A local desktop working-paper application for Indian FY-based reporting. It creates a **new** Excel workbook from selected inputs and independently calculates the supported schedules; it does not copy the original FA Valuation or G&L calculation tabs.

## Run

- Python 3.10+
- Install dependencies: `python -m pip install -r requirements.txt`
- Start: `python run_app.py`
- A graphical desktop session with Tkinter is required.

## Input / workbook mapping

1. Set the FY start year (for FY 2025–26 enter `2025`). The application sets capital-gain/income period to 1 April–31 March, Schedule FA reporting period to 1 January–31 December of the FY start year, and the asset/liability reference date to 31 March of the next year.
2. Select the stock/market-data workbook and map each symbol to its historical price worksheet. It expects columns such as `Date`, `Close/Last`, and `High` (header names may vary slightly). These worksheets are used for independently selected prices and calendar-year high values.
3. Select the INR-rate workbook, sheet, date column, and rate column. No rates are downloaded or invented. Snapshot conversion uses the last supplied rate on or before its date. For purchase/sale conversions, the default matches the supplied workbook's visible formula pattern: last non-zero rate on or before the prior month-end. Confirm that this is the prescribed rate methodology for the relevant income and assessment year before using it.
4. Add one or more transaction `G&L Expanded` workbook(s). The supported import uses `Record Type=Sell` rows and fields for Symbol, Quantity, Date Acquired, Adjusted Cost Basis, Date Sold and Total Proceeds. Acquisition cost/proceeds in foreign currency are source facts; INR values and gain/loss are recalculated by this application.
5. Add PDF statements individually. Selectable text is extracted into the PDF Extraction tab for review. Image-only pages are flagged as requiring OCR/manual extraction; the app does not silently treat OCR output as verified data.
6. Choose an output path and generate. Review the Error Report and all schedules before any filing use.

## Included output tabs

Dashboard, FA Valuation, Capital Gains, Dividend, Other Income, INR Working, Stock Transactions, PDF Extraction, Reconciliation, Tax Summary and Error Report.

## Current boundaries — important

- This is an initial working tool, not a return-filing product or a tax opinion. Dividend, other foreign income, foreign tax credit/Form 67/Schedule TR and tax liability are deliberately **not inferred** from statement text. Those output tabs are provided but remain blank/review-required until structured source mappings and verified tax rules are implemented.
- G&L Expanded imports sale lots. It cannot by itself reconstruct unsold acquisition lots, partial sales, transfers, splits, mergers, vesting/release tax basis, or a complete historical portfolio. Reconcile source holdings and corporate actions before relying on Schedule FA. Current holdings statements can be point-in-time only and are not automatically backcast.
- Market peak calculation is the highest daily `High` found in the supplied history while each imported sale lot existed during the FA calendar year. It uses supplied daily historical prices; it does not interpolate intraday holdings or infer lots not supplied.
- In FA Valuation, the independently calculated USD × shares × supplied rate figures are a workpaper, not a legal conclusion about Schedule FA valuation, ownership, peak, or reportability. The AL shares/cost columns are based only on imported lots and must be reconciled to the taxpayer's 31 March position.
- Capital-gain holding period is shown in days; the tool leaves tax classification unclassified and does not assume rates. Validate the applicable Act, Rules, Finance Act, notified schedules, taxpayer facts and AY instructions.
- The Reconciliation tab provides audit/source traceability for imported rows. A cell-by-cell audit of a separate original calculation workbook is not currently wired into the interface; do not interpret the absence of a formula exception as validation.

The app flags missing prices/rates rather than substituting estimated values. Retain source files and professional review evidence with the generated workbook.
