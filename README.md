# India Tax Workbench (prototype)

A browser-only organizer for Indian individual taxpayers tracking foreign share sales, foreign assets and other income. Open `index.html` directly, or run a local static server:

```sh
python3 -m http.server 8000 --bind 0.0.0.0
```

The interface does not upload records. Entries are persisted in the browser's `localStorage`; use **Download backup (JSON)** before clearing browser data or changing device. CSV export provides separate sections for capital gains, foreign asset records and other income.

## Generate the result workbook from the uploaded Excel files

Install the dependencies and run from the repository folder:

```sh
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
python build_tax_working.py
```

This creates `income_tax_return_working.xlsx` with source tabs, PDF activity extraction, separate FY/CY working tabs, sale reconciliation, formula arithmetic checks and `Exceptions`. Schedule FA working is explicitly calendar-year CY2025 (1 Jan–31 Dec 2025); capital gains / other income are filtered to FY2025-26 (1 Apr 2025–31 Mar 2026). The source workbook's separate columns marked “For AL declaration” are retained in a distinct FY26 AL tab. The current source scan found five G&L sale lots, 21 FA lot rows, 18 source workbook dividend/interest rows, and extracted activity lines from the supplied E*TRADE PDFs. The AMD sale reconciles by date/quantity/proceeds to its PDF; the four QCOM sales are dated May 2026 and no matching statement is uploaded. Sellable lots from both ByStatus workbooks are imported and match 16/16 FA source lots by ticker, acquisition date and quantity; their report-as-of date is missing, so they are for lot-level validation only, not CY2025 valuations. The workbook contains errors such as `#REF!` / `#N/A`; these are specifically surfaced. Formula audit checks arithmetic but does not certify tax-rule treatment. The result is **not a final taxable-income or tax-due computation**.

## What the browser app currently does

- Calculates INR proceeds less INR adjusted cost basis and sale costs for manually entered foreign share lots.
- Keeps foreign asset peak/closing value and ownership/source notes for later Schedule FA review.
- Tracks gross other income and foreign tax withheld separately.
- Shows a transparent summary and export; users classify holding period manually/provisionally.

## Uploaded material reviewed

The repository includes Morgan Stanley/E*TRADE broker statements, expanded AMD/QCOM G&L and holdings workbooks, and a 2025–26 calculation workbook. `build_tax_working.py` parses the statements’ cash-flow activity pages and imports the known Excel layouts locally. It retains the raw PDF line, source filename/page, source workbook/sheet and a sale-reconciliation status. The PDF parser is tailored to these statement layouts; verify every parsed line and treat unparsed or unmatched items as exceptions. It does not read encrypted/image-only PDFs or fully reconstruct broker lot histories.

## Important gaps before production / filing use

- PDF activity extraction is limited to the supplied E*TRADE cash-flow tables; no general-purpose broker parser, automated lot matching, corporate-action handling, or duplicate detection.
- No automatic RBI/Rule 115 or other prescribed exchange-rate sourcing, date-specific valuation, or rate audit trail. FX is explicitly entered by the user.
- No automatic residency, assessment-year, holding-period or capital-gains tax classification/rates; these must be decided under the applicable law and checked by a tax professional.
- No calculation of total tax, surcharge, cess, advance tax, interest, treaty relief or Foreign Tax Credit / Form 67.
- The workbook separates CY2025 asset working from FY2025-26 income working but does not implement the full Schedule FA schema. Peak/closing values and ownership/account details need source documentation and professional validation.
- This is not an ITR filing or government portal integration.

For trustworthy results, the next phase should begin with agreed tax year and taxpayer residency facts, documented rules and test cases reviewed by a Chartered Accountant. Then implement tested import adapters for each statement format, store provenance for every imported/overridden value, and reconcile all transactions to broker totals. Do not treat a net gain as final taxable income until classification, applicable law and return schedules are validated.

## Privacy / testing

Everything runs client-side. Do not deploy as-is on a shared device, because browser storage is local to that browser profile and has no login or encryption. The repository includes uploaded financial documents; do not publish or share the repository or preview without removing those files and obtaining the owner's permission. The app does not read those uploads.
