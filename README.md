# India Tax Workbench (prototype)

A browser-only organizer for Indian individual taxpayers tracking foreign share sales, foreign assets and other income. Open `index.html` directly, or run a local static server:

```sh
python3 -m http.server 8000 --bind 0.0.0.0
```

The interface does not upload records. Entries are persisted in the browser's `localStorage`; use **Download backup (JSON)** before clearing browser data or changing device. CSV export provides separate sections for capital gains, foreign asset records and other income.

## Generate the result workbook from the uploaded Excel files

Install the dependency and run from the repository folder:

```sh
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
python build_tax_working.py
```

This creates `income_tax_return_working.xlsx` with source-derived tabs and an `Exceptions` sheet. Current source scan found five sale lots in the two expanded G&L files, 21 FA rows and 18 dividend/interest rows. The files contain sales dated May 2026 (outside FY 2025–26), and the calculation workbook contains formula errors such as `#REF!` / `#N/A`; these are specifically surfaced for review. The result is **not a final taxable-income or tax-due computation** and intentionally does not aggregate unlike tax years into one filing figure.

## What the browser app currently does

- Calculates INR proceeds less INR adjusted cost basis and sale costs for manually entered foreign share lots.
- Keeps foreign asset peak/closing value and ownership/source notes for later Schedule FA review.
- Tracks gross other income and foreign tax withheld separately.
- Shows a transparent summary and export; users classify holding period manually/provisionally.

## Uploaded material reviewed

The repository includes broker statements, expanded G&L and holdings workbooks for AMD/QCOM, plus a 2025–26 calculation workbook. The separate `build_tax_working.py` script now reads the known Excel layouts locally and creates `income_tax_return_working.xlsx`. It imports AMD/QCOM sale lots, source INR G&L rows, foreign-asset valuation rows and dividend/interest entries, retaining source sheet references. It flags out-of-period sales and source formula errors. It does not automatically extract PDF transactions or match PDF statement rows to workbook rows; all imported values must be reconciled against original statements. The generated result intentionally contains no personal values copied into the application source code.

## Important gaps before production / filing use

- No automatic statement import, lot matching, stock split/merger handling or duplicate detection.
- No automatic RBI/Rule 115 or other prescribed exchange-rate sourcing, date-specific valuation, or rate audit trail. FX is explicitly entered by the user.
- No automatic residency, assessment-year, holding-period or capital-gains tax classification/rates; these must be decided under the applicable law and checked by a tax professional.
- No calculation of total tax, surcharge, cess, advance tax, interest, treaty relief or Foreign Tax Credit / Form 67.
- Schedule FA schema and reporting period are not encoded. “Peak” and “closing” amounts are user inputs and need source documentation and professional validation.
- This is not an ITR filing or government portal integration.

For trustworthy results, the next phase should begin with agreed tax year and taxpayer residency facts, documented rules and test cases reviewed by a Chartered Accountant. Then implement tested import adapters for each statement format, store provenance for every imported/overridden value, and reconcile all transactions to broker totals. Do not treat a net gain as final taxable income until classification, applicable law and return schedules are validated.

## Privacy / testing

Everything runs client-side. Do not deploy as-is on a shared device, because browser storage is local to that browser profile and has no login or encryption. The repository includes uploaded financial documents; do not publish or share the repository or preview without removing those files and obtaining the owner's permission. The app does not read those uploads.
