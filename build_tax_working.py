#!/usr/bin/env python3
"""Build a review-oriented India tax working-paper XLSX from the supplied local files.

No network calls. Values are transcribed from source workbook cells and retain provenance.
This deliberately does not assert final tax classification or calculate tax due.
"""
from pathlib import Path
from datetime import date, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
OUT = ROOT / 'income_tax_return_working.xlsx'
SOURCES = {
    'AMD G&L': 'Amd_G&L_Expanded.xlsx',
    'QCOM G&L': 'Qualcomm_G&L_Expanded.xlsx',
    'Return calculation workbook': 'final Calculation sheet-2025-26- DEEPAK.xlsx',
    'AMD holdings': 'ByStatus_expanded_amd_holding.xlsx',
    'QCOM holdings': 'ByStatus_expanded_qualcomm_holding.xlsx',
}

wb = Workbook()
intro = wb.active
intro.title = 'Start here'
intro.append(['Income-tax return working papers — review copy'])
intro.append(['Generated from files in this folder. This is not an ITR, tax opinion, or filing-ready computation.'])
intro.append(['Currency in source G&L: USD; INR conversion is not inferred unless explicitly shown in a source worksheet.'])
intro.append(['Review holding period, residency, law for applicable AY, prescribed FX methodology, RSU salary/basis, foreign tax credit and Schedule FA with a CA.'])
intro.append(['The input files contain inconsistent periods and spreadsheet errors; see Exceptions. Do not use unresolved rows as final figures.'])
intro.append([])
intro.append(['Source file', 'Included data'])
for name, file in SOURCES.items():
    intro.append([file, name])
intro.append(['PDF statements', 'Not auto-imported into numeric calculations. Verify every row against original broker PDF statements.'])
intro.append(['Privacy', 'Output is saved locally; source files are not uploaded or transmitted.'])


def sheet(name, headers):
    s = wb.create_sheet(name)
    s.append(headers)
    return s

def dt(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    if isinstance(v, str):
        for fmt in ('%m/%d/%Y', '%m/%d/%y', '%d-%b-%Y', '%d-%b-%y'):
            try: return datetime.strptime(v.strip(), fmt).date()
            except ValueError: pass
    return v

def value(row, headers, key):
    try: return row[headers.index(key)]
    except (ValueError, IndexError): return None

def load_g_l(file):
    if not (ROOT / file).exists(): return [], []
    ws = load_workbook(ROOT / file, data_only=True, read_only=True).active
    header = [str(c or '').strip() for c in next(ws.iter_rows(values_only=True))]
    records, issues = [], []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or str(value(row,header,'Record Type') or '').lower() != 'sell': continue
        rec = {k:value(row,header,k) for k in header}
        if not rec.get('Symbol'): continue
        acquired, sold = dt(rec.get('Date Acquired')), dt(rec.get('Date Sold'))
        adj = rec.get('Adjusted Gain/Loss')
        if not isinstance(adj,(int,float)): adj = rec.get('Gain/Loss')
        rec['_acquired'], rec['_sold'], rec['_gain'] = acquired, sold, adj
        if isinstance(sold,date) and not (date(2025,4,1) <= sold <= date(2026,3,31)):
            issues.append([file, f"{rec.get('Symbol')} sale date {sold}: outside FY 2025-26 (if that is the intended year); confirm year."])
        if rec.get('Adjusted Cost Basis') is None:
            issues.append([file, f"{rec.get('Symbol')} row {row}: adjusted basis missing; reconcile lot to vest/purchase records."])
        records.append(rec)
    return records, issues

cg = sheet('Capital gains source', ['Ticker','Plan type','Qty','Acquired','Sold','Acquisition cost USD','Ordinary income USD','Adjusted basis USD','Proceeds USD','Broker gain USD','Adjusted gain USD','Broker classification','Source workbook','Source sheet'])
issues=[]
all_gains=[]
for key in ('AMD G&L','QCOM G&L'):
    records, errs=load_g_l(SOURCES[key]); issues += errs
    for r in records:
        vals=[r.get('Symbol'),r.get('Plan Type'),r.get('Quantity'),r['_acquired'],r['_sold'],r.get('Acquisition Cost'),r.get('Ordinary Income Recognized'),r.get('Adjusted Cost Basis'),r.get('Total Proceeds'),r.get('Gain/Loss'),r.get('Adjusted Gain/Loss'),r.get('Capital Gains Status'),SOURCES[key],'G&L_Expanded']
        cg.append(vals); all_gains.append(vals)
        if isinstance(r['_sold'],date) and isinstance(r['_gain'],(int,float)):
            # USD figures only: the result sheet must not imply INR tax treatment.
            pass
if not all_gains: issues.append(['G&L sources','No sale rows found. Confirm the source workbook formats.'])

fa=sheet('FA source records',['Asset','Acquisition date','Quantity','Unit value USD','Acquisition FX INR/USD','Source INR total','Sale date','Sold qty','Sale proceeds USD','Sale FX INR/USD','Closing / peak value (source)','Source workbook','Source sheet','Review note'])
source=ROOT/SOURCES['Return calculation workbook']
if source.exists():
    x=load_workbook(source,data_only=True,read_only=True)
    if 'FA VALUATION' in x.sheetnames:
        ws=x['FA VALUATION']
        for row in ws.iter_rows(min_row=3,values_only=True):
            if not row or not row[0] or not isinstance(row[0],str): continue
            # Limit import to entries with an acquisition date and quantity; rows with errors are identified.
            if not isinstance(row[1],(date,datetime)) or not isinstance(row[2],(int,float)): continue
            errvals=[str(v) for v in row if isinstance(v,str) and v.startswith('#')]
            fa.append([row[0],dt(row[1]),row[2],row[3],row[4],row[5],dt(row[6]),row[7],row[8],row[9],row[14],SOURCES['Return calculation workbook'],'FA VALUATION','Check source formula/value errors: '+', '.join(sorted(set(errvals))) if errvals else 'Verify valuation date, reporting period, ownership and supporting statement.'])
            if errvals: issues.append([SOURCES['Return calculation workbook'], f"FA row {row[0]} {dt(row[1])}: contains Excel error value(s) {', '.join(sorted(set(errvals)))}; do not rely on calculated cells."])
    if 'G&L' in x.sheetnames:
        ws=x['G&L']
        # This tab contains INR figures but formulas/data in original file may be inconsistent.
        s=sheet('INR G&L source',['Ticker','Acquired','Qty','Adjusted basis USD','Acquisition FX source','Basis INR source','Sold','Proceeds USD','Sale FX source','Proceeds INR source','Gain INR source','Source row','Review note'])
        for rownum,row in enumerate(ws.iter_rows(min_row=3,values_only=True),3):
            if not row or not row[0] or not isinstance(row[0],str): continue
            errs=[str(v) for v in row if isinstance(v,str) and v.startswith('#')]
            s.append([row[0],dt(row[1]),row[2],row[3],row[4],row[5],dt(row[7]),row[8],row[9],row[10],row[12],rownum,'Transcribed from source; check FX methodology and formulas independently.'+((' Source errors: '+', '.join(errs)) if errs else '')])
            if errs: issues.append([SOURCES['Return calculation workbook'],f'G&L row {rownum}: source contains Excel errors {", ".join(errs)}.'])

income=sheet('Other income source',['Date','Category/source section','Gross USD / amount','FX INR per unit','Gross INR source','Foreign tax USD / amount','Tax credit INR source','Source workbook','Source sheet','Review note'])
if source.exists():
    x=load_workbook(source,data_only=True,read_only=True)
    if 'dividend' in x.sheetnames:
        ws=x['dividend']; section=''
        for row in ws.iter_rows(values_only=True):
            if not row: continue
            if isinstance(row[0],str):
                if row[0].strip().lower() in ('for fa declaration','for ios','interest'): section=row[0].strip()
                continue
            if isinstance(row[0],(date,datetime)) and isinstance(row[1],(int,float)):
                income.append([dt(row[0]),section,row[1],row[2],row[3],row[4],row[5],SOURCES['Return calculation workbook'],'dividend','Reconcile gross payment and tax withheld to broker/tax voucher; confirm correct tax year and FX rule.'])

# Summary is deliberately descriptive, without asserting final taxable amount or tax due.
summary=sheet('Review summary',['Measure','Source-derived value','Currency / status','Interpretation'])
summary.append(['Imported G&L sale lots',len(all_gains),'records','May span different tax years; filter after confirming intended FY/AY.'])
summary.append(['Adjusted gains total',sum((r[10] or 0) for r in all_gains if isinstance(r[10],(int,float))),'USD','Broker source basis; not INR taxable gains. Verify basis and local tax treatment.'])
summary.append(['FA source rows imported',fa.max_row-1,'records','Raw workbook rows; not a compliant Schedule FA output.'])
summary.append(['Dividend / interest rows imported',income.max_row-1,'records','Raw source rows; reconcile tax withholding.'])
summary.append(['Unresolved exceptions',len(issues),'items','Resolve on Exceptions sheet before use.'])
ex=sheet('Exceptions',['Source','Issue requiring review'])
# Date and formula checks are flagged; include known workbook-specific reconciliation risks.
issues.extend([
    ['Return calculation workbook','Workbook is named for 2025-26 but contains transactions dated May 2026 and other values after FY 2025-26. Confirm intended financial year and do not combine periods blindly.'],
    ['Return calculation workbook','FA VALUATION source includes formula errors (#REF!, #N/A, #VALUE!) in rows. Rebuild these values from reliable statement/market/FX evidence.'],
    ['All sources','No automatic PDF extraction or matching is performed in this first version. Reconcile imported rows to each original PDF and holdings statement.'],
    ['Capital gains','Broker labels and foreign tax accounting are not a determination of Indian capital-gains classification. Confirm applicable asset rules, holding period, residency and tax year with a CA.'],
    ['Schedule FA','Source values alone do not determine required Schedule FA fields or reporting period. Confirm applicable ITR instructions and account/asset disclosures.'],
])
for i in issues: ex.append(i)

# readable styling, filters, panes and column sizing
for ws in wb.worksheets:
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
    for c in ws[1]:
        c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='176B50'); c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[1].height=32
    for col in ws.columns:
        letter=get_column_letter(col[0].column)
        width=min(55,max(13,max((len(str(c.value)) for c in col if c.value is not None),default=10)+2))
        ws.column_dimensions[letter].width=width
        for cell in col[1:]:
            cell.alignment=Alignment(vertical='top',wrap_text=True)
            if isinstance(cell.value,(date,datetime)): cell.number_format='dd-mmm-yyyy'
intro.column_dimensions['A'].width=72; intro.column_dimensions['B'].width=90
wb.save(OUT)
print(f'Created {OUT.name}: {len(all_gains)} sale lots, {fa.max_row-1} FA rows, {income.max_row-1} income rows, {len(issues)} review flags')
