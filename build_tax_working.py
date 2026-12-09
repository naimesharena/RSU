#!/usr/bin/env python3
"""Build a review-oriented India tax working-paper XLSX from the supplied local files.

No network calls. Values are transcribed from source workbook cells and retain provenance.
This deliberately does not assert final tax classification or calculate tax due.
"""
from pathlib import Path
from datetime import date, datetime
import argparse
import calendar
import os
import posixpath
import re
import tempfile
import zipfile
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
import pdfplumber
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

parser=argparse.ArgumentParser(description='Build a local tax working paper from one client folder of supported E*TRADE Excel/PDF exports.')
parser.add_argument('--input-dir',default=str(Path(__file__).resolve().parent),help='Folder containing this one client’s source PDFs and workbooks')
parser.add_argument('--output',default=None,help='Output .xlsx path (default: income_tax_return_working.xlsx inside input folder)')
parser.add_argument('--client-label',default='Client',help='Optional neutral label for this workpaper; avoid PAN or other sensitive IDs')
parser.add_argument('--financial-year-start',type=int,default=2025,help='FY start year; e.g. 2025 means 1 Apr 2025 through 31 Mar 2026')
parser.add_argument('--fa-calendar-year',type=int,default=2025,help='Calendar year used for Schedule FA working, e.g. 2025')
args=parser.parse_args()
ROOT=Path(args.input_dir).expanduser().resolve()
OUT=Path(args.output).expanduser().resolve() if args.output else ROOT/'income_tax_return_working.xlsx'
CLIENT_LABEL=args.client_label.strip() or 'Client'
FY_START=args.financial_year_start; FY_BEGIN=date(FY_START,4,1); FY_END=date(FY_START+1,3,31)
FA_YEAR=args.fa_calendar_year; CY_BEGIN=date(FA_YEAR,1,1); CY_END=date(FA_YEAR,12,31)
FY_LABEL=f'FY{FY_START}-{str(FY_START+1)[-2:]}'; CY_LABEL=f'CY{FA_YEAR}'

def discover_sources(root):
    found={'Return calculation workbook':None,'Calculation workbook candidates':[],'G&L workbooks':[],'ByStatus workbooks':[]}
    for path in sorted(root.rglob('*.xlsx')):
        try:
            book=load_workbook(path,data_only=True,read_only=True)
            names=set(book.sheetnames)
            if {'FA VALUATION','G&L','dividend','exchangerate'}.issubset(names):
                rel=path.relative_to(root).as_posix()
                found['Calculation workbook candidates'].append(rel)
                found['Return calculation workbook']=rel
            elif 'G&L_Expanded' in names:
                found['G&L workbooks'].append(path.relative_to(root).as_posix())
            elif 'Sellable' in names:
                found['ByStatus workbooks'].append(path.relative_to(root).as_posix())
        except Exception:
            continue
    return found

def restore_formula_cached_values(source_path, output_path):
    """Restore source workbook cached formula results after openpyxl saves appended sheets."""
    main_ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel_ns='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    pkg_ns='http://schemas.openxmlformats.org/package/2006/relationships'
    ET.register_namespace('',main_ns); ET.register_namespace('r',rel_ns)
    def sheet_parts(archive):
        book=ET.fromstring(archive.read('xl/workbook.xml'))
        rels=ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
        targets={e.attrib['Id']:e.attrib['Target'] for e in rels.findall(f'{{{pkg_ns}}}Relationship')}
        result={}
        for sh in book.find(f'{{{main_ns}}}sheets'):
            rid=sh.attrib.get(f'{{{rel_ns}}}id')
            target=targets.get(rid)
            if target:
                part=posixpath.normpath(posixpath.join('xl',target.lstrip('/')))
                if target.startswith('/xl/'): part=target.lstrip('/')
                result[sh.attrib['name']]=part
        return result
    tmp_path=Path(output_path).with_suffix('.cached.tmp.xlsx')
    with zipfile.ZipFile(source_path,'r') as src, zipfile.ZipFile(output_path,'r') as generated:
        src_parts=sheet_parts(src); out_parts=sheet_parts(generated)
        cached={}
        for name,src_part in src_parts.items():
            out_part=out_parts.get(name)
            if not out_part: continue
            sr=ET.fromstring(src.read(src_part)); out_root=ET.fromstring(generated.read(out_part))
            source_cells={c.attrib.get('r'):c for c in sr.iter(f'{{{main_ns}}}c')}
            restored=0
            for out_cell in out_root.iter(f'{{{main_ns}}}c'):
                if out_cell.find(f'{{{main_ns}}}f') is None: continue
                src_cell=source_cells.get(out_cell.attrib.get('r'))
                if src_cell is None or src_cell.find(f'{{{main_ns}}}f') is None: continue
                src_v=src_cell.find(f'{{{main_ns}}}v')
                if src_v is None or src_v.text is None: continue
                out_v=out_cell.find(f'{{{main_ns}}}v')
                if out_v is None:
                    out_v=ET.Element(f'{{{main_ns}}}v')
                    formula=out_cell.find(f'{{{main_ns}}}f')
                    out_cell.insert(list(out_cell).index(formula)+1,out_v)
                out_v.text=src_v.text
                if 't' in src_cell.attrib: out_cell.set('t',src_cell.attrib['t'])
                else: out_cell.attrib.pop('t',None)
                restored+=1
            if restored:
                cached[out_part]=ET.tostring(out_root,encoding='utf-8',xml_declaration=True)
    with zipfile.ZipFile(output_path,'r') as generated, zipfile.ZipFile(tmp_path,'w',zipfile.ZIP_DEFLATED) as patched:
        for info in generated.infolist():
            patched.writestr(info,cached.get(info.filename,generated.read(info.filename)))
    os.replace(tmp_path,output_path)

SOURCES=discover_sources(ROOT)
if len(SOURCES['Calculation workbook candidates'])>1:
    raise SystemExit('More than one calculation workbook was detected. Use a folder containing one client and one calculation workbook only.')
SOURCES.pop('Calculation workbook candidates')
if not SOURCES['Return calculation workbook']:
    raise SystemExit('Could not find the calculation workbook. It must contain sheets FA VALUATION, G&L, dividend, and exchangerate.')
if not SOURCES['G&L workbooks']:
    raise SystemExit('No selected G&L Expanded workbook was recognized (expected a G&L_Expanded sheet).')
if not SOURCES['ByStatus workbooks']:
    raise SystemExit('No selected ByStatus workbook was recognized (expected a Sellable sheet).')
if not list(ROOT.rglob('*.pdf')):
    raise SystemExit('No selected PDF statements were found.')

calc_source_path=ROOT/SOURCES['Return calculation workbook']
if OUT.resolve()==calc_source_path.resolve():
    raise SystemExit('Choose a new output filename; do not overwrite the selected calculation workbook.')
# Start from the user's calculation workbook so its first three sheets, stock-price tabs,
# embedded exchangerate tab, formulas, and supporting data remain part of the deliverable.
wb=load_workbook(calc_source_path,data_only=False)
source_sheet_names=set(wb.sheetnames)
generated_sheet_names=set()
intro=wb.create_sheet('Start here',min(3,len(wb.worksheets)))
generated_sheet_names.add('Start here')
intro.append([f'Income-tax return working papers — {CLIENT_LABEL} — review copy'])
intro.append(['Generated locally from one client folder. This is not an ITR, tax opinion, or filing-ready computation.'])
intro.append([f'Period separation: capital gains / other income use {FY_LABEL} ({FY_BEGIN:%d %b %Y}–{FY_END:%d %b %Y}); Schedule FA assets use {CY_LABEL} ({CY_BEGIN:%d %b %Y}–{CY_END:%d %b %Y}).'])
intro.append(['Source currency remains USD unless INR is explicitly copied from source. Any FX outputs require validation against the applicable statutory rate source/date.'])
intro.append(['This tool extracts PDF activity lines and workbook records, retains provenance, and flags unmatched items; PDF extraction must be checked against page images.'])
intro.append(['Formula/rate treatment is not certified as legally compliant. Review residency, tax year, asset classification, source rates and reporting schedules with a CA.'])
intro.append([])
intro.append(['Source file', 'Included data'])
for name, files in SOURCES.items():
    intro.append([', '.join(files) if isinstance(files,list) else files, name])
intro.append(['PDF statements', f'Activity lines are extracted into PDF activity raw and {FY_LABEL} PDF activity; verify each parsed line against its cited PDF page.'])
intro.append(['Privacy', 'Output is saved locally; source files are not uploaded or transmitted.'])


def sheet(name, headers):
    if name in wb.sheetnames:
        raise SystemExit(f'Output sheet name already exists in selected calculation workbook: {name}')
    s=wb.create_sheet(name)
    generated_sheet_names.add(name)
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

def read_pdf_activities():
    """Extract transaction lines from E*TRADE cash-activity pages; retain raw lines for audit."""
    parsed=[]
    for path in sorted(ROOT.rglob('*.pdf')):
        source_label=path.relative_to(ROOT).as_posix()
        try:
            with pdfplumber.open(path) as pdf:
                first=' '.join((pdf.pages[0].extract_text() or '').split()) if pdf.pages else ''
                year_match=re.search(r'For the Period .*?(20\d{2})', first, re.I)
                if not year_match:
                    parsed.append([None,'UNPARSED',None,None,None,None,source_label,None,'Statement period/year not detected; manual review required.'])
                    continue
                statement_year=int(year_match.group(1))
                for page_no,page in enumerate(pdf.pages,1):
                    lines=(page.extract_text() or '').splitlines()
                    inside=False
                    for line in lines:
                        if 'CASH FLOW ACTIVITY BY DATE' in line.upper():
                            inside=True; continue
                        if inside and ('NET CREDITS' in line.upper() or 'MONEY MARKET FUND' in line.upper() or 'TRANSFERS, CORPORATE ACTIONS' in line.upper()):
                            inside=False
                        if not inside: continue
                        m=re.match(r'^\s*(\d{1,2}/\d{1,2})(?:/((?:19|20)\d{2}))?\s+(.*)$',line)
                        if not m: continue
                        mm,dd=map(int,m.group(1).split('/'))
                        yr=int(m.group(2)) if m.group(2) else statement_year
                        try: activity_date=date(yr,mm,dd)
                        except ValueError: continue
                        detail=m.group(3).strip()
                        # Statement tables sometimes repeat settlement date immediately after activity date.
                        detail=re.sub(r'^\d{1,2}/\d{1,2}\s+', '', detail)
                        # Preserve original line and capture a numeric amount only where a currency amount is printed.
                        money=re.findall(r'\(?\s*\$?\s*([0-9,]+\.\d{2,4})\s*\)?',detail)
                        amount=float(money[-1].replace(',','')) if money else None
                        if amount is not None and re.search(r'\(\s*\$?\s*[0-9,]+\.\d{2,4}\s*\)',detail):
                            amount=-amount
                        q=re.search(r'\b([0-9]+\.\d{3})\s+\$([0-9,]+\.\d{2,4})\s+\$?[0-9,]+\.\d{2}',detail)
                        qty=float(q.group(1)) if q else None
                        unit=float(q.group(2).replace(',','')) if q else None
                        parsed.append([activity_date,detail.split()[0] if detail else '',detail,amount,qty,unit,source_label,page_no,'USD amount parsed from PDF line; verify against statement.'])
        except Exception as exc:
            parsed.append([None,'UNPARSED',None,None,None,None,source_label,None,f'PDF read failed: {exc}'])
    return parsed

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
        if isinstance(sold,date) and not (FY_BEGIN <= sold <= FY_END):
            issues.append([file, f'{rec.get("Symbol")} sale date {sold}: outside selected {FY_LABEL}.'])
        if rec.get('Adjusted Cost Basis') is None:
            issues.append([file, f"{rec.get('Symbol')} row {row}: adjusted basis missing; reconcile lot to vest/purchase records."])
        records.append(rec)
    return records, issues

cg = sheet('Capital gains source', ['Ticker','Plan type','Qty','Acquired','Sold','Acquisition cost USD','Ordinary income USD','Adjusted basis USD','Proceeds USD','Broker gain USD','Adjusted gain USD','Broker classification','Source workbook','Source sheet'])
issues=[]
all_gains=[]
for gl_file in SOURCES['G&L workbooks']:
    records, errs=load_g_l(gl_file); issues += errs
    for r in records:
        vals=[r.get('Symbol'),r.get('Plan Type'),r.get('Quantity'),r['_acquired'],r['_sold'],r.get('Acquisition Cost'),r.get('Ordinary Income Recognized'),r.get('Adjusted Cost Basis'),r.get('Total Proceeds'),r.get('Gain/Loss'),r.get('Adjusted Gain/Loss'),r.get('Capital Gains Status'),gl_file,'G&L_Expanded']
        cg.append(vals); all_gains.append(vals)
        if isinstance(r['_sold'],date) and isinstance(r['_gain'],(int,float)):
            # USD figures only: the result sheet must not imply INR tax treatment.
            pass
if not all_gains: issues.append(['G&L sources','No sale rows found. Confirm the source workbook formats.'])
fy_cg=sheet(f'{FY_LABEL} capital gains',['Ticker','Plan type','Qty','Acquired','Sold','Adjusted basis USD','Proceeds USD','Adjusted gain USD','Source workbook','Review status'])
for r in all_gains:
    if isinstance(r[4],date) and FY_BEGIN<=r[4]<=FY_END:
        fy_cg.append([r[0],r[1],r[2],r[3],r[4],r[7],r[8],r[10],r[12],'Review INR conversion method and tax classification; match PDF sale evidence.'])

# PDF activity is an independent evidence layer; raw descriptions remain alongside parsed values.
pdf_rows=read_pdf_activities()
pdf_sheet=sheet('PDF activity raw',['Activity date','Activity type','Raw description','Parsed amount USD','Quantity','Unit price USD','Source PDF','PDF page','Parser note'])
for r in pdf_rows: pdf_sheet.append(r)
fy_pdf=sheet(f'{FY_LABEL} PDF activity',['Activity date','Activity type','Raw description','Parsed amount USD','Quantity','Unit price USD','Source PDF','PDF page','Review note'])
for r in pdf_rows:
    if isinstance(r[0],date) and FY_BEGIN<=r[0]<=FY_END:
        fy_pdf.append(r[:8]+['Income/cash activity only; classify tax treatment and convert using verified applicable FX method.'])

recon=sheet('Sale reconciliation',['Ticker','G&L sale date','G&L quantity','G&L proceeds USD','PDF evidence match','PDF source / page','PDF raw description','Variance USD','Status'])
for r in all_gains:
    ticker, qty, sold, proceeds = r[0], r[2], r[4], r[8]
    candidates=[p for p in pdf_rows if p[0]==sold and p[1].lower()=='sold' and p[4]==qty]
    hit=next((p for p in candidates if p[3] is not None and abs(abs(p[3])-float(proceeds or 0))<0.02),None)
    status='MATCHED' if hit else ('PDF has sale but amount/lot differs' if candidates else 'NO MATCH IN UPLOADED PDFS — obtain statement covering sale date')
    recon.append([ticker,sold,qty,proceeds,'Yes' if hit else 'No',f'{hit[6]} p.{hit[7]}' if hit else '',hit[2] if hit else '',round(abs(hit[3])-float(proceeds or 0),4) if hit else None,status])
    if not hit: issues.append([r[12],f'{ticker} sale dated {sold}: no exact PDF sale line match by date, quantity and proceeds; confirm source statement coverage.'])
for r in pdf_rows:
    if r[1]=='UNPARSED': issues.append([r[6],r[8]])

# Calendar-year foreign-asset extract: do not use FY dates to filter this Schedule FA working layer.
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
    if 'FA VALUATION' in x.sheetnames:
        srcfa=x['FA VALUATION']
        formula_book=load_workbook(source,data_only=False,read_only=True)
        al_formula=formula_book['FA VALUATION']['U3'].value
        if hasattr(al_formula,'text'): al_formula=al_formula.text
        cutoff_match=re.search(r'DATE\((\d{4}),(\d{1,2}),(\d{1,2})\)',str(al_formula))
        al_cutoff=date(*map(int,cutoff_match.groups())) if cutoff_match else None
        al=sheet('AL source values',['Ticker','Acquisition date','Original shares','Shares at source formula cut-off (col U)','Cost at source formula cut-off INR (col V)','Source formula cut-off date','Source workbook/sheet','Review note'])
        for row in srcfa.iter_rows(min_row=3,values_only=True):
            if row and isinstance(row[0],str) and isinstance(row[1],(date,datetime)):
                al.append([row[0],dt(row[1]),row[2],row[20],row[21],al_cutoff,f'{SOURCES["Return calculation workbook"]} / FA VALUATION',f'Source columns are headed “For AL declaration”; separate from {CY_LABEL} Schedule FA. Confirm the embedded cutoff matches the required year-end before use.'])
        if al_cutoff and al_cutoff!=FY_END:
            issues.append([SOURCES['Return calculation workbook'],f'AL source formula uses {al_cutoff}; selected FY end is {FY_END}. Do not use these AL values as selected-year values without updating source formulas.'])
    if 'G&L' in x.sheetnames:
        ws=x['G&L']
        # This tab contains INR figures but formulas/data in original file may be inconsistent.
        s=sheet('INR G&L source',['Ticker','Acquired','Qty','Adjusted basis USD','Acquisition FX source','Basis INR source','Sold','Proceeds USD','Sale FX source','Proceeds INR source','Gain INR source','Source row','Review note'])
        for rownum,row in enumerate(ws.iter_rows(min_row=3,values_only=True),3):
            if not row or not row[0] or not isinstance(row[0],str): continue
            errs=[str(v) for v in row if isinstance(v,str) and v.startswith('#')]
            s.append([row[0],dt(row[1]),row[2],row[3],row[4],row[5],dt(row[7]),row[8],row[9],row[10],row[12],rownum,'Transcribed from source; check FX methodology and formulas independently.'+((' Source errors: '+', '.join(errs)) if errs else '')])
            if errs: issues.append([SOURCES['Return calculation workbook'],f'G&L row {rownum}: source contains Excel errors {", ".join(errs)}.'])

fa_cy=sheet(f'{CY_LABEL} FA working',['Asset','Acquisition date','Quantity in source','Sale date if any','Source closing value','Source workbook/sheet','Period inclusion','Review note'])
for r in fa.iter_rows(min_row=2,values_only=True):
    acquired=dt(r[1]); sold=dt(r[6])
    if isinstance(acquired,date) and acquired<=CY_END and (not isinstance(sold,date) or sold>=CY_BEGIN):
        fa_cy.append([r[0],acquired,r[2],sold,r[10],f'{r[11]} / {r[12]}',f'Potential {CY_LABEL} holding; validate holding dates and peak/closing share counts.','This is a raw lot-level input, not a completed Schedule FA amount.'])

# Import Sellable lots from both ByStatus workbooks as an independent holdings/lot cross-check.
bystatus=sheet('ByStatus holdings source',['Ticker','Record type','Plan type','Acquisition date','Sellable quantity','Expected gain/loss USD','Broker tax status','Estimated market value USD','Grant number','Grant date','Net shares','Est cost basis/share USD','Source workbook','Source sheet','As-of caveat'])
bystatus_records=[]
for fname in SOURCES['ByStatus workbooks']:
    path=ROOT/fname
    if not path.exists(): continue
    book=load_workbook(path,data_only=True,read_only=True)
    if 'Sellable' not in book.sheetnames: continue
    ws=book['Sellable']; header=[str(c or '').strip() for c in next(ws.iter_rows(values_only=True))]
    for row in ws.iter_rows(min_row=2,values_only=True):
        symbol=value(row,header,'Symbol'); qty=value(row,header,'Sellable Qty.')
        if not symbol or not isinstance(qty,(int,float)): continue
        rec=[symbol,value(row,header,'Record Type'),value(row,header,'Plan Type'),dt(value(row,header,'Date Acquired')),qty,value(row,header,'Expected Gain/Loss'),value(row,header,'Tax Status'),value(row,header,'Est. Market Value'),value(row,header,'Grant Number'),dt(value(row,header,'Grant Date')),value(row,header,'Net Shares'),value(row,header,'Est. Cost Basis (per share):'),fname,'Sellable','Statement/export as-of date is not present; use only for lot-level cross-check, not calendar-year valuation.']
        bystatus.append(rec); bystatus_records.append(rec)

holdrec=sheet('Holdings reconciliation',['Ticker','Acquisition date','Qty in ByStatus','Qty in FA source row','Match status','ByStatus source','Review note'])
used_fa=set()
fa_records=list(fa.iter_rows(min_row=2,values_only=True))
for rec in bystatus_records:
    ticker,acq,qty=rec[0],rec[3],rec[4]
    hit=None
    for idx,frow in enumerate(fa_records):
        if idx in used_fa: continue
        if frow[0]==ticker and dt(frow[1])==acq and isinstance(frow[2],(int,float)) and abs(frow[2]-qty)<0.0001:
            hit=idx;used_fa.add(idx);break
    status='MATCHED LOT' if hit is not None else 'NO EXACT FA LOT MATCH — review dates/lot mapping'
    holdrec.append([ticker,acq,qty,fa_records[hit][2] if hit is not None else None,status,rec[12],'Quantity/date comparison only. ByStatus as-of date is unknown, so it does not prove holdings for the selected calendar year.'])

periods=sheet('Period basis',['Workstream','Tax/reporting period in this workbook','Cut-off','Treatment'])
periods.append(['Capital gains and other income',FY_LABEL,f'{FY_BEGIN:%d-%b-%Y} to {FY_END:%d-%b-%Y}','Filtered by selected financial year; retain source evidence.'])
periods.append(['Foreign assets — Schedule FA working',CY_LABEL,f'{CY_BEGIN:%d-%b-%Y} to {CY_END:%d-%b-%Y}','Track assets held at any time during selected calendar year and obtain initial/peak/closing data and ownership fields; this tab is not the filing schedule.'])
periods.append(['Other source periods','Any','All dates','Rows outside selected FY/CY windows remain visible in source tabs and are excluded from period-filtered tabs.'])
periods.append(['INR translation','Rule-specific, income-category dependent','See current applicable Act/Rules and ITR instructions','Do not apply one generic exchange-rate date to capital gains, salary/perquisite, dividends, and bank interest. Have source/rate dates validated.'])

income_records=[]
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
                entry=[dt(row[0]),section,row[1],row[2],row[3],row[4],row[5],SOURCES['Return calculation workbook'],'dividend','Reconcile gross payment and tax withheld to broker/tax voucher; confirm correct tax year and FX rule.']
                income.append(entry); income_records.append(entry)

# Build FY income evidence from PDF lines; only dividend INR uses the source workbook's prior-month TT BUY lookup as a provisional Rule 115 mapping.
pdf_income=sheet(f'{FY_LABEL} PDF income',['Date','PDF activity','Gross / withholding USD','FX date from source','Source TT BUY INR/USD','Provisional gross INR (dividend only)','Excel source match','PDF file/page','Rule / review note'])
fx_points=[]
if source.exists():
    rates_wb=load_workbook(source,data_only=True,read_only=True)
    if 'exchangerate' in rates_wb.sheetnames:
        for rr in rates_wb['exchangerate'].iter_rows(min_row=2,values_only=True):
            if isinstance(rr[0],(date,datetime)) and rr[1] is not None:
                try:
                    rate=float(rr[1])
                    if rate!=0: fx_points.append((dt(rr[0]),rate))
                except (TypeError,ValueError): pass
def preceding_month_end(d):
    first=date(d.year,d.month,1)
    prev=date(first.year-1,12,1) if first.month==1 else date(first.year,first.month-1,1)
    return date(prev.year,prev.month,calendar.monthrange(prev.year,prev.month)[1])
def rate_on_or_before(cutoff):
    available=[(rd,rate) for rd,rate in fx_points if rd<=cutoff]
    return max(available,key=lambda x:x[0]) if available else (None,None)
for r in pdf_rows:
    d,kind,detail,amount=r[0],r[1],r[2],r[3]
    if not isinstance(d,date) or not (FY_BEGIN<=d<=FY_END): continue
    if kind not in ('Qualified','Interest','Tax'): continue
    fx_date=preceding_month_end(d)
    avail=[(rd,rate) for rd,rate in fx_points if rd<=fx_date]
    chosen=max(avail,key=lambda x:x[0]) if avail else (None,None)
    is_div=kind=='Qualified'
    matches=[x for x in income_records if x[0]==d and amount is not None and abs((x[5] if kind=='Tax' else x[2])-abs(amount))<0.02]
    pdf_income.append([d,detail,amount,chosen[0],chosen[1],round(amount*chosen[1],2) if is_div and chosen[1] is not None and amount is not None else None,'MATCH' if matches else 'No matching date/gross in Excel income tab',f'{r[6]} p.{r[7]}','Dividend INR uses prior-month FX lookup from the workbook; confirm the underlying rate source is the prescribed SBI TT buying rate. Bank-interest conversion and foreign-tax-credit FX require separate validation.'])

# Arithmetic checks are distinct from legal-rule validation: passing arithmetic is not proof the tax treatment/rate source is correct.
audit=sheet('Formula audit',['Area','Arithmetic / formula tested','Result','Potential tax-rule / source-data check'])
basis_checks=[]; gain_checks=[]
for r in all_gains:
    acq,ordinary,basis,proceeds,broker_gain,adj_gain=r[5],r[6],r[7],r[8],r[9],r[10]
    if all(isinstance(v,(int,float)) for v in (acq,ordinary,basis)):
        basis_checks.append(abs(basis-(acq+ordinary))<0.02)
    if all(isinstance(v,(int,float)) for v in (proceeds,acq,broker_gain)):
        gain_checks.append(abs(broker_gain-(proceeds-acq))<0.02)
    if all(isinstance(v,(int,float)) for v in (proceeds,basis,adj_gain)):
        gain_checks.append(abs(adj_gain-(proceeds-basis))<0.02)
audit.append(['Broker G&L','Adjusted basis = acquisition cost + ordinary income recognized',f'{sum(basis_checks)}/{len(basis_checks)} imported lots pass within $0.02','Reconcile RSU vest/perquisite amounts and ESPP adjustments to payroll and broker lot records.'])
audit.append(['Broker G&L','Gain = proceeds − original cost; adjusted gain = proceeds − adjusted basis',f'{sum(gain_checks)}/{len(gain_checks)} arithmetic checks pass within $0.02','This verifies source arithmetic only, not Indian classification, loss adjustments, costs, or the statutory INR computation.'])
source_path=ROOT/SOURCES['Return calculation workbook']
if source_path.exists():
    formula_wb=load_workbook(source_path,data_only=False,read_only=True)
    value_wb=load_workbook(source_path,data_only=True,read_only=True)
    fa_formula= formula_wb['FA VALUATION']; fa_values=value_wb['FA VALUATION']
    close_checks=[]; peak_checks=[]; cost_checks=[]
    for row in range(3,fa_values.max_row+1):
        vals=[fa_values.cell(row,col).value for col in range(1,23)]
        if not isinstance(vals[0],str) or not isinstance(vals[1],(date,datetime)): continue
        if all(isinstance(vals[j],(int,float)) for j in (2,3,4,5)):
            cost_checks.append(abs(vals[5]-vals[2]*vals[3]*vals[4])<0.02)
        if all(isinstance(vals[j],(int,float)) for j in (11,12,13,14)):
            close_checks.append(abs(vals[14]-vals[11]*vals[12]*vals[13])<0.02)
        if all(isinstance(vals[j],(int,float)) for j in (2,16,18,19)):
            peak_checks.append(abs(vals[19]-vals[2]*vals[16]*vals[18])<0.02)
    audit.append(['FA VALUATION','Initial value = shares × source share price × source FX',f'{sum(cost_checks)}/{len(cost_checks)} numeric rows pass','FX lookup is prior-month-end TT BUY; official Schedule FA guidance refers to conversion at relevant valuation/investment dates. Verify source rate/date and required rules.'])
    audit.append(['FA VALUATION',f'Closing value = remaining shares × 31-Dec-{FA_YEAR} price × 31-Dec FX',f'{sum(close_checks)}/{len(close_checks)} numeric rows pass',f'Confirm {CY_LABEL} closing position and rate; closing arithmetic does not validate the actual holdings/price source.'])
    audit.append(['FA VALUATION','Peak value = original shares × peak share price × FX at peak-price date',f'{sum(peak_checks)}/{len(peak_checks)} numeric rows pass','Peak lookup ends at end-of-month of sale/closing date; for a mid-month disposal it can include prices after disposal. Use shares held on each date and exact CY peak date.'])
    formula_error_count=sum(1 for row in fa_values.iter_rows() for c in row if c.data_type=='e')
    audit.append(['FA VALUATION','Unused-row formulas / lookup cache',f'{formula_error_count} cached error cells in source sheet','Many may be blank/filler rows; inspect populated #REF/#N/A cells and avoid using cached error values.'])
    # Compare all populated dividend arithmetic without adding overlapping purpose-specific sections.
    div_values=value_wb['dividend']; div_checks=[]
    for row in div_values.iter_rows(min_row=1,values_only=True):
        if len(row)>5 and isinstance(row[0],(date,datetime)) and all(isinstance(row[i],(int,float)) for i in (1,2,3)):
            div_checks.append(abs(row[3]-row[1]*row[2])<0.02)
    audit.append(['dividend','INR gross = gross USD × workbook FX',f'{sum(div_checks)}/{len(div_checks)} numeric rows pass','Do not add overlapping “FA Declaration” and “IOS” sections; source summary totals include overlapping transaction dates.'])
    div_fx_checks=[]
    for row in div_values.iter_rows(min_row=1,values_only=True):
        if len(row)>2 and isinstance(row[0],datetime) and isinstance(row[2],(int,float)):
            expected=rate_on_or_before(preceding_month_end(row[0].date()))[1]
            if expected is not None: div_fx_checks.append(abs(row[2]-expected)<0.00001)
    audit.append(['Dividend embedded FX','Dividend rate formula/cache vs exchangerate TT BUY values at prior-month end',f'{sum(div_fx_checks)}/{len(div_fx_checks)} populated dividend rates match the embedded table','This confirms lookup mechanics and the workbook’s own rate series. Under Rule 115 the specified date for dividend income is category-specific; independently confirm the source series is the right official rate series.'])
    if 'G&L' in value_wb.sheetnames:
        gl=value_wb['G&L']; inr_checks=[]
        for row in gl.iter_rows(min_row=3,values_only=True):
            if row[0] and isinstance(row[0],str) and all(isinstance(row[i],(int,float)) for i in (3,4,5,8,9,10,12)):
                inr_checks.extend([abs(row[5]-row[3]*row[4])<0.05,abs(row[10]-row[8]*row[9])<0.05,abs(row[12]-(row[10]-row[5]))<0.05])
        audit.append(['G&L INR','Basis INR = adjusted USD basis × acquisition FX; proceeds INR = proceeds USD × sale FX; gain = proceeds − basis',f'{sum(inr_checks)}/{len(inr_checks)} numeric arithmetic checks pass','Arithmetic matches the source sheet. Confirm whether the chosen acquisition/sale FX dates satisfy the applicable provisions.'])
        fx_checks=[]; fx_formula_refs=[]
        for row in gl.iter_rows(min_row=3,values_only=True):
            if not row or not isinstance(row[1],datetime): continue
            d_buy=row[1].date(); d_sell=row[7].date() if isinstance(row[7],datetime) else None
            expected_buy=rate_on_or_before(preceding_month_end(d_buy))[1]
            if isinstance(row[4],(int,float)) and expected_buy is not None: fx_checks.append(abs(row[4]-expected_buy)<0.00001)
            if d_sell and isinstance(row[9],(int,float)):
                expected_sell=rate_on_or_before(preceding_month_end(d_sell))[1]
                if expected_sell is not None: fx_checks.append(abs(row[9]-expected_sell)<0.00001)
        for addr in ('E3','J3'):
            form=formula_wb['G&L'][addr].value
            if hasattr(form,'text'): form=form.text
            fx_formula_refs.append('exchangerate!B:B' in str(form))
        audit.append(['Embedded FX source','G&L lookup reference and cached rates vs the workbook exchangerate tab (TT BUY column)',f'{sum(fx_checks)}/{len(fx_checks)} populated G&L rate values match; formulas reference exchangerate!B:B' if all(fx_formula_refs) else 'Formula reference check failed','Yes—the rates are read from this workbook’s exchangerate tab, not fetched externally. This verifies the workbook lookup, not the independent provenance/official authenticity of the rate history.'])
        fa_fx_checks=[]
        for row in fa_values.iter_rows(min_row=3,values_only=True):
            if not row or not isinstance(row[1],datetime): continue
            if isinstance(row[4],(int,float)):
                expected=rate_on_or_before(preceding_month_end(row[1].date()))[1]
                if expected is not None: fa_fx_checks.append(abs(row[4]-expected)<0.00001)
            if isinstance(row[13],(int,float)):
                expected=rate_on_or_before(CY_END)[1]
                if expected is not None: fa_fx_checks.append(abs(row[13]-expected)<0.00001)
            if isinstance(row[17],datetime) and isinstance(row[18],(int,float)):
                expected=rate_on_or_before(preceding_month_end(row[17].date()))[1]
                if expected is not None: fa_fx_checks.append(abs(row[18]-expected)<0.00001)
        audit.append(['FA embedded FX','Acquisition / peak-date / CY closing lookup values vs exchangerate tab',f'{sum(fa_fx_checks)}/{len(fa_fx_checks)} populated FX values match the embedded table','FA lookups also use the workbook rate table. The audit found a separate peak-date window problem; matching FX does not validate the share quantity/valuation dates.'])
    matched_lots=sum(1 for row in holdrec.iter_rows(min_row=2,values_only=True) if row[4]=='MATCHED LOT')
    total_lots=holdrec.max_row-1
    audit.append(['ByStatus lots','Ticker + acquisition date + share quantity compared to FA workbook lots',f'{matched_lots}/{total_lots} ByStatus lots match',f'The ByStatus export has no as-of date, so this validates lot identity only; it is not evidence of {CY_LABEL} holdings/value.'])
    audit.append(['Income-tax FX','Statutory conversion method','NOT CERTIFIED','Rule 115 specified dates vary by income type. The workbook uses prior-month FX broadly; review capital-gain, salary/perquisite, dividend and bank-interest conversions separately with a CA and authoritative SBI TT buying-rate evidence.'])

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
    [SOURCES['Return calculation workbook'],'Source workbook contains cached formula errors (#REF!, #N/A, #VALUE!) including filler rows; review populated error cells.'],
    ['PDF import','Parser supports the supplied Morgan Stanley/E*TRADE cash-activity layout only. Verify extracted lines against cited pages; other broker formats, image-only PDFs, and changed layouts may not parse.'],
    ['Period basis',f'{FY_LABEL} income/capital gains and {CY_LABEL} Schedule FA use distinct period filters; source tabs retain all dates.'],
    ['Formula review','See Formula audit: workbook arithmetic and embedded rate lookups are checked; tax-rule compliance is not certified.'],
    ['FX/source validation','The rates are looked up from the embedded exchangerate tab. Validate that tab’s provenance/rate series and category-specific specified dates; no external rate fetching occurs.'],
    ['Capital gains','Broker labels and foreign-tax reporting are not a determination of Indian capital-gains classification. Confirm asset rules, holding period, residency, applicable year and ITR schedule with a CA.'],
    ['Schedule FA','CY working tab is not the prescribed filing form. Confirm applicability, ownership details, reporting period and required fields against applicable ITR instructions.'],
])
# Identify any source peak-price dates that occur after a disposal within the selected CY.
if source.exists() and 'FA VALUATION' in value_wb.sheetnames:
    for rownum,row in enumerate(value_wb['FA VALUATION'].iter_rows(min_row=3,values_only=True),3):
        sold=dt(row[6]) if len(row)>6 else None
        peak=dt(row[17]) if len(row)>17 else None
        if isinstance(sold,date) and CY_BEGIN<=sold<=CY_END and isinstance(peak,date) and peak>sold:
            issues.append([SOURCES['Return calculation workbook'],f'FA row {rownum} {row[0]}: source peak-price date {peak} is after disposal on {sold}; recalculate peak using shares held on each date.'])

for i in issues: ex.append(i)

# readable styling, filters, panes and column sizing
for ws in wb.worksheets:
    if ws.title not in generated_sheet_names: continue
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
OUT.parent.mkdir(parents=True,exist_ok=True)
# openpyxl preserves the formulas but cannot write their cached displayed results; request recalc in Excel/LibreOffice.
wb.calculation.fullCalcOnLoad=True
wb.calculation.forceFullCalc=True
wb.calculation.calcMode='auto'
wb.save(OUT)
restore_formula_cached_values(calc_source_path,OUT)
print(f'Created {OUT.name}: {len(all_gains)} sale lots, {fa.max_row-1} FA rows, {income.max_row-1} income rows, {len(issues)} review flags')
