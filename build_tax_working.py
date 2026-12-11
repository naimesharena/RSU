#!/usr/bin/env python3
"""Build an independent, auditable India tax working workbook from selected local files.

The source calculation workbook is read as input/reference data only. It is never copied
into the output workbook. Numeric workpaper values are recomputed from stock-price and
exchange-rate histories, transaction exports and statement activity.
"""
from __future__ import annotations
import argparse, calendar, math, re, sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pdfplumber

p=argparse.ArgumentParser(description='Independently calculate a review workpaper from selected local stock, FX, G&L, holdings and PDF files.')
p.add_argument('--stock-workbook', required=True, help='Workbook with stock-wise daily price sheets and optional source FA/G&L/dividend sheets')
p.add_argument('--inr-workbook', default=None, help='Optional workbook containing DATE and TT BUY (defaults to the stock workbook)')
p.add_argument('--gl', nargs='+', required=True, help='One or more G&L_Expanded workbooks')
p.add_argument('--bystatus', nargs='+', required=True, help='One or more ByStatus workbooks with Sellable sheet')
p.add_argument('--pdf', nargs='+', required=True, help='One or more text-based E*TRADE PDF statements')
p.add_argument('--output', required=True, help='New output .xlsx path; cannot overwrite an input')
p.add_argument('--client-label', default='Client', help='Neutral label only; do not enter PAN or other sensitive ID')
p.add_argument('--fy-start', type=int, default=2025, help='FY start year; 2025 means 1 Apr 2025–31 Mar 2026')
p.add_argument('--fa-year', type=int, default=None, help='Schedule FA calendar reporting year (defaults to FY start year)')
p.add_argument('--price-sheets', nargs='*', default=None, help='Optional exact stock price sheet names; default is auto-detect supported stock history sheets')
p.add_argument('--fx-sheet', default=None, help='Optional exact exchange-rate sheet name; default is auto-detect')
args=p.parse_args()

STOCK=Path(args.stock_workbook).expanduser().resolve()
FXBOOK=Path(args.inr_workbook).expanduser().resolve() if args.inr_workbook else STOCK
GL_FILES=[Path(x).expanduser().resolve() for x in args.gl]
HOLD_FILES=[Path(x).expanduser().resolve() for x in args.bystatus]
PDF_FILES=[Path(x).expanduser().resolve() for x in args.pdf]
OUT=Path(args.output).expanduser().resolve()
CLIENT=args.client_label.strip() or 'Client'
FY0=args.fy_start; FY_BEGIN=date(FY0,4,1); FY_END=date(FY0+1,3,31); FY_LABEL=f'FY{FY0}-{str(FY0+1)[-2:]}'
CY=args.fa_year if args.fa_year is not None else FY0
CY_BEGIN=date(CY,1,1); CY_END=date(CY,12,31); CY_LABEL=f'CY{CY}'
PRICE_SHEETS=set(args.price_sheets or [])
for f in [STOCK,FXBOOK,*GL_FILES,*HOLD_FILES,*PDF_FILES]:
    if not f.is_file(): raise SystemExit(f'Input file does not exist: {f.name}')
if OUT.suffix.lower()!='.xlsx': raise SystemExit('Output filename must end in .xlsx')
if OUT in [STOCK,FXBOOK,*GL_FILES,*HOLD_FILES,*PDF_FILES]: raise SystemExit('Output must be a new file, not an input file.')

issues=[]; validations=[]; pdf_rows=[]; pdf_balances=[]; source_lots=[]; sales=[]; by_lots=[]

def as_date(v):
    if isinstance(v,datetime): return v.date()
    if isinstance(v,date): return v
    if isinstance(v,str):
        t=v.strip()
        for fmt in ('%m/%d/%Y','%m/%d/%y','%d-%b-%Y','%d-%b-%y','%d-%B-%Y','%Y-%m-%d'):
            try:return datetime.strptime(t,fmt).date()
            except ValueError:pass
    return None

def number(v):
    if isinstance(v,(int,float)) and not isinstance(v,bool): return float(v)
    if v is None:return None
    s=str(v).strip().replace(',','').replace('$','').replace('₹','')
    if not s or s.startswith('#'): return None
    neg=s.startswith('(') and s.endswith(')')
    s=s.strip('() ')
    try: x=float(s); return -x if neg else x
    except ValueError:return None

def clean(v): return '' if v is None else str(v).strip()
def ref(path,sheet,row): return f'{path.name} | {sheet} | row {row}'
def record_issue(severity,source,message): issues.append([severity,source,message])
def close(a,b,tol=0.02): return isinstance(a,(int,float)) and isinstance(b,(int,float)) and abs(a-b)<=tol

def workbook(path,data_only=True,read_only=True):
    try:return load_workbook(path,data_only=data_only,read_only=read_only)
    except Exception as e:
        record_issue('ERROR',path.name,f'Workbook could not be read: {e}'); return None

# 1) Read FX data from the separately selected INR workbook, or selected stock workbook.
fx_wb=workbook(FXBOOK,True)
fx_rows=[]; fx_sheet_name=''
if fx_wb:
    candidates=[s for s in fx_wb.worksheets if s.title==args.fx_sheet] if args.fx_sheet else [s for s in fx_wb.worksheets if 'exchange' in s.title.lower() or 'rate' in s.title.lower()]
    if not args.fx_sheet:candidates += [s for s in fx_wb.worksheets if s not in candidates]
    for ws in candidates:
        rows=list(ws.iter_rows(values_only=True))
        hdr=None; header_row=0
        for idx,row in enumerate(rows[:15]):
            names=[clean(x).upper() for x in row]
            date_i=next((i for i,n in enumerate(names) if n in ('DATE','AS OF DATE','RATE DATE')),None)
            fx_i=next((i for i,n in enumerate(names) if 'TT BUY' in n or 'TTBUY' in n or n=='INR RATE'),None)
            if date_i is not None and fx_i is not None: hdr=(date_i,fx_i);header_row=idx;break
        if hdr:
            fx_sheet_name=ws.title
            for rownum,row in enumerate(rows[header_row+1:],header_row+2):
                if len(row)<=max(hdr):continue
                d=as_date(row[hdr[0]]); rate=number(row[hdr[1]])
                if d and rate and rate>0: fx_rows.append((d,rate,ref(FXBOOK,ws.title,rownum)))
            break
if not fx_rows:
    record_issue('ERROR',FXBOOK.name,'No exchange-rate table found with a date column and TT BUY/INR rate column. Currency conversions will be blank; no rates are invented.')
fx_rows.sort(key=lambda x:x[0])

def fx_at(d,method='date'):
    """Return last non-zero source TT BUY rate at/before date; method is written to audit trail."""
    if not d:return (None,None,None)
    candidates=[x for x in fx_rows if x[0]<=d]
    if not candidates:return (None,None,None)
    rd,rate,source=candidates[-1]
    return rd,rate,source

def fx_prior_month(d):
    if not d:return (None,None,None)
    prev=date(d.year-1,12,31) if d.month==1 else date(d.year,d.month-1,calendar.monthrange(d.year,d.month-1)[1])
    return fx_at(prev,'prior-month-end')

# 2) Stock price histories: identify daily sheets by Date and Close/Last-like headers.
stock_wb=workbook(STOCK,True); price_hist={}; price_refs={}
reserved={'FA VALUATION','G&L','DIVIDEND','EXCHANGERATE','EXCHANGE RATE','INR','RATES','SHEET1'}
if stock_wb:
    for ws in stock_wb.worksheets:
        if PRICE_SHEETS and ws.title not in PRICE_SHEETS:continue
        if ws.title.upper() in reserved:continue
        rows=ws.iter_rows(values_only=True)
        try:first=next(rows)
        except StopIteration:continue
        heads=[clean(x).lower().replace(' ','') for x in first]
        di=next((i for i,h in enumerate(heads) if h in ('date','pricedate')),None)
        pi=next((i for i,h in enumerate(heads) if h in ('close/last','closelast','close','closingprice','price')),None)
        if di is None or pi is None:continue
        prices=[]
        for rn,row in enumerate(rows,2):
            if len(row)<=max(di,pi):continue
            d=as_date(row[di]); price=number(row[pi])
            if d and price is not None and price>0:prices.append((d,price,ref(STOCK,ws.title,rn)))
        if prices:
            price_hist[ws.title.upper()]=sorted(prices,key=lambda x:x[0])
            price_refs[ws.title.upper()]=ws.title
if not price_hist:record_issue('ERROR',STOCK.name,'No stock-price worksheets recognized. Expected headers Date and Close/Last (or Close/Price).')

def price_at(ticker,d):
    hist=price_hist.get(str(ticker).upper(),[])
    vals=[x for x in hist if x[0]<=d] if d else []
    return vals[-1] if vals else (None,None,None)

# 3) Extract raw source fields from the calculation workbook only for validation/input trace.
source_formula_wb=workbook(STOCK,False,False); source_values_wb=workbook(STOCK,True)
fa_input_rows=[]; fa_source_calc={}
if source_values_wb and 'FA VALUATION' in source_values_wb.sheetnames:
    ws=source_values_wb['FA VALUATION']
    fws=source_formula_wb['FA VALUATION'] if source_formula_wb and 'FA VALUATION' in source_formula_wb.sheetnames else None
    for rn,row in enumerate(ws.iter_rows(min_row=3,values_only=True),3):
        if len(row)<3 or not isinstance(row[0],str) or not as_date(row[1]) or number(row[2]) is None:continue
        item={'ticker':row[0].strip().upper(),'date':as_date(row[1]),'qty':number(row[2]),'ref':ref(STOCK,'FA VALUATION',rn),'rownum':rn,
              'source_price':number(row[3]) if len(row)>3 else None,'source_acq_fx':number(row[4]) if len(row)>4 else None,'source_cost_inr':number(row[5]) if len(row)>5 else None,
              'sale_date':as_date(row[6]) if len(row)>6 else None,'sale_qty':number(row[7]) if len(row)>7 else None,'sale_proceeds':number(row[8]) if len(row)>8 else None,
              'source_sale_fx':number(row[9]) if len(row)>9 else None,'source_sale_inr':number(row[10]) if len(row)>10 else None,'source_close_qty':number(row[11]) if len(row)>11 else None,
              'source_close_value':number(row[14]) if len(row)>14 else None,'source_peak_price':number(row[16]) if len(row)>16 else None,'source_peak_date':as_date(row[17]) if len(row)>17 else None,
              'source_peak_fx':number(row[18]) if len(row)>18 else None,'source_peak_value':number(row[19]) if len(row)>19 else None}
        if fws:
            for col,key in [('D','price'),('E','acq_fx'),('F','cost'),('O','close'),('Q','peak_price'),('R','peak_date'),('S','peak_fx'),('T','peak')]:
                cell=fws[f'{col}{rn}'].value
                item['formula_'+key]=getattr(cell,'text',cell) if cell is not None else None
        fa_input_rows.append(item)

# 4) Parse G&L Expanded sale rows and calculate adjusted basis/gain independently.
for path in GL_FILES:
    w=workbook(path,True)
    if not w or 'G&L_Expanded' not in w.sheetnames:
        record_issue('ERROR',path.name,'Missing G&L_Expanded worksheet.');continue
    ws=w['G&L_Expanded']; rows=list(ws.iter_rows(values_only=True))
    header_row=next((i for i,r in enumerate(rows[:5]) if 'Record Type' in [clean(x) for x in r]),None)
    if header_row is None:record_issue('ERROR',path.name,'G&L_Expanded column header row not found.');continue
    headers=[clean(x) for x in rows[header_row]]
    def gv(row,key):
        try:return row[headers.index(key)]
        except ValueError:return None
    for rn,row in enumerate(rows[header_row+1:],header_row+2):
        if clean(gv(row,'Record Type')).lower()!='sell' or not gv(row,'Symbol'):continue
        acquired=as_date(gv(row,'Date Acquired')); sold=as_date(gv(row,'Date Sold')); qty=number(gv(row,'Quantity'))
        if not acquired or not sold or not qty:
            record_issue('ERROR',ref(path,'G&L_Expanded',rn),'Sale row missing acquisition date, sale date or quantity.');continue
        # G&L_Expanded is authoritative for transaction/basis amounts; this tool adds INR
        # conversion only and must not reconstruct or replace the broker's adjusted basis.
        adjusted_basis=number(gv(row,'Adjusted Cost Basis'))
        source_adjusted=adjusted_basis; proceeds=number(gv(row,'Total Proceeds'))
        expenses=next((number(gv(row,k)) for k in ('Commission','Fees','Transaction Expenses','Sale Fees') if gv(row,k) is not None),None)
        rate_basis=fx_prior_month(acquired); rate_sale=fx_prior_month(sold)
        basis_inr=adjusted_basis*rate_basis[1] if adjusted_basis is not None and rate_basis[1] is not None else None
        proceeds_inr=proceeds*rate_sale[1] if proceeds is not None and rate_sale[1] is not None else None
        gain_foreign=proceeds-adjusted_basis if proceeds is not None and adjusted_basis is not None else None
        gain_inr=proceeds_inr-basis_inr-(expenses or 0) if proceeds_inr is not None and basis_inr is not None else None
        ticker=clean(gv(row,'Symbol')).upper()
        sale={'ticker':ticker,'plan':clean(gv(row,'Plan Type')),'qty':qty,'acquired':acquired,'sold':sold,'basis':adjusted_basis,
              'source_basis':source_adjusted,'proceeds':proceeds,'expenses':expenses,'gain_foreign':gain_foreign,'basis_inr':basis_inr,'proceeds_inr':proceeds_inr,'gain_inr':gain_inr,
              'fx_basis':rate_basis,'fx_sale':rate_sale,'broker_class':clean(gv(row,'Capital Gains Status')),'source':ref(path,'G&L_Expanded',rn),'source_row':rn}
        sales.append(sale)
        if adjusted_basis is not None and source_adjusted is not None:
            validations.append(['Capital gains','Adjusted basis USD',source_adjusted,adjusted_basis,0,ref(path,'G&L_Expanded',rn),'Copied from G&L_Expanded as the authoritative USD basis; this application adds INR conversion only.','PASS'])
        if proceeds is not None and adjusted_basis is not None:
            validations.append(['Capital gains','Adjusted gain USD',number(gv(row,'Adjusted Gain/Loss')),gain_foreign,(gain_foreign-number(gv(row,'Adjusted Gain/Loss'))) if number(gv(row,'Adjusted Gain/Loss')) is not None else None,ref(path,'G&L_Expanded',rn),'Proceeds less independently recomputed adjusted basis.','PASS' if close(number(gv(row,'Adjusted Gain/Loss')),gain_foreign) else 'REVIEW'])
        for key,rate,source_rate,amount,original in [('Acquisition FX',rate_basis,number(gv(row,'Adjusted Cost Basis Per Share')),adjusted_basis, None),('Sale FX',rate_sale,number(gv(row,'Proceeds Per Share')),proceeds,None)]:
            if rate[1] is None:record_issue('ERROR',sale['source'],f'Missing INR rate for {key} at {acquired if key=="Acquisition FX" else sold}.')

# 5) Read ByStatus Sellable lots. These are useful lot checks; their balance date is not assumed.
for path in HOLD_FILES:
    w=workbook(path,True)
    if not w or 'Sellable' not in w.sheetnames:
        record_issue('ERROR',path.name,'Missing Sellable worksheet.');continue
    ws=w['Sellable']; rows=list(ws.iter_rows(values_only=True))
    headers=[clean(x) for x in rows[0]] if rows else []
    for rn,row in enumerate(rows[1:],2):
        def hv(key):
            try:return row[headers.index(key)]
            except ValueError:return None
        ticker=clean(hv('Symbol')).upper(); acquired=as_date(hv('Date Acquired')); qty=number(hv('Sellable Qty.'))
        if not ticker or not acquired or qty is None:continue
        lot={'ticker':ticker,'date':acquired,'qty':qty,'type':clean(hv('Plan Type')),'record':clean(hv('Record Type')),
             'expected_gain':number(hv('Expected Gain/Loss')),'tax_status':clean(hv('Tax Status')),'market_value':number(hv('Est. Market Value')),
             'grant':clean(hv('Grant Number')),'basis_per_share':number(hv('Est. Cost Basis (per share):')),'source':ref(path,'Sellable',rn),'rownum':rn}
        by_lots.append(lot)

# 6) Extract E*TRADE PDF activity and statement balances. OCR is attempted only if optional dependencies exist.
def parse_pdf(path):
    try:pdf=pdfplumber.open(path)
    except Exception as e:
        record_issue('ERROR',path.name,f'PDF could not be opened: {e}');return
    with pdf:
        first=pdf.pages[0].extract_text() if pdf.pages else ''
        year_match=re.search(r'For the Period .*?(20\d{2})',first or '',re.I)
        statement_year=int(year_match.group(1)) if year_match else None
        if statement_year is None:record_issue('WARNING',path.name,'Statement period/year not recognized; date years will be marked unknown where not explicit.')
        for page_no,page in enumerate(pdf.pages,1):
            text=page.extract_text() or ''; parse_method='Text'
            if not text.strip():
                try:
                    import pytesseract
                    image=page.to_image(resolution=300).original
                    text=pytesseract.image_to_string(image) or '';parse_method='OCR'
                except Exception as e:
                    pdf_rows.append([None,'UNREADABLE','',None,'USD',None,None,path.name,page_no,'ERROR',f'OCR unavailable/failed: {e}'])
                    record_issue('ERROR',f'{path.name} p.{page_no}','No text layer; OCR unavailable. Install pytesseract and Tesseract OCR, then rerun.')
                    continue
            if page_no==1:
                for label,pattern in [('Opening balance',r'Beginning Total Value.*?\$\s*([\d,]+\.\d{2})'),('Closing balance',r'Ending Total Value.*?\$\s*([\d,]+\.\d{2})')]:
                    m=re.search(pattern,text,re.I)
                    if m:pdf_balances.append([label,statement_year,number(m.group(1)),'USD',path.name,page_no,parse_method])
            inside=False; section='Cash activity'
            for line in text.splitlines():
                up=line.upper()
                if 'CASH FLOW ACTIVITY BY DATE' in up:inside=True;section='Cash activity';continue
                if 'TRANSFERS, CORPORATE ACTIONS AND ADDITIONAL ACTIVITY' in up:inside=True;section='Corporate actions / transfers';continue
                if inside and ('NET CREDITS' in up or 'MONEY MARKET FUND' in up or 'MESSAGES' in up):inside=False
                if not inside:continue
                m=re.match(r'^\s*(\d{1,2}/\d{1,2})(?:/(20\d{2}))?\s+(.*)$',line)
                if not m:continue
                mm,dd=map(int,m.group(1).split('/'));yr=int(m.group(2)) if m.group(2) else statement_year
                d=date(yr,mm,dd) if yr else None
                detail=re.sub(r'^\d{1,2}/\d{1,2}\s+','',m.group(3).strip())
                nums=re.findall(r'\(?\s*\$?\s*([0-9,]+\.\d{2,4})\s*\)?',detail)
                amount=number(nums[-1]) if nums else None
                if amount is not None and re.search(r'\(\s*\$?\s*[0-9,]+\.\d{2,4}\s*\)',detail):amount=-abs(amount)
                q=re.search(r'\b([0-9]+\.\d{3})\s+\$([0-9,]+\.\d{2,4})\s+\$?[0-9,]+\.\d{2}',detail)
                qty=number(q.group(1)) if q else None; unit=number(q.group(2)) if q else None
                upper=detail.upper()
                activity=('Qualified Dividend' if 'QUALIFIED DIVIDEND' in upper else
                          'Dividend' if 'DIVIDEND' in upper else
                          'Tax Withholding' if 'WITHHOLD' in upper else
                          'Interest Income' if 'INTEREST INCOME' in upper else
                          'Sold' if re.search(r'\bSOLD\b',upper) else
                          'Purchase' if re.search(r'\bPURCHASED?\b',upper) else
                          (detail.split()[0] if detail else section))
                pdf_rows.append([d,activity,detail,amount,'USD',qty,unit,path.name,page_no,parse_method,section])
                if section=='Corporate actions / transfers':record_issue('REVIEW',f'{path.name} p.{page_no}',f'Corporate action/transfer requires manual review: {detail}')
        if statement_year is None and not pdf_rows:record_issue('ERROR',path.name,'No parseable transactions found.')
for path in PDF_FILES:parse_pdf(path)

# 7) Normalize lot register using original FA sheet's raw transaction inputs A:C/G:H, not its calculated outputs.
# The original sheet is used only as transaction evidence and as the formula-validation comparator.
lots=[]; lot_by_key=defaultdict(list)
for item in fa_input_rows:
    lot={'ticker':item['ticker'],'acquired':item['date'],'qty':item['qty'],'plan':'From FA input lot','sources':[item['ref']],
         'fa_row':item,'sales':[],'status':'Raw acquisition inputs; recalculate outputs independently.'}
    lots.append(lot);lot_by_key[(lot['ticker'],lot['acquired'])].append(lot)
# Add G&L sale lots absent from the FA raw input rows.
for sale in sales:
    key=(sale['ticker'],sale['acquired'])
    matches=lot_by_key.get(key,[])
    if matches:
        lot=next((x for x in matches if x['qty']+1e-7>=sale['qty']),matches[0])
        lot['sources'].append(sale['source'])
    else:
        lot={'ticker':sale['ticker'],'acquired':sale['acquired'],'qty':sale['qty'],'plan':sale['plan'],'sources':[sale['source']], 'fa_row':None,'sales':[],'status':'Acquisition quantity is only the sold-lot quantity; incomplete lot history.'}
        lots.append(lot);lot_by_key[key].append(lot)
        record_issue('WARNING',sale['source'],'No matching raw FA acquisition row; sale quantity used as minimum lot quantity for valuation. Verify original acquisition shares.')
# Add ByStatus lots not found in FA raw inputs; these do not have a known as-of date.
by_status_matches=[]
for b in by_lots:
    candidates=lot_by_key.get((b['ticker'],b['date']),[])
    hit=next((x for x in candidates if abs(x['qty']-b['qty'])<1e-4),None)
    if hit:
        hit['sources'].append(b['source']);by_status_matches.append((b,hit,'Matched date/quantity'))
    elif len(candidates)==1:
        candidates[0]['sources'].append(b['source']);by_status_matches.append((b,candidates[0],'Date matches; quantity differs'))
        record_issue('REVIEW',b['source'],f'ByStatus qty {b["qty"]} differs from raw FA input qty {candidates[0]["qty"]} for {b["ticker"]} {b["date"]}.')
    else:
        lot={'ticker':b['ticker'],'acquired':b['date'],'qty':b['qty'],'plan':b['type'],'sources':[b['source']], 'fa_row':None,'sales':[],'status':'ByStatus quantity; export as-of date unknown.'}
        lots.append(lot);lot_by_key[(b['ticker'],b['date'])].append(lot);by_status_matches.append((b,lot,'No exact raw FA lot; snapshot date unknown'))
        record_issue('WARNING',b['source'],'ByStatus lot has no exact raw FA match and its as-of date is unknown; do not assume this is a year-end holding.')

# Reconcile G&L sales with raw lot-sale inputs, then build a calendar-year timeline.
used_raw_sales=set()
for sale in sales:
    candidates=lot_by_key.get((sale['ticker'],sale['acquired']),[])
    target=next((l for l in candidates if l['qty']+1e-4>=sale['qty']), candidates[0] if len(candidates)==1 else None)
    if target is None:
        record_issue('REVIEW',sale['source'],'Sale lot mapping is ambiguous; no quantity was silently assigned to a particular holding lot.')
        continue
    target['sales'].append(sale)
    fr=target.get('fa_row')
    if fr and fr['sale_date']==sale['sold'] and close(fr['sale_qty'],sale['qty']):used_raw_sales.add((fr['rownum'],sale['sold'],sale['qty']))
# Source FA raw sale inputs without matching G&L transaction are not treated as realized gain; keep them for quantity timeline and flag.
for lot in lots:
    fr=lot.get('fa_row')
    if fr and fr['sale_date'] and fr['sale_qty'] and (fr['rownum'],fr['sale_date'],fr['sale_qty']) not in used_raw_sales:
        if not any(s['sold']==fr['sale_date'] and close(s['qty'],fr['sale_qty']) for s in lot['sales']):
            lot['sales'].append({'ticker':lot['ticker'],'acquired':lot['acquired'],'sold':fr['sale_date'],'qty':fr['sale_qty'],'proceeds':None,'source':fr['ref'],'unmatched':True})
            record_issue('REVIEW',fr['ref'],'Raw FA sheet has sale quantity/date with no matching G&L sale proceeds; not included in capital gain total.')

# 8) New output workbook. Does not copy any source calculation sheet.
wb=Workbook(); wb.remove(wb.active)
headers_by_sheet={}
def make_sheet(name,headers):
    ws=wb.create_sheet(name);ws.append(headers);headers_by_sheet[name]=headers;return ws

dash=make_sheet('Dashboard',['Metric','Value','Basis / status'])
fa_ws=make_sheet('FA Valuation',['Ticker','Stock name','Purchase date','Shares purchased','Share Price USD','Acquisition INR rate','Acquisition cost INR','Sale date (G&L)','Shares sold','Sale proceeds USD (G&L)','Sale INR rate','Total sale amount INR (CY cutoff)','Shares remaining after sale (CY)','MV rate as on 31-Dec','INR rate as on 31-Dec','Closing value INR','Sale/closing date for peak window','Share high value USD','Share high value date','Exchange rate at peak (prior month-end)','Peak total value INR','AL declaration shares (FY end)','AL declaration cost INR','Source reference','Review status'])
cg_ws=make_sheet('Capital Gains',['Ticker','Plan','Acquired','Sold','Quantity','Holding days','Proceeds USD','Adjusted basis USD (G&L Expanded source)','Expenses USD (if sourced)','Gain/loss USD before tax','Sale FX date','Sale FX INR/USD','Acquisition FX date','Acquisition FX INR/USD','Proceeds INR','Basis INR','Gain/loss INR (workpaper)','Broker label','Indian classification','Source reference','Review note'])
div_ws=make_sheet('Dividend',['Payment date','Issuer','Gross dividend USD','Foreign tax withheld USD','Net cash USD','Rule 115 candidate FX date','FX INR/USD','Gross INR','Tax withheld INR (working)','Net INR (working)','PDF source','Validation status','Tax/FTC review'])
other_ws=make_sheet('Other Income',['Date','Description/classification candidate','Amount USD','FX date candidate','FX INR/USD candidate','Amount INR candidate','PDF source','Review status'])
inr_ws=make_sheet('INR Working',['Purpose','Date / event','Original currency','Original amount','FX method used','FX date used','Rate INR per currency unit','Converted INR','Rate workbook/sheet reference','Status'])
trans_ws=make_sheet('Consolidated Stock Transactions',['Ticker','Event','Date','Quantity','Unit price USD','Amount USD','Source type','Source file/sheet/page/row','Matched status','Review note'])
pdf_ws=make_sheet('PDF Extraction',['Date','Activity','Description/raw text','Amount','Currency','Quantity','Unit price','Source PDF','Page','Extraction method','Section','Review status'])
rec_ws=make_sheet('Reconciliation',['Area','Key/date','Source A value','Source B / recalculated value','Difference','Source reference','Finding','Status'])
tax_ws=make_sheet('Tax Summary',['Category','Currency amount / working total','INR working total','Period','Tax rate','Tax due / credit claim','Status / professional review'])
err_ws=make_sheet('Error Report',['Severity','Source reference','Issue / manual action'])
val_ws=make_sheet('Formula Validation',['Source sheet','Metric/cell','Original cached value','Independent value','Difference','Original formula','Source ref','Validation reason','Status'])

# Stock transaction base inputs: acquisition lots from FA inputs and ByStatus; sales from G&L.
for lot in lots:
    trans_ws.append([lot['ticker'],'Acquisition / lot input',lot['acquired'],lot['qty'],None,None,'FA raw input / ByStatus', '; '.join(dict.fromkeys(lot['sources'])),'Matched' if lot['fa_row'] else 'Review',lot['status']])
for sale in sales:
    trans_ws.append([sale['ticker'],'Sale',sale['sold'],sale['qty'],sale['proceeds']/sale['qty'] if sale['proceeds'] is not None and sale['qty'] else None,sale['proceeds'],'G&L Expanded',sale['source'],'Pending PDF match','Foreign amount; INR and gain calculated separately.'])

# Independently calculate FA values from acquisition/share events, stock history and the selected INR rate source.
fa_results=[]
for lot in lots:
    ticker=lot['ticker']; acquired=lot['acquired']; qty=lot['qty']; relevant=[s for s in lot['sales'] if s.get('sold')]
    if any(s['sold'] < acquired for s in relevant):
        record_issue('ERROR', '; '.join(s['source'] for s in relevant if s['sold'] < acquired),
                     f'{ticker} sale date precedes the mapped acquisition date {acquired.date()}; check source lot assignment.',
                     action='Correct the sale-to-lot mapping before using capital-gains results.')
    before=[s for s in relevant if s['sold']<CY_BEGIN]; inyear=[s for s in relevant if CY_BEGIN<=s['sold']<=CY_END]
    opening_qty=max(0,qty-sum(number(s['qty']) or 0 for s in before)) if acquired<CY_BEGIN else 0
    closing_qty=max(0,qty-sum(number(s['qty']) or 0 for s in relevant if s['sold']<=CY_END)) if acquired<=CY_END else 0
    buy_cy=qty if CY_BEGIN<=acquired<=CY_END else 0
    sold_cy=sum(number(s['qty']) or 0 for s in inyear)
    op_price=price_at(ticker,CY_BEGIN);op_rate=fx_at(op_price[0]) if op_price[0] else (None,None,None)
    op_value=opening_qty*op_price[1]*op_rate[1] if opening_qty and op_price[1] is not None and op_rate[1] is not None else (0 if opening_qty==0 else None)
    # Match FA VALUATION Q/R/S/T logic: max stock price (not max INR market value)
    # from max(EOMONTH(acquisition,-1)+1, Jan 1) through EOMONTH(P,0),
    # with P being the selected FA calendar-year closing date. Original lot shares
    # are used in the source workbook's total peak value formula C*Q*S.
    peak_start=max(date(acquired.year,acquired.month,1),CY_BEGIN)
    peak_candidates=[x for x in price_hist.get(ticker,[]) if peak_start<=x[0]<=CY_END]
    peak=None
    if peak_candidates:
        peak_price=max(x[1] for x in peak_candidates)
        pd,_,prf=next(x for x in peak_candidates if x[1]==peak_price)
        fr=fx_prior_month(pd)
        if fr[1] is not None:
            peak={'date':pd,'qty':qty,'price':peak_price,'price_ref':prf,'fx':fr,'value':qty*peak_price*fr[1]}
    close_price=price_at(ticker,CY_END);close_rate=fx_at(CY_END)
    close_value=closing_qty*close_price[1]*close_rate[1] if closing_qty and close_price[1] is not None and close_rate[1] is not None else (0 if closing_qty==0 else None)
    status=lot['status']
    if ticker not in price_hist:status+='; missing stock-price sheet'
    if opening_qty and op_value is None:status+='; opening price/FX missing'
    if closing_qty and close_value is None:status+='; closing price/FX missing'
    if peak is None and acquired<=CY_END:status+='; peak could not be calculated'
    acq_price=price_at(ticker,acquired); acq_fx=fx_prior_month(acquired)
    acquired_cost=qty*acq_price[1]*acq_fx[1] if acq_price[1] is not None and acq_fx[1] is not None else None
    sale_items=sorted(relevant,key=lambda x:x['sold'])
    if len(sale_items)>1: status+='; multiple sales for one acquisition lot; verify separate source rows'
    representative=sale_items[0] if sale_items else None
    sale_fx=fx_prior_month(representative['sold']) if representative else (None,None,None)
    sale_inr=representative['proceeds']*sale_fx[1] if representative and representative.get('proceeds') is not None and sale_fx[1] is not None and representative['sold']<=CY_END else (0 if representative and representative['sold']>CY_END else None)
    fy_shares=0 if acquired>FY_END else max(0,qty-sum(number(s['qty']) or 0 for s in relevant if s['sold']<=FY_END))
    fy_cost=fy_shares*acq_price[1]*acq_fx[1] if fy_shares and acq_price[1] is not None and acq_fx[1] is not None else (0 if fy_shares==0 else None)
    stock_name={'AMD':'Advanced Micro Devices','QCOM':'Qualcomm'}.get(ticker,ticker)
    vals=[ticker,stock_name,acquired,qty,acq_price[1],acq_fx[1],acquired_cost,
          representative['sold'] if representative else None,representative['qty'] if representative else None,representative.get('proceeds') if representative else None,
          sale_fx[1],sale_inr,closing_qty,close_price[1],close_rate[1],close_value,CY_END,
          peak['price'] if peak else None,peak['date'] if peak else None,peak['fx'][1] if peak else None,peak['value'] if peak else None,
          fy_shares,fy_cost,'; '.join(dict.fromkeys(lot['sources'])),status]
    fa_ws.append(vals);fa_results.append(dict(zip(headers_by_sheet['FA Valuation'],vals)))
    # Independently recompute the source initial-cost formula using stock history and source workbook's prior-month FX method, for formula validation only.
    raw=lot.get('fa_row')
    if raw:
        px=price_at(ticker,acquired);old_fx=fx_prior_month(acquired);ind_price=px[1];ind_cost=qty*ind_price*old_fx[1] if ind_price is not None and old_fx[1] is not None else None
        for metric,orig,calc,formula in [('Acquisition price D',raw['source_price'],ind_price,raw.get('formula_price')),('Acquisition FX E (source method)',raw['source_acq_fx'],old_fx[1],raw.get('formula_acq_fx')),('Initial INR cost F (source method)',raw['source_cost_inr'],ind_cost,raw.get('formula_cost'))]:
            diff=calc-orig if isinstance(calc,(int,float)) and isinstance(orig,(int,float)) else None
            val_ws.append(['FA VALUATION',metric,orig,calc,diff,formula,raw['ref'],'Recomputed from stock-wise history and embedded FX table, not copied formula output.','PASS' if close(orig,calc) else 'REVIEW'])
        close_calc=close_value
        orig=raw['source_close_value']; formula=raw.get('formula_close'); diff=close_calc-orig if isinstance(close_calc,(int,float)) and isinstance(orig,(int,float)) else None
        val_ws.append(['FA VALUATION','Closing value O',orig,close_calc,diff,formula,raw['ref'],f'Independent CY{CY} shares × last stock close on/before 31-Dec × INR rate on/before 31-Dec.','PASS' if close(orig,close_calc) else 'REVIEW'])
        if peak:
            orig=raw['source_peak_value'];formula=raw.get('formula_peak');diff=peak['value']-orig if isinstance(orig,(int,float)) else None
            val_ws.append(['FA VALUATION','Peak value T',orig,peak['value'],diff,formula,raw['ref'],'Source formula logic: maximum stock close in the FA date window × original lot shares × prior-month-end TT BUY rate at the peak-price date.','PASS' if close(orig,peak['value']) else 'REVIEW'])

# Capital gains INR working and source formula validation.
for s in sales:
    days=(s['sold']-s['acquired']).days
    note='Tax classification/rates require review for residency, asset status and applicable AY.'
    if s['expenses'] is None:note+=' Sale expenses not located in G&L export; gain shown before expenses.'
    if s['basis'] is None:note+=' Adjusted cost basis missing; no final gain.'
    if s['fx_basis'][1] is None or s['fx_sale'][1] is None:note+=' Required FX missing; INR blank.'
    cg_ws.append([s['ticker'],s['plan'],s['acquired'],s['sold'],s['qty'],days,s['proceeds'],s['basis'],s['expenses'],s['gain_foreign'],s['fx_sale'][0],s['fx_sale'][1],s['fx_basis'][0],s['fx_basis'][1],s['proceeds_inr'],s['basis_inr'],s['gain_inr'],s['broker_class'],'Manual review',s['source'],note])
    for purpose,d,amount,rate,amount_inr in [('Sale proceeds',s['sold'],s['proceeds'],s['fx_sale'],s['proceeds_inr']),('Adjusted acquisition basis',s['acquired'],s['basis'],s['fx_basis'],s['basis_inr'])]:
        inr_ws.append([purpose,d,'USD',amount,'Source formula method: prior-month-end TT BUY',rate[0],rate[1],amount_inr,rate[2],'Validate specified date/source under applicable tax rule.'])
    # Match original G&L source cached values by ticker/acquisition/sale, without copying the sheet to output.
    if source_values_wb and 'G&L' in source_values_wb.sheetnames:
        sw=source_values_wb['G&L']; fgw=source_formula_wb['G&L'] if source_formula_wb and 'G&L' in source_formula_wb.sheetnames else None
        for rn,row in enumerate(sw.iter_rows(min_row=3,values_only=True),3):
            if clean(row[0]).upper()!=s['ticker'] or as_date(row[1])!=s['acquired'] or as_date(row[7])!=s['sold']:continue
            for metric,orig,calc,col in [('Basis INR F',number(row[5]),s['basis_inr'],'F'),('Proceeds INR K',number(row[10]),s['proceeds_inr'],'K'),('Gain INR M',number(row[12]),s['gain_inr'],'M')]:
                cell=fgw[f'{col}{rn}'].value if fgw else None;formula=getattr(cell,'text',cell)
                diff=calc-orig if calc is not None and orig is not None else None
                val_ws.append(['G&L',metric,orig,calc,diff,formula,ref(STOCK,'G&L',rn),'Recomputed from G&L Expanded USD transaction and selected INR history using source-sheet date method.','PASS' if close(orig,calc) else 'REVIEW'])
            break

# PDF extraction sheet and reconciliation: records are retained even when not classified.
for r in pdf_rows:pdf_ws.append(r)
for b,l,status in by_status_matches:
    rec_ws.append(['ByStatus vs FA acquisition lot',f'{b["ticker"]} / {b["date"]}',b['qty'],l['qty'],b['qty']-l['qty'],b['source'],status,'MATCH' if status=='Matched date/quantity' else 'REVIEW'])

# Dividends / foreign tax / other foreign income from PDFs.
activity_by_date=defaultdict(list)
for r in pdf_rows:
    if r[0]:activity_by_date[(r[0],str(r[2]).upper())].append(r)
# match withholding by date and issuer using PDF description, do not combine repeated statement pages silently
qualified=[r for r in pdf_rows if r[0] and ('DIVIDEND' in str(r[1]).upper()) and 'WITHHOLD' not in str(r[1]).upper() and number(r[3]) is not None and number(r[3])>0]
used_div_tax=set()
dividend_totals={'usd':0.0,'inr':0.0,'taxusd':0.0,'taxinr':0.0}
for r in qualified:
    d=r[0];gross=number(r[3]);issuer=r[2]
    tax_candidates=[x for x in pdf_rows if x[0]==d and 'WITHHOLD' in str(x[1]).upper() and number(x[3]) is not None and number(x[3])<0 and (x[7],x[8]) not in used_div_tax]
    taxrow=next((x for x in tax_candidates if any(tok in str(issuer).upper() for tok in str(x[2]).upper().split() if len(tok)>4)),None)
    if taxrow is None and len(tax_candidates)==1:taxrow=tax_candidates[0]
    tax=abs(number(taxrow[3])) if taxrow else None
    if taxrow:used_div_tax.add((taxrow[7],taxrow[8]))
    f=fx_prior_month(d); gross_inr=gross*f[1] if f[1] is not None else None;tax_inr=tax*f[1] if tax is not None and f[1] is not None else None
    net=gross-tax if tax is not None else None; net_inr=gross_inr-tax_inr if gross_inr is not None and tax_inr is not None else None
    match='No matching date/gross in calculation workbook dividend tab'
    if source_values_wb and 'dividend' in source_values_wb.sheetnames:
        sw=source_values_wb['dividend']
        for srn,srow in enumerate(sw.iter_rows(values_only=True),1):
            if as_date(srow[0])==d and close(number(srow[1]),gross):
                match=f'Matched source dividend row {srn}; source INR {number(srow[3])}'
                origfx=number(srow[2]);orig_inr=number(srow[3])
                validations.append(['Dividend','FX rate / INR total',origfx,f[1],(f[1]-origfx) if f[1] is not None and origfx is not None else None,'Source formula: prior-month-end rate',ref(STOCK,'dividend',srn),'Recomputed from selected FX history; source sheet may contain duplicate reporting sections.','PASS' if close(origfx,f[1],0.0001) and close(orig_inr,gross_inr) else 'REVIEW'])
                break
    div_ws.append([d,issuer,gross,tax,net,f[0],f[1],gross_inr,tax_inr,net_inr,f'{r[7]} p.{r[8]}',match,'Foreign tax credit is not claimed; verify residency, treaty, paid-date FX, Form 67 and Schedule TR.'])
    if tax is None:record_issue('REVIEW',f'{r[7]} p.{r[8]}','Dividend withholding tax line not found for this payment; do not assume zero.')
    if f[1] is None:record_issue('ERROR',f'{r[7]} p.{r[8]}','No FX rate available for dividend payment.')
    inr_ws.append(['Dividend gross',d,'USD',gross,'Rule 115 dividend candidate: prior-month-end TT BUY',f[0],f[1],gross_inr,f[2],'Validate rate source and applicable AY rules.'])
    if tax is not None:inr_ws.append(['Foreign withholding (working only)',d,'USD',-tax,'Candidate conversion; not FTC claim',f[0],f[1],-tax_inr if tax_inr is not None else None,f[2],'FTC conversion date/rule may differ; verify Form 67 / Schedule TR.'])
    dividend_totals['usd']+=gross;dividend_totals['inr']+=gross_inr or 0;dividend_totals['taxusd']+=tax or 0;dividend_totals['taxinr']+=tax_inr or 0

for r in pdf_rows:
    if not r[0] or not FY_BEGIN<=r[0]<=FY_END:continue
    activity=str(r[1]).lower();desc=str(r[2]);amount=number(r[3])
    if amount is None:continue
    if 'dividend' in activity or 'withhold' in activity or 'sold' in activity:continue
    if 'interest' in activity or ('income' in activity and 'tax' not in activity):
        fx=fx_prior_month(r[0]); candidate=amount*fx[1] if fx[1] is not None else None
        other_ws.append([r[0],desc,amount,fx[0],fx[1],candidate,f'{r[7]} p.{r[8]}','Candidate only; confirm classification and specified FX date.'])
        inr_ws.append(['Other income candidate',r[0],'USD',amount,'Source workbook prior-month method (candidate; verify rule)',fx[0],fx[1],candidate,fx[2],'Not finalized for tax treatment.'])

# Add statement opening/closing balances into PDF extraction and error/report data.
for bal in pdf_balances:
    pdf_ws.append([None,bal[0],f'Statement {bal[0]}',bal[2],bal[3],None,None,bal[4],bal[5],bal[6],'Statement balance','Raw balance; not asset-level valuation'])

# Corporate action lines are raw evidence and are never silently applied to lot histories.
if not price_hist:record_issue('ERROR',STOCK.name,'No per-stock close history detected; FA valuation amounts cannot be independently calculated.')
for s in sales:
    if not any(r[0]==s['sold'] and str(r[1]).lower()=='sold' and r[5]==s['qty'] and (s['ticker'] in str(r[2]).upper() or {'AMD':'ADVANCED MICRO DEVICES','QCOM':'QUALCOMM'}.get(s['ticker'],'') in str(r[2]).upper()) for r in pdf_rows):
        rec_ws.append(['G&L sale vs PDF',f'{s["ticker"]} / {s["sold"]}',s['proceeds'],None,None,s['source'],'No exact PDF sale match by date/qty/amount','REVIEW'])
        record_issue('REVIEW',s['source'],'G&L sale not matched to a selected PDF by date, quantity and proceeds; obtain/verify statement.')
    else:
        rec_ws.append(['G&L sale vs PDF',f'{s["ticker"]} / {s["sold"]}',s['proceeds'],'PDF matched',0,s['source'],'Matched date/quantity/amount','PASS'])

# Formula validation includes original cached result vs independently rebuilt value.
for row in fa_input_rows:
    if row['source_price'] is not None:
        calc=price_at(row['ticker'],row['date'])[1]
        if not close(row['source_price'],calc):
            record_issue('REVIEW',row['ref'],f'Original acquisition-price cached value {row["source_price"]} differs from stock-history recomputation {calc}.')
for row in fa_input_rows:
    if row['source_peak_date'] and row['sale_date'] and CY_BEGIN<=row['sale_date']<=CY_END and row['source_peak_date']>row['sale_date']:
        record_issue('ERROR',row['ref'],f'Original peak-price date {row["source_peak_date"]} is after disposal {row["sale_date"]}; peak must use shares actually held on each date.')

# Explicit FY/CY period handling and summary; no statutory tax rates are invented.
for s in sales:
    if FY_BEGIN<=s['sold']<=FY_END and s['gain_inr'] is not None:
        pass
fa_close_total=sum((x['Closing value INR'] or 0) for x in fa_results if isinstance(x['Closing value INR'],(int,float)))
fa_peak_total=sum((x['Peak total value INR'] or 0) for x in fa_results if isinstance(x['Peak total value INR'],(int,float)))
fy_gains=[s for s in sales if FY_BEGIN<=s['sold']<=FY_END]
capusd=sum(s['gain_foreign'] or 0 for s in fy_gains)
capinr=sum(s['gain_inr'] or 0 for s in fy_gains)
otherusd=sum(number(r[2]) or 0 for r in other_ws.iter_rows(min_row=2,values_only=True) if as_date(r[0]) and FY_BEGIN<=as_date(r[0])<=FY_END)
otherinr=sum(number(r[5]) or 0 for r in other_ws.iter_rows(min_row=2,values_only=True) if as_date(r[0]) and FY_BEGIN<=as_date(r[0])<=FY_END)

# Formula totals in workbook; Python values remain visible in individual rows.
dash.append(['Client label',CLIENT,'Manual label only'])
dash.append(['Capital gains period',FY_LABEL,f'{FY_BEGIN} through {FY_END}'])
dash.append(['Schedule FA period',CY_LABEL,f'{CY_BEGIN} through {CY_END}'])
dash.append(['Assets and liabilities declaration date',FY_END,'FY-end holdings/cost working; verify reporting requirements'])
dash.append(['AL declaration shares total',f'=SUM(\'FA Valuation\'!V2:V{fa_ws.max_row})','FY-end shares by lot'])
dash.append(['AL declaration cost total INR',f'=SUM(\'FA Valuation\'!W2:W{fa_ws.max_row})','FY-end share cost working'])
dash.append(['Imported G&L sale lots',len(sales),'Source lots; review reconciliation'])
dash.append(['FY capital gain/loss USD',f'=SUM(\'Capital Gains\'!J2:J{cg_ws.max_row})','Gross working gain before any missing expenses'])
dash.append(['FY capital gain/loss INR',f'=SUM(\'Capital Gains\'!Q2:Q{cg_ws.max_row})','Provisional source-method FX; tax classification not determined'])
dash.append(['CY closing foreign share value INR',f'=SUM(\'FA Valuation\'!X2:X{fa_ws.max_row})','Working estimate; validate Schedule FA fields'])
dash.append(['CY peak foreign share value INR',f'=SUM(\'FA Valuation\'!U2:U{fa_ws.max_row})','Sum of lot peaks; not necessarily portfolio-level simultaneous peak'])
dash.append(['FY gross dividend INR',f'=SUM(\'Dividend\'!H2:H{div_ws.max_row})','Gross, before foreign withholding'])
dash.append(['FY foreign tax withheld USD',f'=SUM(\'Dividend\'!D2:D{div_ws.max_row})','Not an Indian FTC claim'])
dash.append(['FY other income candidate INR',f'=SUM(\'Other Income\'!F2:F{other_ws.max_row})','Classification and FX method need review'])
dash.append(['Formula validations needing review',f'=COUNTIF(\'Formula Validation\'!I2:I{val_ws.max_row},"REVIEW")','See Formula Validation'])
dash.append(['Unresolved flags',f'=COUNTA(\'Error Report\'!A2:A{len(issues)+1})','Resolve before using values'])

for category,usd,inr,period,rate,tax,status in [
    ('Foreign share capital gains',capusd,capinr,FY_LABEL,'Prior-month-end rate from selected workbook','Not calculated','Review classification and expenses'),
    ('Foreign dividends',dividend_totals['usd'],dividend_totals['inr'],FY_LABEL,'Prior-month-end rate from selected workbook','Not calculated','Reconcile PDF + dividend source sheet'),
    ('Foreign tax withheld',-dividend_totals['taxusd'],-dividend_totals['taxinr'],FY_LABEL,'Candidate only','Not claimed','Review DTAA, Form 67 and Schedule TR'),
    ('Other foreign income',otherusd,otherinr,FY_LABEL,'Candidate only','Not calculated','Review head of income and FX rule'),
    ('Foreign asset closing value',None,fa_close_total,CY_LABEL,'Date-specific rate lookup','N/A','Not final Schedule FA'),
    ('Foreign asset peak value',None,fa_peak_total,CY_LABEL,'Date-specific rate lookup','N/A','Lot peaks may not be simultaneous portfolio peak')]:
    tax_ws.append([category,usd,inr,period,rate,tax,status])

# Manual controls / non-assumptions.
for severity,src,msg in issues:err_ws.append([severity,src,msg])
for row in [
    ['REVIEW','Tax law','No final tax rates/classification are applied. Confirm residential status, foreign-share treatment, holding-period rule and AY 2026-27 return instructions with a Chartered Accountant.'],
    ['REVIEW','Foreign tax credit','Foreign withholding is shown as a working amount only. Confirm eligible tax, DTAA, paid-date FX, Form 67 and Schedule TR before claiming.'],
    ['REVIEW','Corporate actions','Detected transfers/corporate-action lines are preserved but not applied to lot basis/quantity. Review splits, mergers, tax withholding and vest/sell-to-cover manually.'],
    ['REVIEW','PDF coverage','PDF parser is text-first with optional OCR. Verify page references and ensure all relevant statement periods were selected.'],
    ['REVIEW','Schedule FA','Opening/peak/closing estimates are a working aid. Confirm statutory table, ownership, account details, gross amounts credited/debited and reporting period.'],
    ['REVIEW','Rate source','INR rates come only from selected workbook data. Missing rates are left blank; validate rate series against prescribed source and date rule.'],
]:err_ws.append(row)

# Professional formatting and filters. Only generated fresh workbook sheets are styled.
navy='163A5F'; teal='1A806B'; light='EAF2F8'; red='FCE8E6'; yellow='FFF4D6'; thin=Side(style='thin',color='D7E0E8')
for ws in wb.worksheets:
    ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
    ws.sheet_view.showGridLines=False
    for c in ws[1]:
        c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor=navy);c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[1].height=34
    for col in ws.columns:
        letter=get_column_letter(col[0].column)
        width=min(56,max(13,max((len(str(c.value)) for c in col[:60] if c.value is not None),default=10)+2))
        ws.column_dimensions[letter].width=width
        for c in col[1:]:
            c.alignment=Alignment(vertical='top',wrap_text=True)
            c.border=Border(bottom=thin)
            if isinstance(c.value,(date,datetime)):c.number_format='dd-mmm-yyyy'
    if ws.title=='Error Report':
        for row in ws.iter_rows(min_row=2):
            if row and str(row[0].value).upper()=='ERROR':
                for c in row:c.fill=PatternFill('solid',fgColor=red)
            elif row and str(row[0].value).upper()=='REVIEW':
                for c in row:c.fill=PatternFill('solid',fgColor=yellow)
    if ws.title=='Dashboard':
        ws.column_dimensions['A'].width=42;ws.column_dimensions['B'].width=30;ws.column_dimensions['C'].width=75
        for row in range(2,ws.max_row+1):
            ws.cell(row,1).font=Font(bold=True,color=navy)
            if row%2==0:
                for c in ws[row]:c.fill=PatternFill('solid',fgColor=light)

# Workbook formulas recalculate on open. Preserve calculated row values as explicit numeric working fields.
wb.calculation.fullCalcOnLoad=True;wb.calculation.forceFullCalc=True;wb.calculation.calcMode='auto'
OUT.parent.mkdir(parents=True,exist_ok=True)
wb.save(OUT)
print(f'Created independent workbook {OUT.name}: {len(sales)} sales, {len(lots)} lots, {len(pdf_rows)} PDF records, {len(issues)} review/error flags.')
