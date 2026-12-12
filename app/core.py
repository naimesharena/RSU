"""Independent workbook calculations for the Foreign Assets & Income Tax Working Tool.

The engine intentionally reads source transaction and market/rate sheets, never copies
calculation tabs. It is a working-paper aid; it does not determine legal tax treatment.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


@dataclass
class Issue:
    severity: str
    area: str
    message: str
    source: str = ""


def as_date(value: Any) -> date | None:
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    if isinstance(value, (int, float)):
        try:
            return (datetime(1899, 12, 30) + timedelta(days=value)).date()
        except (OverflowError, ValueError): return None
    if isinstance(value, str):
        value=value.strip()
        for fmt in ("%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y"):
            try: return datetime.strptime(value, fmt).date()
            except ValueError: pass
    return None


def norm(s: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(s or "").lower())


def num(v: Any) -> float | None:
    if isinstance(v, bool) or v is None: return None
    if isinstance(v, (int,float)): return float(v)
    if isinstance(v, str):
        t=v.strip().replace(",","").replace("$","").replace("₹","")
        if t.startswith("(") and t.endswith(")"): t="-"+t[1:-1]
        try: return float(t)
        except ValueError: return None
    return None


def rows_from_sheet(ws):
    return [list(r) for r in ws.iter_rows(values_only=True)]


def find_header(rows, candidates: Iterable[str], limit=20):
    cands=[norm(x) for x in candidates]
    for i,row in enumerate(rows[:limit]):
        keys=[norm(x) for x in row]
        if any(k and any(k in x or x in k for x in keys if x) for k in cands): return i, keys
    return None, []


def load_rate_series(path: str, sheet: str, date_col: int, value_col: int):
    wb=load_workbook(path, data_only=True, read_only=True)
    ws=wb[sheet]
    out=[]
    for i,row in enumerate(ws.iter_rows(values_only=True),1):
        d=as_date(row[date_col-1] if len(row)>=date_col else None)
        v=num(row[value_col-1] if len(row)>=value_col else None)
        if d and v is not None and v>0: out.append((d,v,i))
    wb.close()
    return sorted(out)


def lookup_rate(series, target: date, mode="on_or_before"):
    qualifying=[x for x in series if x[0] <= target]
    return qualifying[-1] if qualifying else None


def read_gl_files(paths: list[str]):
    records=[]; issues=[]
    # Expanded brokerage exports: data rows identified by Record Type=Sell and named columns.
    for path in paths:
        wb=load_workbook(path,data_only=True,read_only=True)
        for ws in wb.worksheets:
            rows=rows_from_sheet(ws)
            header_i,headers=find_header(rows,["Record Type","Date Acquired","Adjusted Cost Basis","Total Proceeds"])
            if header_i is None: continue
            ix={h:i for i,h in enumerate(headers) if h}
            def col(*names):
                for name in names:
                    key=norm(name)
                    if key in ix:return ix[key]
                return None
            fields={"record":col("Record Type"),"symbol":col("Symbol"),"qty":col("Quantity"),"acq":col("Date Acquired"),"basis":col("Adjusted Cost Basis"),"sold":col("Date Sold"),"proceeds":col("Total Proceeds"),"plan":col("Plan Type")}
            required=["record","qty","acq","basis","sold","proceeds"]
            if any(fields[k] is None for k in required):
                issues.append(Issue("Review","G&L Import",f"Could not map required transaction columns in {ws.title}.",path)); continue
            for rn,row in enumerate(rows[header_i+1:],header_i+2):
                record=str(row[fields['record']] or "").strip().lower() if fields['record']<len(row) else ""
                if record not in ("sell","sale","sold"): continue
                get=lambda key: row[fields[key]] if fields[key] is not None and fields[key]<len(row) else None
                acq=as_date(get("acq")); sold=as_date(get("sold")); qty=num(get("qty")); basis=num(get("basis")); proceeds=num(get("proceeds"))
                if not acq or qty is None or basis is None:
                    issues.append(Issue("Review","G&L Import",f"Incomplete transaction at {ws.title}!row {rn}.",path)); continue
                records.append({"symbol":str(get("symbol") or "").strip().upper(),"plan":get("plan"),"quantity":qty,"acquired":acq,"basis_usd":basis,"sold":sold,"proceeds_usd":proceeds,"source":f"{Path(path).name} | {ws.title}!row {rn}"})
        wb.close()
    return records,issues


def read_holding_files(paths: list[str]):
    """Read currently sellable acquisition lots from ByStatus Expanded exports.

    These rows are treated as candidate unsold lots, not blindly trusted as-of balances.
    Each lot is subsequently reconstructed at reporting dates and compared with PDF
    statement position quantities.
    """
    records=[]; issues=[]
    for path in paths:
        try:
            wb=load_workbook(path,data_only=True,read_only=True)
            found=False
            for ws in wb.worksheets:
                if "sellable" not in norm(ws.title):
                    continue
                rows=rows_from_sheet(ws)
                header_i,headers=find_header(rows,["Sellable Qty.","Date Acquired","Record Type"])
                if header_i is None: continue
                ix={h:i for i,h in enumerate(headers) if h}
                def col(*names):
                    for name in names:
                        key=norm(name)
                        if key in ix:return ix[key]
                    return None
                fields={"record":col("Record Type"),"symbol":col("Symbol"),"plan":col("Plan Type"),"acq":col("Date Acquired"),"qty":col("Sellable Qty.")}
                if any(fields[k] is None for k in ("record","symbol","acq","qty")):
                    issues.append(Issue("Review","ByStatus Import",f"Could not map Record Type, Symbol, Date Acquired and Sellable Qty. in {ws.title}.",path));continue
                found=True
                for rn,row in enumerate(rows[header_i+1:],header_i+2):
                    record=str(row[fields["record"]] or "").strip().lower() if fields["record"]<len(row) else ""
                    if record not in ("grant","purchase"):continue
                    get=lambda key: row[fields[key]] if fields[key] is not None and fields[key]<len(row) else None
                    sym=str(get("symbol") or "").strip().upper();acq=as_date(get("acq"));qty=num(get("qty"))
                    if not sym or not acq or qty is None or qty<=0:
                        issues.append(Issue("Review","ByStatus Import",f"Invalid open holding at {ws.title}!row {rn}.",path));continue
                    records.append({"symbol":sym,"plan":get("plan"),"quantity":qty,"acquired":acq,"basis_usd":None,"sold":None,"proceeds_usd":None,"source":f"{Path(path).name} | {ws.title}!row {rn}","origin":"ByStatus candidate holding"})
            wb.close()
            if not found:issues.append(Issue("Review","ByStatus Import","No Sellable worksheet with recognizable holdings rows was found.",path))
        except Exception as exc:
            issues.append(Issue("Error","ByStatus Import",str(exc),path))
    return records,issues


def read_market_sheet(path: str, sheet: str):
    wb=load_workbook(path,data_only=True,read_only=True); ws=wb[sheet]; rows=rows_from_sheet(ws); wb.close()
    header_i,headers=find_header(rows,["Date","Close/Last","High"])
    if header_i is None: return [], "No recognizable Date/Close/High headers"
    def ix(*names):
        for n in names:
            for j,h in enumerate(headers):
                if norm(n) in h:return j
        return None
    di=ix("Date"); ci=ix("Close/Last","Close","Last"); hi=ix("High")
    if di is None or ci is None:return [],"Date and Close columns are required"
    out=[]
    for rn,row in enumerate(rows[header_i+1:],header_i+2):
        d=as_date(row[di] if di<len(row) else None); close=num(row[ci] if ci<len(row) else None); high=num(row[hi] if hi is not None and hi<len(row) else None)
        if d and close is not None:out.append((d,close,high,rn))
    return sorted(out),None


def _statement_end_date(text: str) -> date | None:
    for line in text.splitlines()[:4]:
        if "for the period" not in line.lower():continue
        match=re.search(r"For the Period\s+([A-Za-z]+)\s+\d{1,2}\s*-\s*(?:([A-Za-z]+)\s*)?(\d{1,2}),?\s*(\d{4})",line,re.I)
        if match:
            month=match.group(2) or match.group(1)
            try:return datetime.strptime(f"{month} {match.group(3)} {match.group(4)}","%B %d %Y").date()
            except ValueError:
                try:return datetime.strptime(f"{month} {match.group(3)} {match.group(4)}","%b %d %Y").date()
                except ValueError:pass
    # Statement covers commonly contain the exact ending date as well.
    m=re.search(r"Ending Total Value\s*\(as of\s*(\d{1,2}/\d{1,2}/\d{2,4})",text,re.I)
    return as_date(m.group(1)) if m else None


def _extract_pdf_stock_positions(text: str, file_name: str, page_number: int, symbols=("AMD","QCOM")):
    report_date=_statement_end_date(text)
    if not report_date or "securitydescriptionquantityshareprice" not in norm(text):return []
    out=[]
    for symbol in symbols:
        # E*TRADE table row e.g. QUALCOMM INC (QCOM) 152.000 $171.050 ...
        match=re.search(rf"\({re.escape(symbol)}\)\s+([\d,]+\.\d+)",text,re.I)
        if not match:continue
        shares=num(match.group(1))
        if shares is not None:
            out.append({"symbol":symbol,"date":report_date,"shares":shares,"source":f"{file_name} | PDF page {page_number}"})
    return out


def pdf_extract(paths, symbols=("AMD","QCOM")):
    extracted=[]; issues=[]; stock_positions=[]
    for path in paths:
        try:
            import pdfplumber
            with pdfplumber.open(path) as pdf:
                for pageno,page in enumerate(pdf.pages,1):
                    text=(page.extract_text() or "").strip()
                    extracted.append((Path(path).name,pageno,text,"Text extraction" if text else "OCR needed"))
                    if not text: issues.append(Issue("Review","PDF Extraction",f"Page {pageno} has no selectable text; OCR/manual review required.",Path(path).name))
                    else:stock_positions.extend(_extract_pdf_stock_positions(text,Path(path).name,pageno,symbols))
        except ImportError:
            issues.append(Issue("Review","PDF Extraction","Install pdfplumber to extract PDF text; source file retained in audit list.",Path(path).name))
        except Exception as exc:
            issues.append(Issue("Error","PDF Extraction",str(exc),Path(path).name))
    return extracted,issues,stock_positions


def make_output(*, fy_start: int, gl_paths: list[str], holding_paths: list[str], market_path: str,
                market_sheets: dict[str,str], rate_path: str, rate_sheet: str,
                rate_date_col: int, rate_value_col: int, pdf_paths: list[str], output_path: str,
                rate_rule: str="preceding month-end"):
    fy_start_date=date(fy_start,4,1); fy_end=date(fy_start+1,3,31)
    cy_start=date(fy_start,1,1); cy_end=date(fy_start,12,31)
    issues=[]
    sale_lots,more=read_gl_files(gl_paths); issues.extend(more)
    open_lots,holding_issues=read_holding_files(holding_paths);issues.extend(holding_issues)
    lots=sale_lots+open_lots
    if not holding_paths:
        issues.append(Issue("Review","FA Completeness","No ByStatus Sellable workbook was selected. Unsold acquisition lots cannot be reconstructed from G&L sale rows alone."))
    issues.extend([
        Issue("Review","FA Completeness","ByStatus is a point-in-time source. Historical holdings are reconstructed from acquisition lots and G&L sales, then compared with dated PDF statement balances; investigate every mismatch and any sale/transfer missing from G&L."),
        Issue("Review","Dividend","No structured dividend input mapping is configured; the Dividend schedule remains blank until dividend transactions are independently entered and reviewed."),
        Issue("Review","Other Income / FTC","Other foreign income, withholding evidence, DTAA/Form 67 and Schedule TR are not inferred from PDF text; complete those schedules manually."),
        Issue("Review","Formula Audit","Source formula-by-formula validation is not connected. The source calculation sheet is not copied; compare its formulas and results manually."),
    ])
    try: rates=load_rate_series(rate_path,rate_sheet,rate_date_col,rate_value_col)
    except Exception as exc: raise ValueError(f"Cannot read INR rate series: {exc}")
    if not rates: issues.append(Issue("Error","INR Working","No valid date/rate rows were found."))
    symbols=sorted({x['symbol'] for x in lots if x['symbol']})
    pdf_rows,pdf_issues,pdf_positions=pdf_extract(pdf_paths,symbols); issues.extend(pdf_issues)
    if pdf_paths and not pdf_positions:
        issues.append(Issue("Review","PDF / Holding Reconciliation","No dated stock position totals were parsed from the selected PDFs. Confirm statement layout/OCR and reconcile the holdings manually."))
    for sym in symbols:
        for required_date,label in ((cy_end,"Schedule FA calendar-year end"),(fy_end,"assets/liabilities FY-end")):
            if not any(x["symbol"]==sym and x["date"]==required_date for x in pdf_positions):
                issues.append(Issue("Review","PDF Coverage",f"No parsed {sym} PDF position balance exactly on {required_date} ({label}); obtain the dated statement or document a manual reconciliation."))
    price_data={}; price_sheets={}
    for sym in symbols:
        sheet=market_sheets.get(sym,"")
        if not sheet:
            issues.append(Issue("Review","Market Data",f"No price-history sheet selected for {sym}.")); continue
        try:
            series,err=read_market_sheet(market_path,sheet)
            if err: issues.append(Issue("Review","Market Data",f"{sym}: {err}",f"{market_path} | {sheet}"))
            else:price_data[sym]=series;price_sheets[sym]=sheet
        except Exception as exc: issues.append(Issue("Error","Market Data",f"{sym}: {exc}",sheet))

    def rate_for(d, preceding=False):
        target=d
        if preceding:
            # Match the user's existing workbook methodology: last populated rate on/before
            # the last day of the month before the transaction month.
            target=date(d.year,d.month,1)-timedelta(days=1)
        return lookup_rate(rates,target)
    def price_for(sym,d,field="close"):
        hits=[x for x in price_data.get(sym,[]) if x[0]<=d]
        return hits[-1] if hits else None

    fa=[]; cg=[]; reconciliation=[]; transactions=[]
    for lot in lots:
        sym=lot['symbol']; acq=lot['acquired']; sold=lot['sold']; qty=lot['quantity']
        if acq<=fy_end:
            opening_qty=qty if acq<cy_start else 0
            if sold and sold<cy_start: opening_qty=0
            closing_qty=qty if acq<=cy_end and (not sold or sold>cy_end) else 0
            p=price_for(sym,cy_end) if acq<=cy_end else None
            r=rate_for(cy_end) if acq<=cy_end else None
            acquisition_price=price_for(sym,acq)
            acquisition_fx=rate_for(acq,True)
            sale_fx=rate_for(sold,True) if sold else None
            sale_amount_inr=(lot['proceeds_usd']*sale_fx[1] if sold and sold<=cy_end and lot['proceeds_usd'] is not None and sale_fx else (0 if not sold or sold>cy_end else None))
            if not acquisition_price:
                issues.append(Issue("Review","FA Valuation",f"No acquisition-date/previous market price available for {sym} on {acq}.",price_sheets.get(sym,"")))
            if not acquisition_fx:
                issues.append(Issue("Review","INR Working",f"No preceding-month-end INR rate for {sym} acquisition on {acq}."))
            if sold and sold<=cy_end and not sale_fx:
                issues.append(Issue("Review","INR Working",f"No preceding-month-end INR rate for {sym} sale on {sold}."))
            if closing_qty:
                if not p: issues.append(Issue("Review","FA Valuation",f"No closing/previous price available for {sym} on {cy_end}.",price_sheets.get(sym,"")))
                if not r: issues.append(Issue("Review","FA Valuation",f"No INR rate available on/before {cy_end}."))
            fa.append({"symbol":sym,"acquired":acq,"opening_qty":opening_qty,"quantity":qty,"sold":sold,"sold_qty":qty if sold else 0,
                       "closing_qty":closing_qty,"market_price":p[1] if p else None,"market_date":p[0] if p else None,
                       "rate":r[1] if r else None,"rate_date":r[0] if r else None,
                       "closing_inr":closing_qty*p[1]*r[1] if closing_qty and p and r else (0 if closing_qty==0 else None),
                       "acquisition_price":acquisition_price[1] if acquisition_price else None,
                       "acquisition_price_date":acquisition_price[0] if acquisition_price else None,
                       "acquisition_fx":acquisition_fx[1] if acquisition_fx else None,
                       "acquisition_fx_date":acquisition_fx[0] if acquisition_fx else None,
                       "acquisition_cost_usd":qty*acquisition_price[1] if acquisition_price else None,
                       "acquisition_cost_inr":qty*acquisition_price[1]*acquisition_fx[1] if acquisition_price and acquisition_fx else None,
                       "sale_fx":sale_fx[1] if sale_fx else None,"sale_fx_date":sale_fx[0] if sale_fx else None,
                       "sale_proceeds_usd":lot['proceeds_usd'],"sale_amount_inr":sale_amount_inr,
                       "sale_shares":qty if sold and sold<=cy_end else 0,
                       "cost_usd":lot['basis_usd'],"source":lot['source']})
        if sold and fy_start_date<=sold<=fy_end:
            buy_rate=rate_for(acq,True); sell_rate=rate_for(sold,True)
            proceeds=lot['proceeds_usd']
            buy_inr=lot['basis_usd']*buy_rate[1] if buy_rate else None
            sale_inr=proceeds*sell_rate[1] if proceeds is not None and sell_rate else None
            gain=sale_inr-buy_inr if sale_inr is not None and buy_inr is not None else None
            hold=(sold-acq).days
            classification="Unclassified — confirm applicable AY holding-period rules"
            cg.append({"symbol":sym,"acquired":acq,"sold":sold,"quantity":qty,"cost_usd":lot['basis_usd'],"buy_rate":buy_rate[1] if buy_rate else None,"buy_rate_date":buy_rate[0] if buy_rate else None,"cost_inr":buy_inr,"proceeds_usd":proceeds,"sale_rate":sell_rate[1] if sell_rate else None,"sale_rate_date":sell_rate[0] if sell_rate else None,"sale_inr":sale_inr,"gain":gain,"holding_days":hold,"classification":classification,"source":lot['source']})
            if not buy_rate or not sell_rate: issues.append(Issue("Review","Capital Gains",f"Missing INR rate for {sym} acquisition or sale; no INR gain calculated.",lot['source']))
        transactions.append([sym,lot['plan'],acq,qty,lot['basis_usd'],sold,lot['proceeds_usd'],lot['source']])

    # User's high-value definition is closing-price based (not intraday High):
    # find the highest daily Close/Last while each lot existed in the calendar year.
    for item in fa:
        sym=item['symbol']; start=max(cy_start,item['acquired']); end=min(cy_end,item['sold'] or cy_end)
        candidates=[x for x in price_data.get(sym,[]) if start<=x[0]<=end]
        if candidates:
            peak=max(candidates,key=lambda x:x[1]); pr=rate_for(peak[0])
            item.update(peak_price=peak[1],peak_date=peak[0],peak_rate=pr[1] if pr else None,
                        peak_inr=item['quantity']*peak[1]*pr[1] if pr else None)
        # Reconciliation against imported source calculations: USD cost/proceeds are source data,
        # but no source worksheet calculation values are copied into generated schedules.
        reconciliation.append([sym,item['acquired'],item['source'],"FA closing value",None,item['closing_inr'],None,"Independent close × shares × supplied INR rate"])

    # PDF holdings are statement-date control totals. The acquisition lots are reconstructed
    # from ByStatus and later G&L sales, then cross-checked against these dated position totals.
    for position in pdf_positions:
        dt=position["date"]; sym=position["symbol"]
        reconstructed=sum(x["quantity"] for x in lots if x["symbol"]==sym and x["acquired"]<=dt and (not x["sold"] or x["sold"]>dt))
        diff=round(reconstructed-position["shares"],6)
        reconciliation.append([sym,dt,position["source"],"PDF statement shares",position["shares"],reconstructed,diff,"Reconstructed lot balance: ByStatus candidate lots + G&L sale dates"])
        if abs(diff)>0.001:
            issues.append(Issue("Review","PDF / Holding Reconciliation",f"{sym} share mismatch at {dt}: reconstructed {reconstructed:g}, PDF statement {position['shares']:g}, difference {diff:g}.",position["source"]))

    wb=Workbook(); wb.remove(wb.active)
    navy="17365D"; blue="D9EAF7"; green="E2F0D9"; red="FCE4D6"; white="FFFFFF"
    def add_sheet(name,title,headers,records,subtitle=None,table=True):
        ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
        ws.append([title]); ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=max(1,len(headers)))
        ws["A1"].font=Font(name="Aptos Display",size=16,bold=True,color=white);ws["A1"].fill=PatternFill("solid",fgColor=navy);ws["A1"].alignment=Alignment(vertical="center")
        ws.row_dimensions[1].height=30
        if subtitle:
            ws.append([subtitle]);ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=max(1,len(headers)));ws["A2"].font=Font(italic=True,color="666666",size=10)
        headerrow=3 if subtitle else 2
        ws.append(headers)
        for c in ws[headerrow]: c.font=Font(bold=True,color=white);c.fill=PatternFill("solid",fgColor="4472C4");c.alignment=Alignment(wrap_text=True,vertical="center")
        for record in records: ws.append(list(record))
        ws.freeze_panes=f"A{headerrow+1}";ws.auto_filter.ref=f"A{headerrow}:{get_column_letter(len(headers))}{ws.max_row}"
        if table and records:
            ref=f"A{headerrow}:{get_column_letter(len(headers))}{ws.max_row}"
            t=Table(displayName="T"+re.sub('[^A-Za-z0-9]','',name)[:20],ref=ref);t.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True,showColumnStripes=False);ws.add_table(t)
        for col in range(1,len(headers)+1):
            vals=[str(ws.cell(r,col).value or "") for r in range(headerrow, min(ws.max_row,headerrow+100)+1)]
            ws.column_dimensions[get_column_letter(col)].width=min(42,max(12,max((len(v) for v in vals),default=10)+2))
        for row in ws.iter_rows(min_row=headerrow+1):
            for c in row:
                if isinstance(c.value,(float,int)):c.number_format='#,##0.00;[Red](#,##0.00);-'
        return ws
    add_sheet("Dashboard","FOREIGN ASSETS & INCOME TAX WORKING",["Period / Metric","Value","Basis / Status"],[
        ["Financial year",f"FY {fy_start}-{str(fy_start+1)[-2:]}","User-selected; editable next run"],
        ["Assessment year",f"AY {fy_start+1}-{str(fy_start+2)[-2:]}","FY immediately followed by AY; confirm against applicable notified forms"],
        ["Capital gains / income period",f"{fy_start_date} to {fy_end}","Financial year"],
        ["Schedule FA reporting period",f"{cy_start} to {cy_end}","Calendar year associated with FY start year"],
        ["Assets & liabilities date",str(fy_end),"FY-end date requested"],
        ["Imported G&L sale lots",len(sale_lots),"From selected G&L Expanded workbook(s)"],
        ["Imported ByStatus candidate open lots",len(open_lots),"Reconstructed by acquisition date and checked against dated PDF balances"],
        ["Parsed dated PDF share balances",len(pdf_positions),"Compared with reconstructed holdings in Reconciliation"],
        ["Stocks with market sheets",len(price_data),"Sheet selection is explicit"],
        ["Open review/error items",len(issues),"See Error Report; do not file without review"],
        ["Calculation status","DRAFT — REVIEW REQUIRED","Not legal or tax advice; classification and statutory rates require professional validation"],
    ],"Values independently calculated from selected source sheets. The source calculation tabs are not copied.",False)
    fa_headers=["Symbol","Acquisition Date","Opening Shares (1 Jan)","Acquired Shares","Share Price USD at Acquisition","Price Date Used","Acquisition FX Rate","Acquisition FX Date","Cost of Acquisition USD","Cost of Acquisition INR","Adjusted Cost Basis USD","Sale Date","Shares Sold by 31 Dec","Sale Proceeds USD","Sale FX Rate","Sale FX Date","Total Sale Amount INR","Shares Remaining after Sale","MV Rate USD at 31 Dec","Market Price Date Used","INR Rate at 31 Dec","INR Rate Date Used","Closing Value INR","Sale Date or Closing Date","Share High Value USD (Close/Last basis)","Share High Value Date (Close/Last basis)","Exchange Rate INR at High","Peak Value INR","For AL: Shares at FY-end","For AL: Cost Basis USD","For AL: Cost Basis INR at acquisition FX","Source Reference"]
    fa_rows=[]
    for x in fa:
        fy_qty=x['quantity'] if not x['sold'] or x['sold']>fy_end else 0
        sale_or_close=x['sold'] if x['sold'] and x['sold']<=cy_end else (cy_end if x['closing_qty'] else None)
        fa_rows.append([x['symbol'],x['acquired'],x['opening_qty'],x['quantity'],x['acquisition_price'],x['acquisition_price_date'],x['acquisition_fx'],x['acquisition_fx_date'],x['acquisition_cost_usd'],x['acquisition_cost_inr'],x['cost_usd'],x['sold'],x['sale_shares'],x['sale_proceeds_usd'],x['sale_fx'],x['sale_fx_date'],x['sale_amount_inr'],x['closing_qty'],x['market_price'],x['market_date'],x['rate'],x['rate_date'],x['closing_inr'],sale_or_close,x['peak_price'],x['peak_date'],x['peak_rate'],x['peak_inr'],fy_qty,x['acquisition_cost_usd'] if fy_qty else 0,x['acquisition_cost_inr'] if fy_qty else 0,x['source']])
    add_sheet("FA Valuation","SCHEDULE FA — CALENDAR YEAR HOLDINGS",fa_headers,fa_rows,f"Reporting period {cy_start} to {cy_end}; peak is the highest daily closing price while held (not intraday High). Prices/FX use supplied sheets; PDF statement share totals are cross-matched in Reconciliation.")
    add_sheet("Capital Gains","CAPITAL GAINS — INDEPENDENT INR WORKING",["Symbol","Date Acquired","Date Sold","Quantity","Cost Basis USD","Acquisition FX","FX Date","Cost INR","Proceeds USD","Sale FX","FX Date","Sale INR","Gain / (Loss) INR","Holding Days","Indicative Holding Period","Source Reference"],[[x[k] for k in ["symbol","acquired","sold","quantity","cost_usd","buy_rate","buy_rate_date","cost_inr","proceeds_usd","sale_rate","sale_rate_date","sale_inr","gain","holding_days","classification","source"]] for x in cg],f"Financial year {fy_start_date} to {fy_end}. FX follows the source workbook's preceding-month-end rule; verify it against the applicable statutory conversion rule.")
    add_sheet("Dividend","DIVIDEND INCOME",["Issuer","Payment Date","Gross Dividend FC","Foreign Tax FC","Net Dividend FC","Currency","FX Rate","FX Date","Gross INR","Tax Withheld INR","Source Reference"],[],"No structured dividend input was supplied/mapped. Add dividend source mapping before relying on this empty schedule.")
    add_sheet("Other Income","OTHER FOREIGN INCOME",["Income Type","Date","Gross FC","Tax Withheld FC","Currency","FX Rate","Gross INR","Tax INR","Classification / Review","Source Reference"],[],"No other-income records are automatically inferred from G&L sales. Review all PDF statements and add mapped income records.")
    add_sheet("INR Working","INR CONVERSION AUDIT",["Purpose","Date / Value Date","Reference Date Used","USD/INR","Rate Source","Rate Sheet Row","Method"],[["Capital-gain transaction",x['acquired'],x['buy_rate_date'],x['buy_rate'],f"{Path(rate_path).name} | {rate_sheet}",None,rate_rule] for x in cg]+[["Capital-gain transaction",x['sold'],x['sale_rate_date'],x['sale_rate'],f"{Path(rate_path).name} | {rate_sheet}",None,rate_rule] for x in cg]+[["FA closing valuation",cy_end,x['rate_date'],x['rate'],f"{Path(rate_path).name} | {rate_sheet}",None,"On or before valuation date"] for x in fa if x['rate'] is not None],f"Selected rate workbook {Path(rate_path).name}; selected sheet {rate_sheet}; date column {rate_date_col}, rate column {rate_value_col}.")
    add_sheet("Stock Transactions","CONSOLIDATED STOCK TRANSACTIONS",["Symbol","Plan","Acquisition Date","Quantity","Adjusted Cost Basis FC","Sale Date","Sale Proceeds FC","Source Reference"],transactions,"Imported from selected transaction/G&L worksheets; original rows are traceable.")
    add_sheet("PDF Extraction","PDF TEXT EXTRACTION — REVIEW REQUIRED",["PDF File","Page","Extracted Text","Status"],pdf_rows,"Text extraction only. Scanned pages are flagged for OCR/manual review; no extracted text is silently treated as a verified transaction.")
    add_sheet("Reconciliation","SOURCE / CALCULATION RECONCILIATION",["Symbol","Date","Source Reference","Field","Original Value","Independent Value","Difference","Calculation / Review Note"],reconciliation,"The calculation sheet is not imported as a calculation source; supply it separately for a cell-by-cell formula audit.")
    add_sheet("Tax Summary","TAX SUMMARY — REVIEW BEFORE FILING",["Item","Amount INR","Basis / Limitation"],[["Capital gains (computed from available in-year sales)",sum(x['gain'] or 0 for x in cg),"Excludes rows with missing rates; verify source statement completeness"],["Gross dividend",None,"Not populated—dividend source must be provided"],["Foreign tax credit",None,"Form 67 / Schedule TR reconciliation not calculated without tax/payment evidence"],["Tax liability",None,"Not calculated; tax rates and taxpayer facts require professional review"]],"No tax rate is assumed. Indian tax treatment and statutory conversion methodology must be confirmed for the selected AY.",False)
    add_sheet("Error Report","VALIDATION & ERROR REPORT",["Severity","Area","Issue","Source Reference"],[[x.severity,x.area,x.message,x.source] for x in issues] or [["Info","Validation","No automatic validation issues detected; human review still required.",""]],"Missing values are flagged, never replaced with invented rates or rates/tax assumptions.")
    # Helpful numeric formatting across date / rate tabs and obvious status colors.
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value,(date,datetime)):cell.number_format="dd-mmm-yyyy"
        ws.sheet_properties.pageSetUpPr.fitToPage=True
    Path(output_path).parent.mkdir(parents=True,exist_ok=True);wb.save(output_path);wb.close()
    return {"output":output_path,"lots":len(lots),"capital_gains":len(cg),"fa_rows":len(fa),"issues":len(issues)}
