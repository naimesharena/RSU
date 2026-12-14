import tempfile
import unittest
import json
from datetime import datetime
from io import BytesIO
from unittest.mock import patch
from pathlib import Path
from openpyxl import Workbook, load_workbook
from app.core import (make_output, _extract_pdf_stock_positions, _extract_pdf_cash_events,
                      read_holding_files, load_repository_rates, lookup_repository_rate,
                      fetch_live_feed_data, stooq_symbol, market_date_window, fetch_stooq_series,
                      fetch_yahoo_series, fetch_market_series, yahoo_symbol)

class CoreTests(unittest.TestCase):
    def test_live_feed_fetch_is_on_demand_and_memory_only(self):
        class Response:
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def read(self,limit):return b"remote-feed-fixture"
        with patch("app.core.urlopen",return_value=Response()) as fetch:
            blobs,issues=fetch_live_feed_data()
            self.assertFalse(issues)
            # Stock history is API-only now (Stooq), not fetched from the GitHub feed.
            self.assertNotIn("data/stock-history/US_Stock_History.xlsx",blobs)
            self.assertIn("data/SBI-TT-rate/USD.xlsx",blobs)
            self.assertIn("data/RBI-reference-rate/USD.xlsx",blobs)
            self.assertEqual(len(blobs),2)
            self.assertNotIn("final Calculation sheet-2025-26- DEEPAK.xlsx",blobs)
            self.assertTrue(all(isinstance(value,bytes) for value in blobs.values()))
            urls=[call.args[0].full_url for call in fetch.call_args_list]
            self.assertEqual(fetch.call_count,2)
            # Exchange rates come from the pinned exchange-rate repo/commit/path.
            self.assertTrue(all("naimesharena/exchange-rate" in u for u in urls))
            self.assertTrue(all("064b008b4df45d221279359a601d4c34e2fa116a" in u for u in urls))
            self.assertTrue(all("exchange%20rate/data/" in u for u in urls))
            self.assertTrue(any("SBI-TT-rate/USD.xlsx" in u for u in urls))
            self.assertTrue(any("RBI-reference-rate/USD.xlsx" in u for u in urls))

            rates_only,issues=fetch_live_feed_data(include_stock=False)
            self.assertFalse(issues)
            self.assertNotIn("data/stock-history/US_Stock_History.xlsx",rates_only)
            self.assertIn("data/SBI-TT-rate/USD.xlsx",rates_only)
            self.assertIn("data/RBI-reference-rate/USD.xlsx",rates_only)
            self.assertEqual(len(rates_only),2)
            self.assertEqual(fetch.call_count,4) # no persistent cache; fetch only when requested

            # Backward-compat: include_stock=True is a no-op (stock is API-only).
            compat,issues=fetch_live_feed_data(include_stock=True)
            self.assertFalse(issues)
            self.assertNotIn("data/stock-history/US_Stock_History.xlsx",compat)
            self.assertEqual(fetch.call_count,6)

    def test_stooq_symbol_mapping(self):
        self.assertEqual(stooq_symbol("QCOM"), "qcom.us")
        self.assertEqual(stooq_symbol("AMD"), "amd.us")
        self.assertEqual(stooq_symbol("BRK.B"), "brk-b.us")
        self.assertEqual(stooq_symbol("qcom.us"), "qcom.us")
        self.assertEqual(stooq_symbol("vod.uk"), "vod.uk")

    def test_market_date_window_uses_min_acq_and_max_reporting_dates(self):
        lots=[
            {"symbol":"ACME","acquired":datetime(2024,1,15).date(),"sold":datetime(2025,8,15).date()},
            {"symbol":"ACME","acquired":datetime(2024,6,1).date(),"sold":None},
            {"symbol":"OTHER","acquired":datetime(2020,1,1).date(),"sold":None},
        ]
        window=market_date_window(lots, "ACME", datetime(2025,12,31).date(), datetime(2026,3,31).date())
        self.assertIsNotNone(window)
        start,end=window
        # start = earliest ACME acquisition minus buffer
        self.assertEqual(start, datetime(2024,1,5).date())  # 2024-01-15 minus 10 days
        # end covers fy_end (2026-03-31) which is later than sale/cy_end, plus buffer
        self.assertEqual(end, datetime(2026,4,5).date())  # 2026-03-31 plus 5 days
        self.assertIsNone(market_date_window(lots, "MISSING", datetime(2025,12,31).date(), datetime(2026,3,31).date()))

    def test_fetch_stooq_series_parses_csv_and_uses_date_range(self):
        csv_text="Date,Open,High,Low,Close,Volume\n2024-01-15,39,45,38,40,100\n2025-01-02,49,55,48,50,100\n2025-12-31,59,65,58,60,100\n"
        class Response:
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def read(self,limit):return csv_text.encode()
        with patch("app.core.urlopen",return_value=Response()) as fetch:
            series,issue=fetch_stooq_series("QCOM", datetime(2024,1,5).date(), datetime(2026,4,5).date())
            self.assertIsNone(issue)
            self.assertEqual(len(series),3)
            self.assertEqual(series[0][0].isoformat(),"2024-01-15")
            self.assertEqual(series[0][1],40.0)
            self.assertEqual(series[0][2],45.0)  # High
            self.assertEqual(series[-1][1],60.0)
            url=fetch.call_args.args[0].full_url
            self.assertIn("stooq.com/q/d/l/", url)
            self.assertIn("s=qcom.us", url)
            self.assertIn("d1=20240105", url)
            self.assertIn("d2=20260405", url)
            self.assertIn("i=d", url)

    def test_fetch_stooq_series_handles_no_data(self):
        class Response:
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def read(self,limit):return b"No data"
        with patch("app.core.urlopen",return_value=Response()):
            series,issue=fetch_stooq_series("BADTICKER", datetime(2024,1,1).date(), datetime(2024,12,31).date())
            self.assertEqual(series,[])
            self.assertIsNotNone(issue)
            self.assertIn("No Stooq data", issue.message)

    def test_fetch_stooq_series_rejects_html_page(self):
        class Response:
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def read(self,limit):return b"<!DOCTYPE html><html><body>limit</body></html>"
        with patch("app.core.urlopen",return_value=Response()):
            series,issue=fetch_stooq_series("QCOM", datetime(2024,1,1).date(), datetime(2024,12,31).date())
            self.assertEqual(series,[])
            self.assertIsNotNone(issue)
            self.assertIn("HTML page", issue.message)

    def test_fetch_stooq_series_reports_fetch_error(self):
        with patch("app.core.urlopen",side_effect=RuntimeError("boom")):
            series,issue=fetch_stooq_series("QCOM", datetime(2024,1,1).date(), datetime(2024,12,31).date())
            self.assertEqual(series,[])
            self.assertIsNotNone(issue)
            self.assertEqual(issue.severity, "Error")
            self.assertIn("boom", issue.message)

    def test_fetch_yahoo_series_parses_chart_json(self):
        # 2024-01-15 00:00:00 UTC and 2025-01-01 00:00:00 UTC
        payload={
            "chart":{"result":[{"timestamp":[1705276800,1735689600],
                                 "indicators":{"quote":[{"close":[150.0,180.0],"high":[155.0,185.0],"open":[1,1],"low":[1,1],"volume":[1,1]}]}}],"error":None}
        }
        class Response:
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def read(self,limit):return json.dumps(payload).encode()
        with patch("app.core.urlopen",return_value=Response()) as fetch:
            series,issue=fetch_yahoo_series("AMD", datetime(2024,1,5).date(), datetime(2025,12,31).date())
            self.assertIsNone(issue)
            self.assertEqual(len(series),2)
            self.assertEqual(series[0][0].isoformat(),"2024-01-15")
            self.assertEqual(series[0][1],150.0)
            self.assertEqual(series[0][2],155.0)
            self.assertEqual(series[1][0].isoformat(),"2025-01-01")
            self.assertEqual(series[1][1],180.0)
            url=fetch.call_args.args[0].full_url
            self.assertIn("query1.finance.yahoo.com/v8/finance/chart/AMD", url)
            self.assertIn("interval=1d", url)
            self.assertIn("period1=", url)
            self.assertIn("period2=", url)

    def test_fetch_market_series_falls_back_to_yahoo_when_stooq_blocked(self):
        yahoo_payload={
            "chart":{"result":[{"timestamp":[1705276800],
                                 "indicators":{"quote":[{"close":[150.0],"high":[155.0],"open":[1],"low":[1],"volume":[1]}]}}],"error":None}
        }
        class Response:
            def __init__(self, payload): self.payload=payload
            def __enter__(self):return self
            def __exit__(self,*args):pass
            def read(self,limit):return self.payload
        def fake_urlopen(request, timeout=20):
            url=request.full_url
            if "stooq.com" in url:
                return Response(b"<!DOCTYPE html><html>blocked</html>")
            if "yahoo.com" in url:
                return Response(json.dumps(yahoo_payload).encode())
            raise RuntimeError("unexpected url: "+url)
        with patch("app.core.urlopen",side_effect=fake_urlopen):
            series,source,issues=fetch_market_series("AMD", datetime(2024,1,5).date(), datetime(2025,12,31).date())
            self.assertEqual(len(series),1)
            self.assertEqual(series[0][1],150.0)
            self.assertIn("Yahoo", source)
            # Stooq failure should be recorded as info (fallback succeeded).
            self.assertTrue(any(i.severity=="Info" and "Yahoo Finance instead" in i.message for i in issues))

    def test_repo_rate_priority_and_rbi_fallback(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);sbi_dir=root/"SBI-TT-rate";rbi_dir=root/"RBI-reference-rate"
            sbi_dir.mkdir();rbi_dir.mkdir()
            wb=Workbook();ws=wb.active;ws.title="USD"
            ws.append(["DATE","CARD TIME","TT BUY","TT SELL"])
            ws.append([datetime(2025,7,30),"15:00",88,89])
            wb.save(sbi_dir/"USD.xlsx")
            wb=Workbook();ws=wb.active;ws.title="USD"
            ws.append(["DATE","RBI REFERENCE RATE","UNIT (FC)","RATE PER 1 FC"])
            ws.append([datetime(2025,7,31),95,1,95])
            wb.save(rbi_dir/"USD.xlsx")
            sbi,rbi,issues=load_repository_rates(root,"USD")
            self.assertFalse(any(i.area=="SBI TT Feed" and i.severity=="Error" for i in issues))
            point,source=lookup_repository_rate(sbi,rbi,datetime(2025,7,31).date())
            self.assertEqual(point[0].isoformat(),"2025-07-30")
            self.assertEqual(point[1],88)
            self.assertEqual(source,"SBI TT BUY") # do not silently substitute same-day RBI mid-rate
            point,source=lookup_repository_rate([],rbi,datetime(2025,7,31).date())
            self.assertEqual(point[1],95)
            self.assertEqual(source,"RBI reference fallback")

    def test_repository_uses_separate_usd_sbi_and_rbi_workbooks_only(self):
        def workbook_bytes(sheet_name, rows):
            wb=Workbook();ws=wb.active;ws.title=sheet_name
            for row in rows:ws.append(row)
            stream=BytesIO();wb.save(stream);return stream.getvalue()
        feed_files={
            "data/SBI-TT-rate/USD.xlsx":workbook_bytes("USD",[
                ["DATE","CARD TIME","TT BUY"],[datetime(2025,1,31),"15:00",82]]),
            "data/RBI-reference-rate/USD.xlsx":workbook_bytes("USD",[
                ["DATE","RATE PER 1 FC"],[datetime(2025,1,1),79],[datetime(2025,1,31),99]]),
            # Even if present, the old calculation workbook must not be consulted.
            "final Calculation sheet-2025-26- DEEPAK.xlsx":workbook_bytes("exchangerate",[
                ["DATE","TT BUY"],[datetime(2025,1,1),500]]),
        }
        sbi,rbi,issues=load_repository_rates(None,"USD",feed_files=feed_files)
        self.assertFalse(issues)
        before_sbi,source=lookup_repository_rate(sbi,rbi,datetime(2025,1,1).date())
        self.assertEqual(before_sbi[1],79)
        self.assertEqual(source,"RBI reference fallback")
        self.assertIn("data/RBI-reference-rate/USD.xlsx",before_sbi[3])
        after_sbi,source=lookup_repository_rate(sbi,rbi,datetime(2025,2,1).date())
        self.assertEqual(after_sbi[1],82)
        self.assertEqual(source,"SBI TT BUY")
        self.assertIn("data/SBI-TT-rate/USD.xlsx",after_sbi[3])
        self.assertNotIn("exchangerate",after_sbi[3])

    def test_optional_sources_still_generate_review_workbook(self):
        with tempfile.TemporaryDirectory() as d:
            out=Path(d)/"draft.xlsx"
            result=make_output(fy_start=2025,output_path=str(out))
            self.assertTrue(out.exists())
            self.assertEqual(result["lots"],0)
            wb=load_workbook(out,data_only=True)
            self.assertEqual(len(wb.sheetnames),11)
            report=" ".join(str(c.value) for row in wb["Error Report"].iter_rows() for c in row if c.value)
            self.assertIn("No G&L sale workbook supplied",report)
            self.assertIn("No PDF statements supplied",report)
            self.assertIsNone(wb["Tax Summary"]["B4"].value) # no G&L source is not a zero gain result
            self.assertIsNone(wb["Tax Summary"]["B5"].value) # no PDF input is not a zero-income result
            wb.close()

    def test_make_output_fetches_stooq_only_for_required_date_window(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d)
            gl=Workbook();s=gl.active;s.title="G&L_Expanded"
            s.append(["Record Type","Symbol","Plan Type","Quantity","Date Acquired","Adjusted Cost Basis","Date Sold","Total Proceeds"])
            s.append(["Sell","ACME","ESPP",2,"01/15/2024",100,"08/15/2025",160]);gl.save(d/"gl.xlsx")
            fx=Workbook();r=fx.active;r.title="Rates";r.append(["Date","TT BUY"])
            r.append([datetime(2023,12,31),78]);r.append([datetime(2024,12,31),80]);r.append([datetime(2025,7,31),82]);r.append([datetime(2025,12,31),85]);fx.save(d/"rates.xlsx")

            csv_text=("Date,Open,High,Low,Close,Volume\n"
                      "2024-01-15,39,45,38,40,100\n"
                      "2025-01-02,49,55,48,50,100\n"
                      "2025-12-31,59,65,58,60,100\n")
            class Response:
                def __enter__(self):return self
                def __exit__(self,*args):pass
                def read(self,limit):return csv_text.encode()
            with patch("app.core.urlopen",return_value=Response()) as fetch:
                result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],market_path=None,
                                   market_sheets={},rate_path=str(d/"rates.xlsx"),rate_sheet="Rates",
                                   rate_date_col=1,rate_value_col=2,pdf_paths=[],output_path=str(d/"output.xlsx"))
            self.assertEqual(result["capital_gains"],1)
            self.assertEqual(fetch.call_count,1)  # only Stooq (rates are manual); no stock workbook fetch
            url=fetch.call_args.args[0].full_url
            self.assertIn("stooq.com/q/d/l/", url)
            self.assertIn("s=acme.us", url)
            self.assertIn("d1=20240105", url)  # earliest acq 2024-01-15 minus 10-day buffer
            self.assertIn("d2=20260405", url)  # fy_end 2026-03-31 plus 5-day buffer
            self.assertIn("i=d", url)

            out=load_workbook(d/"output.xlsx",data_only=True)
            self.assertEqual(out["Capital Gains"]["M4"].value,160*82-100*78)
            self.assertEqual(out["FA Valuation"]["A4"].value,"ACME")
            self.assertEqual(out["FA Valuation"]["J4"].value,6240) # acquisition close × shares × prior month-end FX
            self.assertEqual(out["FA Valuation"]["Q4"].value,13120) # sale proceeds × prior month-end FX
            self.assertEqual(out["FA Valuation"]["W4"].value,0) # sold before calendar year-end
            self.assertEqual(out["FA Valuation"]["Y4"].value,50) # highest closing price, not intraday high
            self.assertEqual(out["FA Valuation"]["AA4"].value,80) # preceding-month-end FX for the peak date
            err_rows=list(out["Error Report"].iter_rows(min_row=2, values_only=True))
            err_texts=[str(r[2]) for r in err_rows if r and r[2]]
            self.assertFalse(any("No price-history worksheet" in t for t in err_texts))
            self.assertFalse(any("Could not fetch Stooq" in t for t in err_texts))
            self.assertFalse(any("No Stooq data" in t for t in err_texts))
            out.close()

    def test_make_output_does_not_crash_when_stooq_has_no_data(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d)
            gl=Workbook();s=gl.active;s.title="G&L_Expanded"
            s.append(["Record Type","Symbol","Plan Type","Quantity","Date Acquired","Adjusted Cost Basis","Date Sold","Total Proceeds"])
            s.append(["Sell","ACME","ESPP",2,"01/15/2024",100,"08/15/2025",160]);gl.save(d/"gl.xlsx")
            fx=Workbook();r=fx.active;r.title="Rates";r.append(["Date","TT BUY"])
            r.append([datetime(2023,12,31),78]);r.append([datetime(2024,12,31),80]);r.append([datetime(2025,7,31),82]);r.append([datetime(2025,12,31),85]);fx.save(d/"rates.xlsx")
            class Response:
                def __enter__(self):return self
                def __exit__(self,*args):pass
                def read(self,limit):return b"No data"
            with patch("app.core.urlopen",return_value=Response()):
                result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],market_path=None,
                                   market_sheets={},rate_path=str(d/"rates.xlsx"),rate_sheet="Rates",
                                   rate_date_col=1,rate_value_col=2,pdf_paths=[],output_path=str(d/"output.xlsx"))
            out=load_workbook(d/"output.xlsx",data_only=True)
            # Workbook is still produced; missing prices are reported, not crashed.
            self.assertIsNone(out["FA Valuation"]["Y4"].value)  # peak price blank
            self.assertIsNone(out["FA Valuation"]["AA4"].value) # peak rate blank
            err_rows=list(out["Error Report"].iter_rows(min_row=2, values_only=True))
            err_texts=[str(r[2]) for r in err_rows if r and r[2]]
            self.assertTrue(any("No Stooq data" in t or "Stooq" in t for t in err_texts))
            out.close()

    def test_pdf_positions_parse_statement_date_and_share_total(self):
        text=("CLIENT STATEMENT For the Period November 1- December31, 2025 Page 8 of 10\\n"
              "Security Description Quantity Share Price Total Cost Market Value Gain/(Loss)\\n"
              "QUALCOMM INC (QCOM) 152.000 $171.050 $19,207.65 $25,999.60 $6,791.95")
        position=_extract_pdf_stock_positions(text,"statement.pdf",8)
        self.assertEqual(len(position),1)
        self.assertEqual(position[0]["symbol"],"QCOM")
        self.assertEqual(position[0]["date"].isoformat(),"2025-12-31")
        self.assertEqual(position[0]["shares"],152)

    def test_pdf_activity_extracts_dividend_withholding_and_interest(self):
        text="""CLIENT STATEMENT For the Period January 1- March31, 2025 Page 7 of 8
CASH FLOW ACTIVITY BY DATE
Activity Settlement
Date Date Activity Type Description Comments Quantity Price Credits/(Debits)
1/31 Interest Income MORGAN STANLEY BANK N.A. (Period 01/01-01/31) $0.01
3/27 Qualified Dividend QUALCOMM INC 129.20
3/27 Tax Withholding QUALCOMM INC (32.30)
NET CREDITS/(DEBITS) $96.92"""
        events=_extract_pdf_cash_events(text,"statement.pdf",7,["QCOM"])
        self.assertEqual([e["kind"] for e in events],["interest","dividend","withholding"])
        self.assertEqual([e["amount"] for e in events],[0.01,129.20,-32.30])
        self.assertTrue(all(e["date"].year==2025 for e in events))
        self.assertEqual(events[1]["symbol"],"QCOM")

    def test_by_status_sellable_lot_import(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d);wb=Workbook();ws=wb.active;ws.title="Sellable"
            ws.append(["Record Type","Symbol","Plan Type","Date Acquired","Sellable Qty."])
            ws.append(["Grant","ACME","Rest. Stock","15-AUG-2024",12])
            ws.append(["Overall Total",None,None,None,None]);wb.save(d/"holding.xlsx")
            records,issues=read_holding_files([str(d/"holding.xlsx")])
            self.assertEqual(issues,[])
            self.assertEqual(len(records),1)
            self.assertEqual(records[0]["symbol"],"ACME")
            self.assertEqual(records[0]["quantity"],12)
            self.assertEqual(records[0]["acquired"].isoformat(),"2024-08-15")

    def test_year_windows_and_independent_output_tabs(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d)
            gl=Workbook();s=gl.active;s.title="G&L_Expanded"
            s.append(["Record Type","Symbol","Plan Type","Quantity","Date Acquired","Adjusted Cost Basis","Date Sold","Total Proceeds"])
            s.append(["Sell","ACME","ESPP",2,"01/15/2024",100,"08/15/2025",160]);gl.save(d/"gl.xlsx")
            market=Workbook();m=market.active;m.title="ACME";m.append(["Date","Close/Last","Volume","Open","High","Low"])
            m.append([datetime(2024,1,15),40,100,39,45,38]);m.append([datetime(2025,1,2),50,100,49,55,48]);m.append([datetime(2025,12,31),60,100,59,65,58]);market.save(d/"market.xlsx")
            fx=Workbook();r=fx.active;r.title="Rates";r.append(["Date","TT BUY"])
            r.append([datetime(2023,12,31),78]);r.append([datetime(2024,12,31),80]);r.append([datetime(2025,7,31),82]);r.append([datetime(2025,12,31),85]);fx.save(d/"rates.xlsx")
            result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],market_path=str(d/"market.xlsx"),market_sheets={"ACME":"ACME"},rate_path=str(d/"rates.xlsx"),rate_sheet="Rates",rate_date_col=1,rate_value_col=2,pdf_paths=[],output_path=str(d/"output.xlsx"))
            self.assertEqual(result["capital_gains"],1)
            out=load_workbook(d/"output.xlsx",data_only=True)
            self.assertEqual(out.sheetnames,["Dashboard","FA Valuation","Capital Gains","Dividend","Other Income","INR Working","Stock Transactions","PDF Extraction","Reconciliation","Tax Summary","Error Report"])
            self.assertEqual(out["Dashboard"]["B5"].value,"AY 2026-27")
            self.assertEqual(out["Capital Gains"]["M4"].value,160*82-100*78)
            self.assertEqual(out["FA Valuation"]["A4"].value,"ACME")
            self.assertEqual(out["FA Valuation"]["J4"].value,6240) # acquisition close × shares × prior month-end FX
            self.assertEqual(out["FA Valuation"]["Q4"].value,13120) # sale proceeds × prior month-end FX
            self.assertEqual(out["FA Valuation"]["W4"].value,0) # sold before calendar year-end
            self.assertEqual(out["FA Valuation"]["Y4"].value,50) # highest closing price, not intraday high
            self.assertEqual(out["FA Valuation"]["AA4"].value,80) # preceding-month-end FX for the peak date
            out.close()

if __name__=="__main__":unittest.main()
