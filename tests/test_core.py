import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from app.core import make_output

class CoreTests(unittest.TestCase):
    def test_year_windows_and_independent_output_tabs(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d)
            gl=Workbook();s=gl.active;s.title="G&L_Expanded"
            s.append(["Record Type","Symbol","Plan Type","Quantity","Date Acquired","Adjusted Cost Basis","Date Sold","Total Proceeds"])
            s.append(["Sell","ACME","ESPP",2,"01/15/2024",100,"08/15/2025",160]);gl.save(d/"gl.xlsx")
            market=Workbook();m=market.active;m.title="ACME";m.append(["Date","Close/Last","Volume","Open","High","Low"])
            m.append([datetime(2025,1,2),50,100,49,55,48]);m.append([datetime(2025,12,31),60,100,59,65,58]);market.save(d/"market.xlsx")
            fx=Workbook();r=fx.active;r.title="Rates";r.append(["Date","TT BUY"])
            r.append([datetime(2023,12,31),78]);r.append([datetime(2024,12,31),80]);r.append([datetime(2025,7,31),82]);r.append([datetime(2025,12,31),85]);fx.save(d/"rates.xlsx")
            result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],market_path=str(d/"market.xlsx"),market_sheets={"ACME":"ACME"},rate_path=str(d/"rates.xlsx"),rate_sheet="Rates",rate_date_col=1,rate_value_col=2,pdf_paths=[],output_path=str(d/"output.xlsx"))
            self.assertEqual(result["capital_gains"],1)
            out=load_workbook(d/"output.xlsx",data_only=True)
            self.assertEqual(out.sheetnames,["Dashboard","FA Valuation","Capital Gains","Dividend","Other Income","INR Working","Stock Transactions","PDF Extraction","Reconciliation","Tax Summary","Error Report"])
            self.assertEqual(out["Dashboard"]["B5"].value,"AY 2026-27")
            self.assertEqual(out["Capital Gains"]["M4"].value,160*82-100*78)
            self.assertEqual(out["FA Valuation"]["A4"].value,"ACME")
            self.assertEqual(out["FA Valuation"]["U4"].value,0) # sold before calendar year-end
            self.assertEqual(out["FA Valuation"]["W4"].value,55)
            out.close()

if __name__=="__main__":unittest.main()
