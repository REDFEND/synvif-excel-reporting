"""Check visible KPIs against the synthetic demo contract, including failed refresh."""
import hashlib, subprocess, sys, tempfile
from pathlib import Path
from openpyxl import load_workbook
from fixture_builder import create, refresh

root = Path(__file__).resolve().parent
with tempfile.TemporaryDirectory() as tmp:
    inputs = Path(tmp)/"inputs"
    cfg = create(inputs)
    out = Path(tmp)/"report.xlsx"
    def run(*flags):
        return subprocess.run([sys.executable,"-B",str(root/"report.py"),"--config",str(cfg),
                               "--output",str(out),*flags], cwd=tmp, timeout=90).returncode
    def verify(revenue, profit, target):
        book = load_workbook(out,data_only=True,read_only=True)
        try:
            sheet = book["Dashboard"]
            for label, amount in [("NET REVENUE",revenue),("GROSS PROFIT",profit),
                                  ("GROSS MARGIN",profit/revenue),("TARGET VARIANCE",revenue-target)]:
                cell, = [c for row in sheet for c in row if c.value==label]
                actual = sheet.cell(cell.row+1,cell.column).value
                print(label,actual,"expected",amount,flush=True)
                if not isinstance(actual,(float,int)) or abs(actual-amount)>0.000001:
                    raise ValueError(f"{label} mismatch")
        finally:
            book.close()
    if run():
        raise RuntimeError("initial creation failed")
    verify(410,210,560)
    refresh(inputs)
    if run("--replace"):
        raise RuntimeError("refresh failed")
    verify(585,279,700)
    before = hashlib.sha256(out.read_bytes()).hexdigest()
    (inputs/"orders.sqlite").unlink()
    if run("--replace")==0 or hashlib.sha256(out.read_bytes()).hexdigest()!=before:
        raise RuntimeError("missing source accepted or previous report changed")
    print("PASS visible KPIs and previous file preserved",before)
