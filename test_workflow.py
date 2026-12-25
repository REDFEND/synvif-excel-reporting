from pathlib import Path
import hashlib
import json
import os
import sqlite3
from contextlib import closing
import subprocess
import sys
import tempfile
import unittest
import zipfile

ROOT=Path(__file__).resolve().parent
sys.path.insert(0,str(ROOT/".deps"))
from openpyxl import load_workbook
from fixture_builder import create, refresh

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

class Workflow(unittest.TestCase):
    def setUp(self):
        runs=ROOT/"test-runs";runs.mkdir(exist_ok=True)
        self.root=Path(tempfile.mkdtemp(prefix="case-",dir=runs))
        self.fixture=self.root/"inputs"
        self.cfg=create(self.fixture)
        self.out=self.root/"report.xlsx"

    def run_cli(self,*flags,output=None):
        env=dict(os.environ,PYTHONIOENCODING="utf-8",TEMP=str(self.root),TMP=str(self.root),PYTHONDONTWRITEBYTECODE="1")
        return subprocess.run([sys.executable,"-B",str(ROOT/"report.py"),"--config",str(self.cfg),"--output",str(output or self.out),*flags],
           cwd=self.root,env=env,encoding="utf-8",capture_output=True,text=True)

    def good(self, flags=()):
        result=self.run_cli(*flags)
        self.assertEqual(result.returncode,0,result.stdout+result.stderr)
        self.assertTrue(self.out.is_file())
        return load_workbook(self.out,data_only=True)

    def audit(self,wb):
        return dict(wb["Audit"].iter_rows(min_row=2,values_only=True))

    def modify(self,db,sql,params=()):
        with closing(sqlite3.connect(self.fixture/db)) as c, c:c.execute(sql,params)

    def config_change(self,fn):
        v=json.loads(self.cfg.read_text());fn(v);self.cfg.write_text(json.dumps(v),encoding="utf-8")

    def test_baseline_reconciles(self):
        w=self.good()
        a=self.audit(w)
        self.assertEqual(a["net_revenue_cents"],41000)
        self.assertEqual(a["net_cost_cents"],20000)
        self.assertEqual(a["gross_profit_cents"],21000)
        self.assertEqual(a["target_cents"],56000)
        self.assertEqual(a["reconciliation"],"PASS")
        self.assertEqual(sum(r[11] for r in w["Transactions"].iter_rows(min_row=2,values_only=True)),410)
        self.assertEqual(sum(r[13] for r in w["Transactions"].iter_rows(min_row=2,values_only=True)),210)
        w.close()

    def test_cleaning_counts_and_returns(self):
        w=self.good();a=self.audit(w)
        self.assertEqual([a[k] for k in ("source_rows","duplicate_rows","rejected_rows","cancelled_rows","outside_period_rows","included_rows")],[13,1,3,1,1,7])
        r=[v for v in w["Transactions"].iter_rows(min_row=2,values_only=True) if v[0]=="A003"][0]
        self.assertEqual([r[8],r[11],r[12],r[13]],[-1,-50,-30,-20])
        reasons=" ".join(str(x[1]) for x in w["Rejects"].iter_rows(min_row=2,values_only=True))
        self.assertIn("unknown SKU",reasons);self.assertIn("quantity",reasons);self.assertIn("date",reasons);w.close()

    def test_monthly_and_store_totals(self):
        w=self.good()
        rows=list(w["Monthly"].iter_rows(min_row=2,values_only=True))
        self.assertEqual([(r[0],r[1],r[2],r[3],r[4]) for r in rows],[("2026-01",245,136,109,250),("2026-02",50,10,40,170),("2026-03",115,54,61,140)])
        stores={r[0]:r[1] for r in w["Stores"].iter_rows(min_row=2,values_only=True)}
        self.assertEqual(stores,{"LYON":245,"PARIS":165});w.close()

    def test_real_embedded_charts(self):
        w=self.good();self.assertEqual(len(w["Dashboard"]._charts),3);w.close()
        with zipfile.ZipFile(self.out) as z:
            names=z.namelist()
            self.assertEqual(len([s for s in names if s.startswith("xl/charts/chart") and s.endswith(".xml")]),3)
            self.assertTrue(any("drawing" in s for s in names))
            self.assertIn(b"Monthly!",z.read("xl/charts/chart1.xml"))

    def test_refresh_updates_existing_and_chart_ranges(self):
        w=self.good();w.close()
        old=sha(self.out);refresh(self.fixture)
        w=self.good(("--replace",));a=self.audit(w)
        self.assertNotEqual(sha(self.out),old)
        self.assertEqual([a[k] for k in ("included_rows","net_revenue_cents","net_cost_cents","gross_profit_cents","target_cents")],[9,58500,30600,27900,70000])
        self.assertEqual({r[0] for r in w["Categories"].iter_rows(min_row=2,values_only=True)},{"Accessories","Apparel","Footwear"})
        self.assertEqual(len(w["Dashboard"]._charts),3);w.close()
        with zipfile.ZipFile(self.out) as z:self.assertIn(b"Footwear",z.read("xl/charts/chart3.xml"))

    def test_inputs_stay_byte_identical(self):
        inputs=[self.fixture/"orders.sqlite",self.fixture/"master.sqlite",self.cfg]
        before={p:sha(p) for p in inputs};w=self.good();w.close()
        self.assertEqual({p:sha(p) for p in inputs},before)
        self.assertEqual(sorted(p.name for p in self.fixture.iterdir()),["config.json","master.sqlite","orders.sqlite"])

    def test_conflicting_order_key_fatal_previous_preserved(self):
        w=self.good();w.close();h=sha(self.out)
        self.modify("orders.sqlite","INSERT INTO sales_lines VALUES('A001',1,'2026-01-03','PARIS','P1',2,9999,'COMPLETED')")
        r=self.run_cli("--replace");self.assertNotEqual(r.returncode,0);self.assertEqual(sha(self.out),h)
        self.assertIn("conflicting order key",r.stdout+r.stderr)

    def test_master_key_duplicate_fails(self):
        self.modify("master.sqlite","INSERT INTO item_master VALUES(' p1 ','Other',5000)")
        r=self.run_cli();self.assertNotEqual(r.returncode,0);self.assertFalse(self.out.exists());self.assertIn("duplicate product",r.stdout+r.stderr)

    def test_missing_database_no_creation(self):
        self.config_change(lambda v:v.update(order_db="missing.sqlite"))
        r=self.run_cli();self.assertNotEqual(r.returncode,0);self.assertFalse((self.fixture/"missing.sqlite").exists());self.assertFalse(self.out.exists())

    def test_missing_column_fails(self):
        self.config_change(lambda v:v["tables"]["orders"]["columns"].update(quantity="not_present"))
        r=self.run_cli();self.assertNotEqual(r.returncode,0);self.assertFalse(self.out.exists());self.assertIn("missing column",r.stdout+r.stderr)

    def test_invalid_identifier_fails(self):
        self.config_change(lambda v:v["tables"]["orders"].update(table="sales_lines;drop table sales_lines"))
        r=self.run_cli();self.assertNotEqual(r.returncode,0);self.assertFalse(self.out.exists());self.assertIn("identifier",r.stdout+r.stderr)

    def test_foreign_output_never_overwritten(self):
        self.out.write_bytes(b"untouchable")
        r=self.run_cli("--replace");self.assertNotEqual(r.returncode,0);self.assertEqual(self.out.read_bytes(),b"untouchable")

    def test_replace_requires_flag(self):
        w=self.good();w.close();h=sha(self.out)
        self.assertNotEqual(self.run_cli().returncode,0);self.assertEqual(sha(self.out),h)

    def test_formula_text_escaped(self):
        self.modify("master.sqlite","UPDATE item_master SET grouping='=2+2' WHERE product='P2'")
        w=self.good();cell=next(c[0] for c in w["Categories"].iter_rows(min_row=2) if c[0].value=="=2+2")
        self.assertEqual(cell.data_type,"s");w.close()

    def test_missing_target_is_blank_not_zero(self):
        self.modify("master.sqlite","DELETE FROM branch_goals WHERE period_month='2026-02' AND branch='PARIS'")
        w=self.good();a=self.audit(w)
        self.assertEqual(a["missing_target_cells"],1);self.assertIsNone(a["target_cents"])
        row=list(w["Monthly"].iter_rows(min_row=2,values_only=True))[1]
        self.assertIsNone(row[4]);self.assertIsNone(row[5]);self.assertIsNone(row[6]);w.close()

    def test_zero_sales_with_targets(self):
        self.modify("orders.sqlite","DELETE FROM sales_lines")
        w=self.good();a=self.audit(w);self.assertEqual(a["included_rows"],0);self.assertEqual(a["net_revenue_cents"],0)
        self.assertEqual(len(w["Dashboard"]._charts),3);w.close()

    def test_invalid_period_fails(self):
        self.config_change(lambda v:v["period"].update(start="2026-01-15"))
        r=self.run_cli();self.assertNotEqual(r.returncode,0);self.assertFalse(self.out.exists())

    def test_mapping_changes_without_python_edit(self):
        self.modify("orders.sqlite","ALTER TABLE sales_lines RENAME TO new_feed")
        self.modify("orders.sqlite","ALTER TABLE new_feed RENAME COLUMN units TO item_count")
        def update(v):
            v["tables"]["orders"]["table"]="new_feed";v["tables"]["orders"]["columns"]["quantity"]="item_count"
        self.config_change(update)
        w=self.good();self.assertEqual(self.audit(w)["net_revenue_cents"],41000);w.close()

if __name__=="__main__":
    unittest.main(verbosity=2)
