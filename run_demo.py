"""Reproducible baseline -> two-DB refresh -> failed refresh. Synthetic inputs only."""
from pathlib import Path
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

ROOT=Path(__file__).resolve().parent
if (ROOT/".deps").is_dir():sys.path.insert(0,str(ROOT/".deps"))
from openpyxl import load_workbook
from fixture_builder import create,refresh

def sha(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()

def inspect(path):
    w=load_workbook(path,data_only=True)
    try:
        audit=dict(w["Audit"].iter_rows(min_row=2,values_only=True))
        monthly=[list(r[:5]) for r in w["Monthly"].iter_rows(min_row=2,values_only=True)]
        categories=[list(r[:4]) for r in w["Categories"].iter_rows(min_row=2,values_only=True)]
        assert len(w["Dashboard"]._charts)==3
    finally:w.close()
    with zipfile.ZipFile(path) as z:
        ns={"c":"http://schemas.openxmlformats.org/drawingml/2006/chart"}
        root=ET.fromstring(z.read("xl/charts/chart1.xml"))
        caches=[]
        for series in root.findall(".//c:ser",ns):
            vals=[float(v.text) for v in series.findall("c:val/c:numRef/c:numCache/c:pt/c:v",ns)]
            formula=series.find("c:val/c:numRef/c:f",ns).text
            caches.append({"values":vals,"range":formula})
        return {"sha256":sha(path),"size_bytes":path.stat().st_size,"audit":audit,
                "monthly":monthly,"categories":categories,"monthly_chart_series":caches,
                "native_charts":len([n for n in z.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")])}

def main():
    runs=ROOT/"demo-runs";runs.mkdir(exist_ok=True)
    run=Path(tempfile.mkdtemp(prefix="demo-",dir=runs))
    assert run.is_relative_to(runs)
    inputs=run/"inputs";cfg=create(inputs)
    active=run/"report.xlsx"
    env=dict(os.environ,PYTHONIOENCODING="utf-8",PYTHONDONTWRITEBYTECODE="1",TEMP=str(run),TMP=str(run))
    def hashes():
        return {p.name:sha(p) for p in (inputs/"orders.sqlite",inputs/"master.sqlite",cfg)}
    transcript=[]
    def invoke(label,config=cfg,replace=False,expected=0):
        before=hashes()
        args=[sys.executable,"-B",str(ROOT/"report.py"),"--config",str(config),"--output",str(active),"--log",str(run/(label+".log"))]
        if replace:args.append("--replace")
        result=subprocess.run(args,cwd=run,env=env,capture_output=True,encoding="utf-8",text=True)
        transcript.extend(["$ "+subprocess.list2cmdline(args),result.stdout,result.stderr,f"exit={result.returncode}"])
        assert result.returncode==expected,(result.stdout,result.stderr)
        assert before==hashes(),"input changed during report"
    original=hashes()
    invoke("01-baseline")
    baseline=run/"baseline.xlsx";shutil.copy2(active,baseline)
    shutil.copytree(inputs,run/"sample-baseline")
    b=inspect(baseline)
    assert [b["audit"][k] for k in ("source_rows","included_rows","net_revenue_cents","net_cost_cents","gross_profit_cents","target_cents")]==[13,7,41000,20000,21000,56000]
    assert b["monthly"]==[["2026-01",245,136,109,250],["2026-02",50,10,40,170],["2026-03",115,54,61,140]]
    assert [c["values"] for c in b["monthly_chart_series"]]==[[245,50,115],[250,170,140]]
    refresh(inputs)
    changed=hashes()
    assert original["orders.sqlite"]!=changed["orders.sqlite"] and original["master.sqlite"]!=changed["master.sqlite"]
    assert original["config.json"]==changed["config.json"]
    invoke("02-refresh",replace=True)
    refreshed=run/"refreshed.xlsx";shutil.copy2(active,refreshed)
    shutil.copytree(inputs,run/"sample-refreshed")
    r=inspect(refreshed)
    assert [r["audit"][k] for k in ("source_rows","included_rows","net_revenue_cents","net_cost_cents","gross_profit_cents","target_cents")]==[15,9,58500,30600,27900,70000]
    assert r["monthly"]==[["2026-01",245,140,105,250],["2026-02",50,8,42,170],["2026-03",290,158,132,280]]
    assert [c["values"] for c in r["monthly_chart_series"]]==[[245,50,290],[250,170,280]]
    assert r["categories"]==[["Accessories",150,60,90],["Apparel",370,206,164],["Footwear",65,40,25]]
    # Deliberately break a mapping. The old workbook must survive unchanged.
    bad=json.loads(cfg.read_text(encoding="utf-8"));bad["tables"]["orders"]["columns"]["quantity"]="missing_column"
    bad_cfg=inputs/"bad-config.json";bad_cfg.write_text(json.dumps(bad),encoding="utf-8")
    keep=sha(active);invoke("03-failed-refresh",config=bad_cfg,replace=True,expected=1);assert sha(active)==keep
    evidence={"run_folder":str(run),"baseline_input_hashes":original,"refreshed_input_hashes":changed,"baseline":b,"refreshed":r,"input_readonly_verified":True,"failure_kept_previous_sha256":keep,"failure_preserved_previous":True}
    (run/"demo-results.json").write_text(json.dumps(evidence,indent=2,ensure_ascii=False),encoding="utf-8")
    (run/"demo-transcript.txt").write_text("\n".join(transcript),encoding="utf-8")
    for n in ("baseline.xlsx","refreshed.xlsx","demo-results.json","demo-transcript.txt","01-baseline.log","02-refresh.log","03-failed-refresh.log"):
        if not (ROOT/n).exists():shutil.copy2(run/n,ROOT/n)
    for n in ("sample-baseline","sample-refreshed"):
        if not (ROOT/n).exists():shutil.copytree(run/n,ROOT/n)
    print("DEMO PASS: two SQLite sources changed; 2 workbooks, 3 native charts each; chart caches and independent totals validated; failed refresh preserved workbook.")
    print(run)
if __name__=="__main__":main()
