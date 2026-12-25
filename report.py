#!/usr/bin/env python3
"""One-command two-SQLite-source to Excel refresh."""
from pathlib import Path
import argparse
import os
import sys
import tempfile
import zipfile

ROOT=Path(__file__).resolve().parent
# Optional project-local wheel installation; no global installation required.
if (ROOT/".deps").is_dir():
    sys.path.insert(0,str(ROOT/".deps"))
try:
    from openpyxl import load_workbook
    import pandas as pd
    import xlsxwriter
    from etl import absolute, check_path, load_config, run_etl, InputError, MARKER
    from workbook import make_workbook
except ImportError as e:
    print(f"Missing dependency: {e}. Follow README / requirements.txt.",file=sys.stderr)
    sys.exit(2)

SHEETS=["Dashboard","Monthly","Stores","Categories","Transactions","Targets","Rejects","Audit"]

def log(message,stream=None):
    print(message,flush=True)
    if stream:
        print(message,file=stream,flush=True)

def signature(path):
    s=path.stat()
    return (s.st_dev,s.st_ino,s.st_size,s.st_mtime_ns)

def audit_book(path,full=False,expected=None):
    with zipfile.ZipFile(path) as z:
        if z.testzip() is not None:raise InputError("invalid XLSX ZIP member")
        if full and len([n for n in z.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")])!=3:
            raise InputError("expected three embedded Excel chart parts")
    wb=load_workbook(path,data_only=True,read_only=not full)
    try:
        if wb.sheetnames!=SHEETS:raise InputError("workbook sheet layout does not match generated report")
        a=dict(wb["Audit"].iter_rows(min_row=2,values_only=True))
        if a.get("generated_by")!=MARKER:raise InputError("workbook is not a generated report")
        if full:
            if len(wb["Dashboard"]._charts)!=3:raise InputError("dashboard chart validation failed")
            for key in ("net_revenue_cents","net_cost_cents","gross_profit_cents","included_rows","target_cents","reconciliation"):
                if a.get(key)!=expected.get(key):raise InputError(f"workbook readback mismatch for {key}")
            if wb["Transactions"].max_row!=expected["included_rows"]+1:raise InputError("transaction row count mismatch")
            if wb["Rejects"].max_row!=expected["rejected_rows"]+1:raise InputError("reject row count mismatch")
    finally:wb.close()

def conflict(p,others):
    for q in others:
        if p==q or (p.exists() and q.exists() and os.path.samefile(p,q)):
            raise InputError(f"input/output or log path conflict: {p}")

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config",required=True,help="JSON source mappings and report period")
    parser.add_argument("--output",required=True,help="new .xlsx output in existing folder")
    parser.add_argument("--replace",action="store_true",help="replace this workflow's previous report after validation")
    parser.add_argument("--log",help="optional new UTF-8 log filename")
    args=parser.parse_args()
    stream=None;temp=None
    try:
        cp=absolute(args.config);output=absolute(args.output)
        if output.suffix.lower()!=".xlsx":raise InputError("output must have .xlsx extension")
        cfg=load_config(cp)
        conflict(output,[cp,cfg["order_db"],cfg["master_db"]])
        exists=check_path(output,"file",missing=True)
        old_sig=None
        if exists:
            if not args.replace:raise InputError("output exists; use --replace for a previous generated workbook")
            try:audit_book(output)
            except Exception as e:raise InputError("will not replace foreign or invalid workbook") from e
            old_sig=signature(output)
        if args.log:
            lp=absolute(args.log)
            conflict(lp,[cp,output,cfg["order_db"],cfg["master_db"]])
            check_path(lp,"file",missing=True)
            stream=lp.open("x",encoding="utf-8")
        log(f"START pandas={pd.__version__}; xlsxwriter={xlsxwriter.__version__}; read-only SQLite",stream)
        log(f"SOURCES {cfg['order_db'].name} + {cfg['master_db'].name}",stream)
        data=run_etl(cfg);a=data["audit"]
        log("ROWS "+" ".join(f"{k}={a[k]}" for k in ("source_rows","duplicate_rows","rejected_rows","cancelled_rows","outside_period_rows","included_rows")),stream)
        log(f"RECONCILIATION PASS net={a['net_revenue_cents']}c costs={a['net_cost_cents']}c profit={a['gross_profit_cents']}c targets={a['target_cents']}c missing_target_cells={a['missing_target_cells']}",stream)
        fd,name=tempfile.mkstemp(prefix=".retail-report-",suffix=".xlsx",dir=output.parent);os.close(fd);temp=Path(name)
        make_workbook(temp,data)
        audit_book(temp,True,a)
        log("WORKBOOK READBACK PASS (8 sheets; 3 native charts; exact audit totals)",stream)
        if exists:
            check_path(output,"file")
            if signature(output)!=old_sig:raise InputError("previous output changed during execution")
            os.replace(temp,output)
        elif os.name=="nt":
            os.rename(temp,output)  # On Windows, no replacement of an existing destination.
        else:
            os.link(temp,output)    # Exclusive publication on POSIX.
            temp.unlink()
        temp=None
        log(f"COMPLETE {output} ({output.stat().st_size} bytes)",stream)
        return 0
    except Exception as e:
        log(f"ERROR {type(e).__name__}: {e}",stream)
        return 1
    finally:
        if temp is not None:
            try:temp.unlink(missing_ok=True)
            except OSError:pass
        if stream:stream.close()

if __name__=="__main__":
    for s in (sys.stdout,sys.stderr):
        if hasattr(s,"reconfigure"):s.reconfigure(errors="backslashreplace")
    sys.exit(main())
