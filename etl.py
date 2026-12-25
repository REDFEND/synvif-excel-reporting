"""Read-only ingestion, validation and reconciled retail aggregates."""
from collections import Counter
from contextlib import closing
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
import json
import os
import re
import sqlite3
import stat
import pandas as pd

LIMIT=200_000
KEYS={
 "orders":["order_id","line_id","date","store","sku","quantity","unit_price_cents","status"],
 "products":["sku","category","unit_cost_cents"],
 "targets":["month","store","target_cents"],
}
IDENT=re.compile(r"[A-Za-z_][A-Za-z0-9_]{0,62}\Z")
MARKER="synthetic-retail-report-v1"

class InputError(ValueError):
    pass

def absolute(p,base=None):
    if not isinstance(p,(str,Path)) or not str(p):
        raise InputError("path must be nonempty")
    p=Path(p).expanduser()
    if not p.is_absolute() and base is not None:p=base/p
    return Path(os.path.abspath(p))

def check_path(p,kind,missing=False):
    """No symlink/reparse traversal for input and output paths."""
    for q in reversed((p,*p.parents)):
        try:s=q.lstat()
        except FileNotFoundError:
            if q==p and missing:return False
            raise
        if stat.S_ISLNK(s.st_mode) or getattr(s,"st_file_attributes",0)&0x400:
            raise InputError(f"link/reparse path prohibited: {q}")
        expected=kind if q==p else "directory"
        if (expected=="directory" and not stat.S_ISDIR(s.st_mode)) or (expected=="file" and not stat.S_ISREG(s.st_mode)):
            raise InputError(f"expected plain {expected}: {q}")
    return True

def text(v,upper=False):
    if not isinstance(v,str):return None
    t=v.strip()
    if not t or len(t)>100 or any(ord(c)<32 for c in t):return None
    return t.upper() if upper else t

def integer(v,lo,hi):
    if v is None or pd.isna(v) or isinstance(v,bool):return None
    try:
        if not isinstance(v,(str,int,float,Decimal)) and not hasattr(v,"item"):return None
        d=Decimal(str(v).strip())
        if not d.is_finite() or not (lo<=d<=hi) or d!=d.to_integral_value():return None
        return int(d)
    except (ValueError,TypeError,InvalidOperation):return None

def iso_date(v):
    if not isinstance(v,str):return None
    try:
        d=date.fromisoformat(v.strip())
        return d.isoformat() if d.isoformat()==v.strip() else None
    except ValueError:return None

def month(v):
    if not isinstance(v,str) or not re.fullmatch(r"\d{4}-\d{2}",v.strip()):return None
    return v.strip() if iso_date(v.strip()+"-01") else None

def identifier(v):
    if not isinstance(v,str) or not IDENT.fullmatch(v):
        raise InputError(f"unsafe SQL identifier: {v!r}")
    return '"'+v+'"'

def load_config(path):
    check_path(path,"file")
    with path.open(encoding="utf-8-sig") as f:cfg=json.load(f)
    if not isinstance(cfg,dict) or set(cfg)!={"order_db","master_db","period","tables"}:
        raise InputError("config must contain exactly order_db, master_db, period, tables")
    period=cfg["period"]
    if not isinstance(period,dict) or set(period)!={"start","end_exclusive"}:
        raise InputError("period must contain start and end_exclusive")
    start,end=iso_date(period["start"]),iso_date(period["end_exclusive"])
    if not start or not end or start>=end or not start.endswith("-01") or not end.endswith("-01"):
        raise InputError("period must use increasing ISO first-of-month bounds")
    months=(date.fromisoformat(end).year-date.fromisoformat(start).year)*12+date.fromisoformat(end).month-date.fromisoformat(start).month
    if not 1<=months<=36:raise InputError("period length must be 1-36 months")
    cfg["period"]={"start":start,"end_exclusive":end}
    tables=cfg["tables"]
    if not isinstance(tables,dict) or set(tables)!=set(KEYS):raise InputError("required table mappings: orders, products, targets")
    for role,keys in KEYS.items():
        spec=tables[role]
        if not isinstance(spec,dict) or set(spec)!={"table","columns"}:raise InputError(f"invalid {role} mapping")
        identifier(spec["table"])
        cols=spec["columns"]
        if not isinstance(cols,dict) or set(cols)!=set(keys):raise InputError(f"{role}: expected columns {keys}")
        for v in cols.values():identifier(v)
        if len(set(v.casefold() for v in cols.values()))!=len(keys):raise InputError(f"{role}: physical columns must be distinct")
    for k in ("order_db","master_db"):
        cfg[k]=absolute(cfg[k],path.parent)
        check_path(cfg[k],"file")
    if os.path.samefile(cfg["order_db"],cfg["master_db"]):raise InputError("two independent database files required")
    return cfg

def connect(path):
    # read-only access prevents accidentally creating a missing database or modifying data.
    c=sqlite3.connect(path.as_uri()+"?mode=ro",uri=True,timeout=5)
    try:
        c.execute("PRAGMA query_only=ON")
        c.execute("PRAGMA trusted_schema=OFF")
        c.execute("BEGIN")
        return c
    except Exception:
        c.close();raise

def fetch(c,spec,role):
    table=spec["table"];q=identifier(table)
    record=c.execute("SELECT type FROM sqlite_master WHERE name=?",(table,)).fetchone()
    if record!=("table",):raise InputError(f"{role}: missing table {table!r} (tables only)")
    fields={row[1] for row in c.execute(f"PRAGMA table_info({q})")}
    cols=spec["columns"]
    for v in cols.values():
        if v not in fields:raise InputError(f"{role}: missing column {v!r}")
    select=", ".join(f"{identifier(cols[k])} AS {identifier(k)}" for k in KEYS[role])
    df=pd.read_sql_query(f"SELECT {select} FROM {q} LIMIT {LIMIT+1}",c)
    if len(df)>LIMIT:raise InputError(f"{role}: exceeds {LIMIT:,} rows")
    return df

def load_tables(cfg):
    specs=cfg["tables"]
    with closing(connect(cfg["order_db"])) as conn:
        orders=fetch(conn,specs["orders"],"orders")
    with closing(connect(cfg["master_db"])) as conn:
        products=fetch(conn,specs["products"],"products")
        targets=fetch(conn,specs["targets"],"targets")
    return orders,products,targets

def clean_products(raw):
    df=pd.DataFrame({
      "sku":raw.sku.map(lambda v:text(v,True)),
      "category":raw.category.map(text),
      "unit_cost_cents":raw.unit_cost_cents.map(lambda v:integer(v,0,1_000_000))
    })
    if df.isna().any().any():raise InputError("invalid product master row")
    if df.sku.duplicated().any():raise InputError("duplicate product keys in master")
    if df.empty:raise InputError("product master is empty")
    df["unit_cost_cents"]=df.unit_cost_cents.astype("int64")
    return df

def clean_targets(raw):
    df=pd.DataFrame({
      "month":raw.month.map(month),
      "store":raw.store.map(lambda v:text(v,True)),
      "target_cents":raw.target_cents.map(lambda v:integer(v,0,1_000_000_000))
    })
    if df.isna().any().any():raise InputError("invalid target row")
    if df.duplicated(["month","store"]).any():raise InputError("duplicate target keys")
    df["target_cents"]=df.target_cents.astype("int64")
    return df

def clean_orders(raw,products,start,end):
    df=pd.DataFrame({
      "order_id":raw.order_id.map(lambda v:text(v,True)),
      "line_id":raw.line_id.map(lambda v:integer(v,1,1_000_000)),
      "date":raw.date.map(iso_date),
      "store":raw.store.map(lambda v:text(v,True)),
      "sku":raw.sku.map(lambda v:text(v,True)),
      "quantity":raw.quantity.map(lambda v:integer(v,1,10_000)),
      "unit_price_cents":raw.unit_price_cents.map(lambda v:integer(v,0,1_000_000)),
      "status":raw.status.map(lambda v:text(v,True)),
    })
    df["source_row"]=range(1,len(df)+1)
    rejection={}
    for i,r in df.iterrows():
        reasons=[k for k in KEYS["orders"] if pd.isna(r[k])]
        if r["status"] not in ("COMPLETED","RETURNED","CANCELLED") and "status" not in reasons:
            reasons.append("status")
        if reasons:rejection[int(r["source_row"])]= "invalid "+", ".join(reasons)
    valid=df[~df.source_row.isin(rejection)].copy()
    dup=valid.duplicated(KEYS["orders"])
    duplicate_count=int(dup.sum())
    valid=valid.loc[~dup].copy()
    conflict=valid.duplicated(["order_id","line_id"],keep=False)
    if conflict.any():
        r=valid.loc[conflict].iloc[0]
        raise InputError(f"conflicting order key: {r.order_id!r}/{r.line_id}")
    outside=(valid.date<start)|(valid.date>=end)
    outside_count=int(outside.sum())
    in_period=valid.loc[~outside].copy()
    cancelled=in_period.status.eq("CANCELLED")
    cancelled_count=int(cancelled.sum())
    included=in_period.loc[~cancelled].merge(products,on="sku",how="left",validate="many_to_one",indicator=True)
    for i in included.loc[included["_merge"]=="left_only","source_row"]:
        rejection[int(i)]="unknown SKU"
    facts=included[included["_merge"]=="both"].drop(columns="_merge").copy()
    for k in ("line_id","quantity","unit_price_cents","unit_cost_cents"):
        facts[k]=facts[k].astype("int64")
    facts["month"]=facts.date.str.slice(0,7)
    facts["signed_units"]=facts.quantity*facts.status.map({"COMPLETED":1,"RETURNED":-1}).astype("int64")
    facts["net_revenue_cents"]=facts.signed_units*facts.unit_price_cents
    facts["net_cost_cents"]=facts.signed_units*facts.unit_cost_cents
    facts["gross_profit_cents"]=facts.net_revenue_cents-facts.net_cost_cents
    facts=facts.sort_values(["date","store","order_id","line_id"]).reset_index(drop=True)
    rejects=[]
    for n,reason in sorted(rejection.items()):
        r=raw.iloc[n-1]
        rejects.append([n,reason,*[str(r[k])[:250] if not pd.isna(r[k]) else "" for k in KEYS["orders"]]])
    counts={"source_rows":len(raw),"duplicate_rows":duplicate_count,"rejected_rows":len(rejects),
            "cancelled_rows":cancelled_count,"outside_period_rows":outside_count,"included_rows":len(facts)}
    if counts["source_rows"]!=sum(v for k,v in counts.items() if k!="source_rows"):raise InputError("row reconciliation failed")
    return facts,rejects,counts

MONEY=("net_revenue_cents","net_cost_cents","gross_profit_cents")

def summarize(grid,key):
    rows=[]
    for value,block in grid.groupby(key,sort=True):
        rev,cost,profit=(int(block[k].sum()) for k in MONEY)
        target=None if block.target_cents.isna().any() else int(block.target_cents.sum())
        rows.append((value,rev,cost,profit,target))
    return rows

def aggregate(facts,products,targets,start,end):
    months=[str(x) for x in pd.period_range(start=start, end=(pd.Timestamp(end)-pd.Timedelta(days=1)),freq="M")]
    targets=targets.loc[(targets.month>=start[:7])&(targets.month<end[:7])]
    stores=sorted(set(facts.store)|set(targets.store))
    if not stores:raise InputError("no stores in period: supply sales or targets")
    if len(stores)*len(months)>LIMIT:raise InputError("month/store grid exceeds row limit")
    grid=pd.MultiIndex.from_product([months,stores],names=["month","store"]).to_frame(index=False)
    amt=facts.groupby(["month","store"],as_index=False)[list(MONEY)].sum()
    grid=grid.merge(amt,on=["month","store"],how="left",validate="one_to_one")
    for k in MONEY:grid[k]=grid[k].fillna(0).astype("int64")
    grid=grid.merge(targets,on=["month","store"],how="left",validate="one_to_one").sort_values(["month","store"])
    monthly=summarize(grid,"month")
    by_store=summarize(grid,"store")
    category_values=facts.groupby("category")[list(MONEY)].sum().to_dict("index")
    categories=[(k,*[int(category_values.get(k,{}).get(m,0)) for m in MONEY]) for k in sorted(products.category.unique())]
    totals=[int(facts[k].sum()) for k in MONEY]
    for values in (monthly,by_store,categories):
        for i,total in enumerate(totals,1):
            if sum(v[i] for v in values)!=total:raise InputError("financial reconciliation failed")
    if totals[0]-totals[1]!=totals[2]:raise InputError("gross profit reconciliation failed")
    missing=int(grid.target_cents.isna().sum())
    target=None if missing else int(grid.target_cents.sum())
    return grid,monthly,by_store,categories,dict(zip(MONEY,totals)),target,missing

def run_etl(cfg):
    orders,raw_products,raw_targets=load_tables(cfg)
    products=clean_products(raw_products);targets=clean_targets(raw_targets)
    start,end=cfg["period"]["start"],cfg["period"]["end_exclusive"]
    facts,rejects,counts=clean_orders(orders,products,start,end)
    grid,monthly,stores,categories,totals,target,missing=aggregate(facts,products,targets,start,end)
    audit={
      "generated_by":MARKER, "period_start":start, "period_end_exclusive":end,
      "order_source":cfg["order_db"].name,"master_source":cfg["master_db"].name,
      **counts,**totals,"target_cents":target,"target_cells":len(grid),"missing_target_cells":missing,
      "unique_orders":int(facts.order_id.nunique()),"catalog_rows":len(products),"target_source_rows":len(targets),
      "reconciliation":"PASS",
      "cost_basis":"current catalog at run; returned units reverse revenue and cost",
    }
    return dict(facts=facts,rejects=rejects,grid=grid,monthly=monthly,stores=stores,categories=categories,audit=audit)
