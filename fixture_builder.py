"""Synthetic fixtures only. Each caller creates a new dedicated directory."""
from pathlib import Path
import json
import sqlite3
from contextlib import closing

ORDERS = [
("A001",1,"2026-01-03"," Paris "," p1 ",2,5000," completed "),
("A001",2,"2026-01-03","Paris","P2",1,2500,"COMPLETED"),
("A001",2,"2026-01-03"," PARIS ","p2",1,2500," completed"),
("A002",1,"2026-01-12","LYON","P3",3,4000,"COMPLETED"),
("A003",1,"2026-02-02","PARIS","P1",1,5000,"RETURNED"),
("A004",1,"2026-02-03","LYON","P2",4,2500,"COMPLETED"),
("A005",1,"2026-02-14","Paris","P1",1,5000,"CANCELLED"),
("A006",1,"2026-04-01","Paris","P2",1,2500,"COMPLETED"),
("A007",1,"2026-03-04","Paris","UNKNOWN",1,1000,"COMPLETED"),
("A008",1,"2026-03-07","Paris","P1",0,5000,"COMPLETED"),
("A009",1,"2026-02-30","Paris","P1",1,5000,"COMPLETED"),
("A010",1,"2026-03-15","Paris","P3",2,4500,"COMPLETED"),
("A011",1,"2026-03-22","LYON","P2",1,2500,"COMPLETED"),
]
PRODUCTS=[("P1","Apparel",3000),("P2","Accessories",1000),("P3","Apparel",2200)]
TARGETS=[("2026-01","PARIS",15000),("2026-01","LYON",10000),
("2026-02","PARIS",8000),("2026-02","LYON",9000),
("2026-03","PARIS",10000),("2026-03","LYON",4000)]
CONFIG={
  "order_db":"orders.sqlite",
  "master_db":"master.sqlite",
  "period":{"start":"2026-01-01","end_exclusive":"2026-04-01"},
  "tables":{
    "orders":{"table":"sales_lines","columns":{"order_id":"txn","line_id":"position","date":"sold_on","store":"branch","sku":"product","quantity":"units","unit_price_cents":"sell_cents","status":"state"}},
    "products":{"table":"item_master","columns":{"sku":"product","category":"grouping","unit_cost_cents":"cost_cents"}},
    "targets":{"table":"branch_goals","columns":{"month":"period_month","store":"branch","target_cents":"goal_cents"}}
  }
}
def create(folder):
    folder=Path(folder)
    folder.mkdir(exist_ok=False)
    with closing(sqlite3.connect(folder/"orders.sqlite")) as db, db:
        db.execute("CREATE TABLE sales_lines(txn TEXT,position INTEGER,sold_on TEXT,branch TEXT,product TEXT,units INTEGER,sell_cents INTEGER,state TEXT)")
        db.executemany("INSERT INTO sales_lines VALUES(?,?,?,?,?,?,?,?)",ORDERS)
    with closing(sqlite3.connect(folder/"master.sqlite")) as db, db:
        db.execute("CREATE TABLE item_master(product TEXT, grouping TEXT, cost_cents INTEGER)")
        db.execute("CREATE TABLE branch_goals(period_month TEXT,branch TEXT,goal_cents INTEGER)")
        db.executemany("INSERT INTO item_master VALUES(?,?,?)",PRODUCTS)
        db.executemany("INSERT INTO branch_goals VALUES(?,?,?)",TARGETS)
    (folder/"config.json").write_text(json.dumps(CONFIG,indent=2),encoding="utf-8")
    return folder/"config.json"
def refresh(folder):
    """Apply changes only to our synthetic DBs; baseline reports remain untouched."""
    folder=Path(folder)
    with closing(sqlite3.connect(folder/"orders.sqlite")) as db, db:
        db.executemany("INSERT INTO sales_lines VALUES(?,?,?,?,?,?,?,?)",[
            ("A012",1,"2026-03-25","LYON","P1",2,5500,"COMPLETED"),
            ("A013",1,"2026-03-26","PARIS","P4",1,6500,"COMPLETED")])
    with closing(sqlite3.connect(folder/"master.sqlite")) as db, db:
        db.execute("UPDATE item_master SET cost_cents=3200 WHERE product='P1'")
        db.execute("INSERT INTO item_master VALUES('P4','Footwear',4000)")
        db.execute("UPDATE branch_goals SET goal_cents=16000 WHERE period_month='2026-03' AND branch='PARIS'")
        db.execute("UPDATE branch_goals SET goal_cents=12000 WHERE period_month='2026-03' AND branch='LYON'")
