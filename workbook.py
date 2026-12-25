"""Styled Excel output; native chart series refer to regenerated worksheet ranges."""
import math
import pandas as pd
import xlsxwriter

MONEY_FMT='€#,##0.00;[Red](€#,##0.00);€0.00'
NAVY="#172B42"; TEAL="#087D79"; BLUE="#3269B1"; GRAY="#50677E"; WHITE="#FFFFFF"
METRIC_HEADERS=["Net revenue (€)","COGS (€)","Gross profit (€)","Target (€)","Variance (€)","Attainment (%)","Margin (%)"]

def money(cents):
    return None if cents is None or pd.isna(cents) else int(cents)/100

def ratio(num,den):
    return None if den is None or pd.isna(den) or not den else num/den

def combined(r):
    key,rev,cost,profit,tgt=r
    return (key,money(rev),money(cost),money(profit),money(tgt),money(rev-tgt) if tgt is not None else None,ratio(rev,tgt),ratio(profit,rev))

def formats(w):
    return {
        "heading":w.add_format({"bold":True,"font_color":WHITE,"bg_color":NAVY,"font_size":11,"valign":"vcenter"}),
        "body":w.add_format({"font_color":NAVY,"font_size":10}),
        "money":w.add_format({"num_format":MONEY_FMT,"font_color":NAVY}),
        "percent":w.add_format({"num_format":"0.0%;[Red](0.0%);0.0%","font_color":NAVY}),
        "int":w.add_format({"num_format":"#,##0;[Red](#,##0);0","font_color":NAVY}),
        "title":w.add_format({"bold":True,"font_size":24,"font_color":WHITE,"bg_color":NAVY,"valign":"vcenter"}),
        "subtitle":w.add_format({"font_size":10,"font_color":GRAY,"valign":"vcenter"}),
        "card_label":w.add_format({"bold":True,"font_color":GRAY,"font_size":10,"bg_color":"#EAF1F7","valign":"vcenter","align":"left","indent":1}),
        "card_money":w.add_format({"font_color":NAVY,"bold":True,"font_size":21,"bg_color":"#EAF1F7","num_format":MONEY_FMT,"valign":"vcenter","align":"left","indent":1}),
        "card_ratio":w.add_format({"font_color":NAVY,"bold":True,"font_size":21,"bg_color":"#EAF1F7","num_format":"0.0%","valign":"vcenter","align":"left","indent":1}),
        "note":w.add_format({"font_size":11,"font_color":GRAY,"text_wrap":True,"valign":"vcenter","bg_color":"#F3F7FA"}),
    }

def write_cell(ws,r,c,value,fmt):
    if value is None or pd.isna(value):
        ws.write_blank(r,c,None,fmt)
    elif isinstance(value,str):
        ws.write_string(r,c,value,fmt)
    elif isinstance(value,(int,float)):
        ws.write_number(r,c,value,fmt)
    elif hasattr(value,"item"):
        write_cell(ws,r,c,value.item(),fmt)
    else:
        ws.write_string(r,c,str(value),fmt)

def table(w,name,headers,rows,styles,widths,f):
    ws=w.add_worksheet(name);ws.hide_gridlines(2);ws.freeze_panes(1,1);ws.set_row(0,25)
    ws.set_tab_color(TEAL if name in ("Monthly","Stores","Categories") else "#7993AD")
    for c,(header,width) in enumerate(zip(headers,widths)):
        ws.set_column(c,c,width)
        ws.write_string(0,c,header,f["heading"])
    for r,vals in enumerate(rows,1):
        for c,v in enumerate(vals):
            write_cell(ws,r,c,v,f[styles.get(c,"body")])
    if rows:
        # Autofilter/table metadata and data-bound workbook references are rebuilt each run.
        ws.autofilter(0,0,len(rows),len(headers)-1)
        if name!="Audit":
            ws.conditional_format(1,0,len(rows),len(headers)-1,{"type":"formula","criteria":"=MOD(ROW(),2)=0",
                 "format":w.add_format({"bg_color":"#F1F6FA"})})
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1,0)
    ws.repeat_rows(0)
    return ws

def chart(w,ws,cell,source,count,title,series,kind):
    c=w.add_chart({"type":kind})
    for col,label,color in series:
        opts={"name":label,"categories":[source,1,0,count,0],"values":[source,1,col,count,col],
              "fill":{"color":color},"border":{"none":True}}
        c.add_series(opts)
    c.set_title({"name":title,"name_font":{"size":13,"bold":True,"color":NAVY}})
    c.set_legend({"position":"bottom","font":{"size":9,"color":GRAY}})
    c.set_chartarea({"fill":{"color":WHITE},"border":{"color":"#DCE7F0"}})
    c.set_plotarea({"fill":{"color":WHITE},"border":{"none":True}})
    if kind=="bar":
        c.set_x_axis({"num_format":"€#,##0","major_gridlines":{"visible":True,"line":{"color":"#E5EDF2"}}})
        c.set_y_axis({"num_font":{"size":9,"color":GRAY},"reverse":True})
    else:
        c.set_y_axis({"num_format":"€#,##0","major_gridlines":{"visible":True,"line":{"color":"#E5EDF2"}}})
        c.set_x_axis({"num_font":{"size":9,"color":GRAY}})
    c.show_blanks_as("gap")
    c.set_size({"width":570,"height":300})
    ws.insert_chart(cell,c,{"x_offset":2,"y_offset":2})

def make_workbook(path,data):
    a=data["audit"];facts=data["facts"];grid=data["grid"]
    w=xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False,"strings_to_numbers":False,"nan_inf_to_errors":False,"tmpdir":str(path.parent)})
    try:
        w.set_properties({"title":"Retail performance | database refresh","subject":"Synthetic two-source retail reporting","author":"Practice project","comments":"Native Excel charts; generated report, not a customer template."})
        f=formats(w)
        d=w.add_worksheet("Dashboard");d.hide_gridlines(2);d.set_tab_color(NAVY);d.activate()
        d.set_column("A:A",2);d.set_column("B:U",10);d.set_column("V:V",2)
        d.set_row(0,14);d.set_row(1,38);d.set_row(2,22)
        d.merge_range("B2:U2","RETAIL  |  performance dashboard",f["title"])
        period=f'{a["period_start"]} to {a["period_end_exclusive"]} (exclusive)   •   Synthetic database practice'
        d.merge_range("B3:U3",period,f["subtitle"])
        cards=[
          ("B5:F5","B6:F7","NET REVENUE",money(a["net_revenue_cents"]),"card_money"),
          ("G5:K5","G6:K7","GROSS PROFIT",money(a["gross_profit_cents"]),"card_money"),
          ("L5:P5","L6:P7","GROSS MARGIN",ratio(a["gross_profit_cents"],a["net_revenue_cents"]),"card_ratio"),
          ("Q5:U5","Q6:U7","TARGET VARIANCE",money(a["net_revenue_cents"]-a["target_cents"]) if a["target_cents"] is not None else None,"card_money")]
        d.set_row(4,22);d.set_row(5,24);d.set_row(6,23)
        for label_range,value_range,label,value,style in cards:
            d.merge_range(label_range,label,f["card_label"])
            d.merge_range(value_range,value if value is not None else "N/A",f[style])
        d.merge_range("B9:U9",f'Reconciled: {a["included_rows"]} included lines / {a["source_rows"]} source rows  |  {a["rejected_rows"]} rejected  |  missing targets: {a["missing_target_cells"]}',f["subtitle"])
        d.set_row(8,22)
        base_styles={**{i:"money" for i in range(1,6)},6:"percent",7:"percent"}
        widths=[17,20,18,19,19,19,17,17]
        table(w,"Monthly",["Month",*METRIC_HEADERS],[combined(row) for row in data["monthly"]],base_styles,widths,f)
        table(w,"Stores",["Store",*METRIC_HEADERS],[combined(row) for row in data["stores"]],base_styles,widths,f)
        catrows=[(key,money(rev),money(cost),money(gp),ratio(gp,rev)) for key,rev,cost,gp in data["categories"]]
        table(w,"Categories",["Category","Net revenue (€)","COGS (€)","Gross profit (€)","Margin (%)"],catrows,{1:"money",2:"money",3:"money",4:"percent"},[26,20,19,20,18],f)
        fact_rows=[]
        for r in facts.itertuples(index=False):
            fact_rows.append([r.order_id,int(r.line_id),r.date,r.month,r.store,r.sku,r.category,r.status,int(r.signed_units),
                              money(r.unit_price_cents),money(r.unit_cost_cents),money(r.net_revenue_cents),money(r.net_cost_cents),money(r.gross_profit_cents)])
        table(w,"Transactions",["Order ID","Line","Date","Month","Store","SKU","Category","Status","Signed units","Unit price (€)","Unit cost (€)","Net revenue (€)","COGS (€)","Gross profit (€)"],fact_rows,{1:"int",8:"int",**{i:"money" for i in range(9,14)}},[16,9,15,13,16,16,24,17,16,17,17,19,17,20],f)
        target_rows=[]
        for r in grid.itertuples(index=False):
            t=None if pd.isna(r.target_cents) else int(r.target_cents);actual=int(r.net_revenue_cents)
            target_rows.append([r.month,r.store,money(t),money(actual),money(actual-t) if t is not None else None,ratio(actual,t)])
        table(w,"Targets",["Month","Store","Target (€)","Actual (€)","Variance (€)","Attainment (%)"],target_rows,{2:"money",3:"money",4:"money",5:"percent"},[16,18,18,18,18,18],f)
        table(w,"Rejects",["Source row","Reason","Order ID","Line","Date","Store","SKU","Quantity","Unit price (cents)","Status"],data["rejects"],{0:"int"},[14,32,18,10,16,18,18,15,20,18],f)
        audit_rows=list(a.items())
        table(w,"Audit",["Key","Value"],audit_rows,{},[36,85],f)
        chart(w,d,"B11","Monthly",len(data["monthly"]),"Monthly net revenue vs target",[(1,"Net revenue",TEAL),(4,"Target",BLUE)],"column")
        chart(w,d,"L11","Stores",len(data["stores"]),"Store net revenue vs target",[(1,"Net revenue",TEAL),(4,"Target",BLUE)],"bar")
        chart(w,d,"B27","Categories",len(data["categories"]),"Category net revenue and gross profit",[(1,"Net revenue",BLUE),(3,"Gross profit",TEAL)],"bar")
        d.set_row(26,20)
        d.merge_range("L27:U29","READING THE REPORT",f["card_label"])
        d.merge_range("L30:U33","Returns reverse revenue and cost. COGS uses current catalog costs at refresh time, not historical order-time costs.",f["note"])
        d.merge_range("L34:U36","Missing targets remain blank; target variance and attainment are not calculated for incomplete periods.",f["note"])
        d.merge_range("L37:U40","Transactions and Rejects expose clean and quarantined rows. Audit reconciles all incoming rows and cent-level totals.",f["note"])
        d.set_landscape();d.set_paper(9);d.fit_to_pages(1,1);d.print_area(0,0,42,21)
    finally:
        w.close()
