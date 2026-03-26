import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict
import datetime, re, math, io
import numpy as np

st.set_page_config(page_title="OSO Report Generator", page_icon="📦", layout="wide")

# ── STYLES ────────────────────────────────────────────────────────
st.markdown("""
<style>
.block-container{padding-top:2rem;padding-bottom:2rem;max-width:900px}
.stAlert{border-radius:10px}
div[data-testid="metric-container"]{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:10px;padding:12px 16px}
</style>
""", unsafe_allow_html=True)

# ── HEADER ────────────────────────────────────────────────────────
st.markdown("## 📦 OSO Report Generator")
st.markdown("Upload the Orders and Stock files to generate the Outstanding Sales Orders report.")

st.info("**Status rules:** ✅ Complete = Ready Goods = Ordered Qty (exact) · ⚠️ Partial = 0 < Ready < Ordered · ❌ Not Covered = 0")

# ── CONSTANTS ─────────────────────────────────────────────────────
USD_TO_SAR    = 3.75
TARGET_STATUS = ["AWAIT_SHIP", "BACKORDERED"]
thin = Side(style='thin', color="BFBFBF")
bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
def fill(h):      return PatternFill("solid", fgColor=h)
def ctr(w=False): return Alignment(horizontal='center', vertical='center', wrap_text=w)
def lft():        return Alignment(horizontal='left', vertical='center', wrap_text=True)
def mkfont(sz=8, bold=False, col="000000"): return Font(name='Calibri', size=sz, bold=bold, color=col)
C_DARK="1F3864"; C_BLUE="2E75B6"; C_ALT="EBF3FB"; C_WHITE="FFFFFF"
C_GREEN="C6EFCE"; C_YELLOW="FFEB9C"; C_RED="FFC7CE"
STATUS_FILL={"Complete":C_GREEN,"Partial":C_YELLOW,"Not Covered":C_RED}
COL_W={"ORDER_NUMBER":13,"Fulfillment line Number":8,"LINE_NUMBER":6,"ITEM_CODE":13,"ITEM_DESC":32,"ORDERED_QTY":11,"Ready Goods":12,"Status":13,"STATUS_CODE":15,"SCHEDULE_SHIP_DATE":16,"Batch No.":13,"Mfg. Date":12,"Expiry Date":12,"RSL%":8,"CUSTOMER_PO_NUMBER":20,"Price List":24,"Currency":9,"UNIT_SELLING_PRICE":12,"LINE_PRICE":12,"Value SAR":13,"NAME":26,"BC_PARTY_NAME":24,"SC_PARTY_NAME":24,"SC_CNTRY":12,"ORDER_TYPE":18,"FINAL_DESTINATION":18}
DATE_COLS={"SCHEDULE_SHIP_DATE","ACTUAL_SHIP_DATE","ACTUAL_SHIP_DATE2","ORDER_DATE","Request Ship Date","Mfg. Date","Expiry Date"}
NUM_COLS={"ORDERED_QTY","Ready Goods","SHIPPED_QTY","REMANING_QTY","CANCELED_QTY","UNIT_SELLING_PRICE","LINE_PRICE","Value SAR","RSL%"}
HL_COLS={"Ready Goods","Status","Batch No.","Mfg. Date","Expiry Date","RSL%"}
FINAL_COLS=["ORDER_NUMBER","Fulfillment line Number","LINE_NUMBER","ITEM_CODE","ITEM_DESC","ORDERED_QTY","Ready Goods","Status","STATUS_CODE","SCHEDULE_SHIP_DATE","Batch No.","Mfg. Date","Expiry Date","RSL%","CUSTOMER_PO_NUMBER","Price List","Currency","UNIT_SELLING_PRICE","LINE_PRICE","Value SAR","ACTUAL_SHIP_DATE","ACTUAL_SHIP_DATE2","SC_CNTRY","NAME","BC_PARTY_NAME","BC_ADD1","BC_ADD2","BC_CITY","BC_STT_CNTRY","SC_PARTY_NAME","SC_ADD1","SC_ADD2","SC_CITY","SC_STT_CNTRY","ORDER_DATE","CURR_CODE","ORDER_TYPE_CODE","SHIPPED_QTY","REMANING_QTY","CANCELED_QTY","ORDER_TYPE","FINAL_DESTINATION","Order Category ","BC_SITE_NUMBER","Request Ship Date","PYMT_TERMS","FOB","OU_GSTIN","Receivables Transaction"]

# ── FILE UPLOAD ───────────────────────────────────────────────────
col1, col2 = st.columns(2)
with col1:
    orders_file = st.file_uploader("📋 Order Details File", type=["xlsx","xls"], key="orders")
with col2:
    stock_file = st.file_uploader("📦 On-Hand Stock File", type=["xlsx","xls"], key="stock")

if not orders_file or not stock_file:
    st.stop()

# ── PROCESS ───────────────────────────────────────────────────────
if st.button("⚡ Generate OSO Report", type="primary", use_container_width=True):

    with st.spinner("Processing..."):
        progress = st.progress(0)
        status_txt = st.empty()

        def upd(pct, msg):
            progress.progress(pct); status_txt.caption(msg)

        # READ
        upd(10, "Reading files...")
        df_raw = pd.read_excel(orders_file, header=0)
        df_raw.columns = df_raw.columns.str.strip()
        df_raw['ORDER_NUMBER'] = pd.to_numeric(df_raw['ORDER_NUMBER'].astype(str).str.strip(), errors='coerce')
        df_stock_raw = pd.read_excel(stock_file)

        # VALIDATE
        upd(18, "Validating columns...")
        req_o = ['ORDER_NUMBER','ITEM_CODE','ORDERED_QTY','STATUS_CODE','Price List']
        req_s = ['Item Code','Sub-inventory','Lot Status','On-hand QTY','Batch No.','Expiry Date']
        mis_o = [c for c in req_o if c not in df_raw.columns]
        mis_s = [c for c in req_s if c not in df_stock_raw.columns]
        if mis_o or mis_s:
            st.error(f"Missing columns — Orders: {mis_o} | Stock: {mis_s}")
            st.stop()

        # FILTER
        upd(25, "Filtering active orders...")
        df = df_raw[df_raw["STATUS_CODE"].isin(TARGET_STATUS)].copy()
        df["ORDERED_QTY"] = pd.to_numeric(df["ORDERED_QTY"], errors='coerce').fillna(0).astype(int)
        df.sort_values("SCHEDULE_SHIP_DATE", inplace=True, na_position='last')
        df.reset_index(drop=True, inplace=True)
        pl = df["Price List"].fillna("").str.upper()
        df["_type"] = np.where(pl.str.contains("CGMT"),"CGMT",np.where(pl.str.contains("PVT"),"PVT","OTHER"))
        df["Currency"] = df["Price List"].fillna("").str.upper().str.extract(r'(SAR|USD|EUR)')[0].fillna("USD")
        df["_PO_clean"] = df["CUSTOMER_PO_NUMBER"].astype(str).str.strip().str.rstrip(",").str.strip()
        df_raw["Currency"] = df_raw["Price List"].fillna("").str.upper().str.extract(r'(SAR|USD|EUR)')[0].fillna("USD")

        # PAIRS
        upd(35, "Matching PVT+CGMT pairs...")
        pvt_df  = df[df["_type"]=="PVT"][["ORDER_NUMBER","ITEM_CODE","NAME","_PO_clean","ORDERED_QTY"]]
        cgmt_df = df[df["_type"]=="CGMT"][["ORDER_NUMBER","ITEM_CODE","NAME","_PO_clean","ORDERED_QTY"]]
        pairs   = pvt_df.merge(cgmt_df,on=["ITEM_CODE","NAME","_PO_clean"],suffixes=("_PVT","_CGMT"))
        pair_lookup={}
        for row in pairs.itertuples(index=False):
            pq,cq=int(row.ORDERED_QTY_PVT),int(row.ORDERED_QTY_CGMT)
            if pq+cq==0: continue
            g=math.gcd(pq,cq) or 1
            pair_lookup[int(row.ORDER_NUMBER_PVT)]={"cgmt_order":int(row.ORDER_NUMBER_CGMT),"pvt_qty":pq,"cgmt_qty":cq,"pvt_unit":pq//g,"cgmt_unit":cq//g,"unit_total":(pq+cq)//g}
        paired_cgmt=set(v["cgmt_order"] for v in pair_lookup.values())

        # STOCK POOL
        upd(45, "Building stock pool (FEFO)...")
        df_stock=df_stock_raw[df_stock_raw["Sub-inventory"].isin(["FG","FG_HOLD"])&(df_stock_raw["Lot Status"]=="ACTIVE")].copy()
        df_stock["On-hand QTY"]=pd.to_numeric(df_stock["On-hand QTY"],errors='coerce').fillna(0)
        df_stock.sort_values("Expiry Date",inplace=True,na_position='last')
        stock_pool=defaultdict(list)
        for _,r in df_stock.iterrows():
            stock_pool[str(r["Item Code"]).strip()].append({"batch":r["Batch No."],"mfg":r["Mfg. Date"],"exp":r["Expiry Date"],"rsl":r["RSL%"],"remaining":float(r["On-hand QTY"])})

        def avail_qty(ic): return sum(b["remaining"] for b in stock_pool.get(ic,[]))
        def allocate(ic,need):
            need=int(need); alloc=0; primary={"batch":"","mfg":"","exp":"","rsl":""}; first=True
            for b in stock_pool.get(ic,[]):
                if alloc>=need: break
                if b["remaining"]<=0: continue
                take=min(b["remaining"],need-alloc); b["remaining"]-=take; alloc+=take
                if first: primary={"batch":b["batch"],"mfg":b["mfg"],"exp":b["exp"],"rsl":b["rsl"]}; first=False
            return int(alloc),primary
        def calc_st(ready,ordered):
            if ready==0: return "Not Covered"
            if ready==ordered: return "Complete"
            return "Partial"
        def worst(s1,s2):
            o=["Not Covered","Partial","Complete"]
            return o[min(o.index(s1),o.index(s2))]

        # ALLOCATE
        upd(60, "Allocating stock...")
        results=[]; cgmt_map={int(r["ORDER_NUMBER"]):r.to_dict() for _,r in df[df["ORDER_NUMBER"].isin(paired_cgmt)].iterrows()}
        for _,row in df.iterrows():
            ono=int(row["ORDER_NUMBER"]) if pd.notna(row["ORDER_NUMBER"]) else 0
            ic=str(row["ITEM_CODE"]).strip(); oq=int(row["ORDERED_QTY"])
            if ono in paired_cgmt: continue
            if row["_type"]=="PVT" and ono in pair_lookup:
                p=pair_lookup[ono]; av=int(avail_qty(ic)); units=av//p["unit_total"]
                pa=min(units*p["pvt_unit"],p["pvt_qty"]); ca=min(units*p["cgmt_unit"],p["cgmt_qty"])
                if units==0 and av>0: pa=min(av,p["pvt_qty"]); ca=0
                pt,pb=allocate(ic,pa); ct,cb=allocate(ic,ca)
                pair_st=worst(calc_st(pt,p["pvt_qty"]),calc_st(ct,p["cgmt_qty"]))
                r=row.to_dict(); r.update({"Ready Goods":pt,"Status":pair_st,"Batch No.":pb["batch"],"Mfg. Date":pb["mfg"],"Expiry Date":pb["exp"],"RSL%":pb["rsl"]}); results.append(r)
                if p["cgmt_order"] in cgmt_map:
                    cr=dict(cgmt_map[p["cgmt_order"]]); cr.update({"Ready Goods":ct,"Status":pair_st,"Batch No.":cb["batch"],"Mfg. Date":cb["mfg"],"Expiry Date":cb["exp"],"RSL%":cb["rsl"]}); results.append(cr)
            else:
                al,bat=allocate(ic,oq)
                r=row.to_dict(); r.update({"Ready Goods":al,"Status":calc_st(al,oq),"Batch No.":bat["batch"],"Mfg. Date":bat["mfg"],"Expiry Date":bat["exp"],"RSL%":bat["rsl"]}); results.append(r)

        upd(78, "Building Excel...")
        df_out=pd.DataFrame(results); df_out.reset_index(drop=True,inplace=True)
        lp=pd.to_numeric(df_out.get("LINE_PRICE",0),errors='coerce').fillna(0)
        df_out["Value SAR"]=np.where(df_out.get("Currency","USD")=="USD",(lp*USD_TO_SAR).round(2),lp.round(2))
        out_cols=[c for c in FINAL_COLS if c in df_out.columns]
        df_out=df_out[out_cols]
        c_n=(df_out["Status"]=="Complete").sum(); p_n=(df_out["Status"]=="Partial").sum(); n_n=(df_out["Status"]=="Not Covered").sum()

        # WRITE STYLED EXCEL
        upd(85, "Styling Excel...")
        wb=openpyxl.Workbook(); today=datetime.date.today().strftime("%d %b %Y")
        fills_cache={}
        def gf(h):
            if h not in fills_cache: fills_cache[h]=fill(h)
            return fills_cache[h]

        def write_orders(ws,df_w):
            ws.sheet_view.showGridLines=False; ws.freeze_panes="A4"; nc=len(df_w.columns)
            ws.merge_cells(f"A1:{get_column_letter(nc)}1")
            c=ws["A1"]; c.value=f"OSO — Outstanding Sales Orders  |  {today}"
            c.font=mkfont(13,True,"FFFFFF"); c.fill=gf(C_DARK); c.alignment=ctr(); ws.row_dimensions[1].height=34
            ws.merge_cells(f"A2:{get_column_letter(nc)}2")
            c=ws["A2"]; c.value=f"  Total:{len(df_w)} | ✅ Complete:{c_n} | ⚠️ Partial:{p_n} | ❌ Not Covered:{n_n} | USD×3.75=SAR"
            c.font=Font(name='Calibri',size=9,italic=True,color="FFFFFF"); c.fill=gf(C_BLUE); c.alignment=lft(); ws.row_dimensions[2].height=16
            ws.row_dimensions[3].height=32; cols=list(df_w.columns)
            for ci,col in enumerate(cols,1):
                c=ws.cell(row=3,column=ci,value=col); c.font=mkfont(8,True,"FFFFFF"); c.fill=gf(C_BLUE); c.alignment=ctr(w=True); c.border=bdr
                ws.column_dimensions[get_column_letter(ci)].width=COL_W.get(col,11)
            fills_bg={C_ALT:gf(C_ALT),C_WHITE:gf(C_WHITE)}
            for sf in STATUS_FILL.values(): fills_bg[sf]=gf(sf)
            dfont=mkfont(8); ctr_al=ctr(); lft_al=lft()
            for ri,rv in enumerate(df_w.itertuples(index=False)):
                er=4+ri; ws.row_dimensions[er].height=15; bg=C_ALT if ri%2==0 else C_WHITE
                rd=rv._asdict(); st=str(rd.get("Status","")); sf=STATUS_FILL.get(st,bg)
                bgf=fills_bg.get(bg,gf(bg)); sff=fills_bg.get(sf,gf(sf))
                for ci,col in enumerate(cols,1):
                    val=rd.get(col,"")
                    if not isinstance(val,str) and pd.isna(val): val=""
                    c=ws.cell(row=er,column=ci,value=val); c.font=dfont; c.border=bdr
                    c.fill=sff if col in HL_COLS else bgf
                    if col in DATE_COLS: c.number_format="DD-MMM-YY"; c.alignment=ctr_al
                    elif col in NUM_COLS: c.number_format="#,##0.##"; c.alignment=ctr_al
                    elif col in ("ITEM_DESC","NAME","BC_PARTY_NAME","SC_PARTY_NAME"): c.alignment=lft_al
                    else: c.alignment=ctr_al

        def write_simple(ws,df_w,title,hdr_color=C_BLUE):
            ws.sheet_view.showGridLines=False; ws.freeze_panes="A3"; nc=len(df_w.columns)
            ws.merge_cells(f"A1:{get_column_letter(nc)}1")
            c=ws["A1"]; c.value=title; c.font=mkfont(12,True,"FFFFFF"); c.fill=gf(C_DARK); c.alignment=ctr(); ws.row_dimensions[1].height=28
            ws.row_dimensions[2].height=28; cols=list(df_w.columns); hdr_fill=gf(hdr_color)
            for ci,col in enumerate(cols,1):
                c=ws.cell(row=2,column=ci,value=col); c.font=mkfont(8,True,"FFFFFF"); c.fill=hdr_fill; c.alignment=ctr(w=True)
                ws.column_dimensions[get_column_letter(ci)].width=COL_W.get(col,11)
            for ri,rv in enumerate(df_w.itertuples(index=False)):
                er=3+ri; rd=rv._asdict()
                for ci,col in enumerate(cols,1):
                    val=rd.get(col,"")
                    if not isinstance(val,str) and pd.isna(val): val=""
                    c=ws.cell(row=er,column=ci,value=val)
                    if col in DATE_COLS: c.number_format="DD-MMM-YY"
                    elif col in NUM_COLS: c.number_format="#,##0.##"

        ws1=wb.active; ws1.title="ORDERS"; write_orders(ws1,df_out)
        ws2=wb.create_sheet("DATA"); write_simple(ws2,df_raw.drop(columns=[c for c in df_raw.columns if str(c).startswith('_')],errors='ignore'),"DATA — Raw Order Details")
        ws3=wb.create_sheet("STOCK"); write_simple(ws3,df_stock_raw,"STOCK — Raw On-Hand Stock",hdr_color="2E7D32")

        buf=io.BytesIO(); wb.save(buf); buf.seek(0)
        upd(100, "Done!")
        status_txt.empty(); progress.empty()

    # ── RESULTS ───────────────────────────────────────────────
    st.success(f"Report generated — {len(df_out):,} orders processed")
    m1,m2,m3,m4=st.columns(4)
    m1.metric("Total Orders", f"{len(df_out):,}")
    m2.metric("✅ Complete",   f"{c_n:,}")
    m3.metric("⚠️ Partial",    f"{p_n:,}")
    m4.metric("❌ Not Covered",f"{n_n:,}")

    # VALIDATION
    with st.expander("Validation checks", expanded=False):
        bad_c=df_out[(df_out["Status"]=="Complete")&(pd.to_numeric(df_out["Ready Goods"],errors='coerce')!=pd.to_numeric(df_out["ORDERED_QTY"],errors='coerce'))]
        if len(bad_c)==0: st.success("✅ Complete = Ready Goods matches Ordered Qty exactly")
        else: st.error(f"❌ {len(bad_c)} Complete rows where Ready ≠ Ordered")
        null_rg=df_out[df_out["Ready Goods"].isna()]
        if len(null_rg)==0: st.success("✅ No missing Ready Goods values")
        else: st.error(f"❌ {len(null_rg)} rows with missing Ready Goods")

    fname=f"OSO_Report_{datetime.date.today().strftime('%d-%b-%Y')}.xlsx"
    st.download_button("⬇️ Download OSO Report (Excel)", data=buf, file_name=fname,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary", use_container_width=True)
