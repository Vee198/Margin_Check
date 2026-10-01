# -*- coding: utf-8 -*-
"""Trace & back-test one service's cost end-to-end:
BOM (what materials it SHOULD use) -> Revones (which JOs contain the service)
-> JO_Inventory_Detail (what those JOs ACTUALLY consumed) -> cost per unit.
Writes an Excel workbook per service for manual verification."""
import sys, os
import numpy as np, pandas as pd, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cost_engine import load_bom, load_jo_material_cost, _segment_groups, _num

BASE = "/mnt/user-data/uploads"
BOM_X = f"{BASE}/BOM_COGS/20260717_FinalBom.xlsx"
JO_X  = f"{BASE}/BOM_COGS/3_JO_Inventory_Detail_JO ปี 2026.xlsx"
PARQ  = f"{BASE}/data/Jo_Master_data.parquet"

def load_revones():
    r = pd.read_parquet(PARQ, columns=["Joborderno","Branch","Date","ServiceID","ServiceName",
        "ServedSessionConvert","rc_amount_plan_a","AccountCode","ContractID","Status"])
    return r

def load_jo_detail():
    return pd.read_excel(JO_X, sheet_name="JO_Inventory_Detail")

def trace(service_id, bom, jo_detail, rev, wac, out_writer):
    print("="*90); print("SERVICE:", service_id)
    sub = bom[bom["new_code"]==service_id]
    name = sub.iloc[0]["Service"] if len(sub) else "?"
    print("name:", name)
    # 1) BOM expected materials
    bmat = sub[sub["Mat_new"].notna()][["Mat_new","Desc","Qty","UOM","Remark"]].copy()
    bmat["Qty_num"] = bmat["Qty"].map(lambda v:_num(v,1))
    bmat["actual_unit_cost_from_JO"] = bmat["Mat_new"].map(wac)
    print("\n[1] BOM says these materials (FM code):")
    print(bmat.to_string(index=False))

    # 2) Revones: which JOs contain this service (2026 only, to match inv file)
    rr = rev[rev["ServiceID"].astype(str)==service_id].copy()
    rr["yr"] = rr["Joborderno"].astype(str).str[4:7]
    rr26 = rr[rr["yr"]=="026"]
    print(f"\n[2] Revones: {rr['Joborderno'].nunique()} JOs total contain this service; {rr26['Joborderno'].nunique()} are 2026 JOs")
    sample_jos = rr26.groupby("Joborderno").agg(Branch=("Branch","first"),Date=("Date","first"),
        sessions=("ServedSessionConvert","sum")).reset_index().sort_values("Date").head(15)
    print("   sample 2026 JO numbers (for manual check):")
    print(sample_jos.to_string(index=False))

    # 3) JO_Inventory: what those sample JOs actually consumed
    jos = set(sample_jos["Joborderno"])
    d = jo_detail[jo_detail["Job Order No"].isin(jos)].copy()
    d["absQ"]=pd.to_numeric(d["Quantity"],errors="coerce").abs()
    d["absV"]=pd.to_numeric(d["Total Value"],errors="coerce").abs()
    print(f"\n[3] JO_Inventory_Detail: {len(d)} lines across those {len(jos)} JOs")
    # does the BOM material appear?
    bom_fm = set(bmat["Mat_new"])
    d["is_bom_material"] = d["รหัสสินค้า"].isin(bom_fm)
    hit = d[d["is_bom_material"]]
    print(f"   lines matching this service's BOM material: {len(hit)}")
    if len(hit):
        print(hit[["Job Order No","รหัสสินค้า","ชื่อสินค้า (Product)","Quantity","Unit Value","Total Value"]].head(12).to_string(index=False))
    # top materials actually consumed in those JOs (to see what Oligio really draws)
    top = d.groupby(["รหัสสินค้า","ชื่อสินค้า (Product)"]).agg(q=("absQ","sum"),v=("absV","sum")).reset_index().sort_values("v",ascending=False).head(12)
    print("\n   top materials actually consumed in those JOs (whole JO, incl. other services):")
    print(top.to_string(index=False))

    # write sheets
    sid_short = service_id
    bmat.to_excel(out_writer, sheet_name=f"{sid_short}_BOM"[:31], index=False)
    sample_jos.to_excel(out_writer, sheet_name=f"{sid_short}_JOs"[:31], index=False)
    cols=["Job Order No","วันที่","รหัสสินค้า","ชื่อสินค้า (Product)","Lot","Quantity","หน่วย","Unit Value","Total Value"]
    d[[c for c in cols if c in d.columns]+["is_bom_material"]].to_excel(out_writer, sheet_name=f"{sid_short}_Consumed"[:31], index=False)
    return bmat, sample_jos, d

if __name__=="__main__":
    print("loading..."); bom=load_bom(BOM_X); wac,usage,_lat,_ld=load_jo_material_cost(JO_X)
    jo_detail=load_jo_detail(); rev=load_revones()
    os.makedirs("/home/claude/bom_cogs_app/dist",exist_ok=True)
    path="/home/claude/bom_cogs_app/dist/Backtest_Oligio_MPT.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for sid in ["NST190101","NS001011101"]:
            trace(sid, bom, jo_detail, rev, wac, xw)
    print("\nWROTE", path)
