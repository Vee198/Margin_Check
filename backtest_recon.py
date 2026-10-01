# -*- coding: utf-8 -*-
"""Per-JO reconciliation proof: for a service, isolate ITS material inside each
(bundled) JO and derive cost/unit — the numbers a human can verify in JO Report."""
import os, numpy as np, pandas as pd, openpyxl
from cost_engine import load_bom, load_jo_material_cost, normalize_code

BASE="/mnt/user-data/uploads"
BOM_X=f"{BASE}/BOM_COGS/20260717_FinalBom.xlsx"
JO_X=f"{BASE}/BOM_COGS/3_JO_Inventory_Detail_JO ปี 2026.xlsx"
PARQ=f"{BASE}/data/Jo_Master_data.parquet"

bom=load_bom(BOM_X)
jo=pd.read_excel(JO_X, sheet_name="JO_Inventory_Detail")
jo["JO"]=jo["Job Order No"].astype(str)
jo["absQ"]=pd.to_numeric(jo["Quantity"],errors="coerce").abs()
jo["absV"]=pd.to_numeric(jo["Total Value"],errors="coerce").abs()
rev=pd.read_parquet(PARQ, columns=["Joborderno","Branch","Date","ServiceID","ServiceName","ServedSessionConvert"])
rev["JO"]=rev["Joborderno"].astype(str)

def recon(service_id, n=8):
    sub=bom[bom["new_code"]==service_id]
    name=sub.iloc[0]["Service"]
    mats=sub[sub["Mat_new"].notna()]["Mat_new"].unique().tolist()  # normalized codes
    # Revones: Oligio sessions per JO (2026)
    rs=rev[(rev["ServiceID"].astype(str)==service_id) & (rev["JO"].str[4:7]=="026")]
    sess=rs.groupby("JO").agg(Branch=("Branch","first"),Date=("Date","first"),
                              svc_shots=("ServedSessionConvert","sum"))
    # JO inv: THIS service's materials consumed per JO
    mj=jo[jo["รหัสสินค้า"].isin(mats)].groupby("JO").agg(mat_qty=("absQ","sum"),mat_value=("absV","sum"))
    rec=sess.join(mj,how="inner").reset_index()
    rec["cost_per_shot"]=rec["mat_value"]/rec["svc_shots"]
    rec=rec.sort_values("mat_value",ascending=False)
    tot_v=rec["mat_value"].sum(); tot_s=rec["svc_shots"].sum()
    print(f"\n{'='*80}\n{service_id}  {name}")
    print(f"  BOM material(s) [normalized]: {mats}")
    print(f"  JOs where service present AND its material drawn: {len(rec)}")
    print(f"  --- sample JOs (verify in JO Report) ---")
    print(rec.head(n).to_string(index=False,
          columns=["JO","Branch","Date","svc_shots","mat_qty","mat_value","cost_per_shot"],
          float_format=lambda x:f"{x:,.2f}"))
    print(f"  AGGREGATE cost/shot across all {len(rec)} matched JOs = {tot_v:,.0f} / {tot_s:,.0f} = {tot_v/tot_s:.3f} THB/shot")
    return rec

if __name__=="__main__":
    out="/home/claude/bom_cogs_app/dist/Backtest_Recon.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for sid in ["NST190101","NS001011101"]:
            r=recon(sid)
            r.to_excel(xw, sheet_name=sid[:31], index=False)
    print("\nWROTE",out)
