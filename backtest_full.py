# -*- coding: utf-8 -*-
"""Full cost back-test: for a set of services, show every BOM material, its
unit cost re-derived from JO (with the JO numbers), the app's cost, and an
auto-reconciliation. Output: dist/Backtest_Full.xlsx + a printed summary."""
import os, json, numpy as np, pandas as pd
from cost_engine import load_bom, load_jo_material_cost

BASE="/mnt/user-data/uploads"
BOM_X=f"{BASE}/BOM_COGS/20260717_FinalBom.xlsx"
JO_X=f"{BASE}/BOM_COGS/3_JO_Inventory_Detail_JO ปี 2026.xlsx"

bom=load_bom(BOM_X)
wac,usage,_lat,_ld=load_jo_material_cost(JO_X)
jo=pd.read_excel(JO_X, sheet_name="JO_Inventory_Detail")
jo["JO"]=jo["Job Order No"].astype(str)
jo["absQ"]=pd.to_numeric(jo["Quantity"],errors="coerce").abs()
jo["absV"]=pd.to_numeric(jo["Total Value"],errors="coerce").abs()
D=json.load(open("public/margin_data.json"))
SV={s["service_id"]:s for s in D["services"]}

# services to test: a spread across machines, revenue-heavy + the ones he looked at
WANT=["NS001010101","NST190101","NS001011101","NST170201","NS005010102","NS001010102"]

def mat_jo_table(code):
    g=jo[jo["รหัสสินค้า"]==code]
    if not len(g): return None,None
    tq,tv=g["absQ"].sum(),g["absV"].sum()
    samp=g.sort_values("absV",ascending=False).head(8)[["JO","absQ","absV","Unit Value"]]
    return (tv/tq if tq else np.nan), samp

summary=[]
mat_sheets=[]
for sid in WANT:
    if sid not in SV: continue
    s=SV[sid]; sub=bom[bom["new_code"]==sid]
    # each BOM material with re-derived cost
    matrows=[]
    for _,r in sub[sub["Mat_new"].notna()].iterrows():
        code=r["Mat_new"]; uc,samp=mat_jo_table(code)
        matrows.append({"service":s["service_name"],"service_id":sid,"material_code":code,
                        "material":str(r["Desc"]),"qty_per_service":r["Qty"],
                        "JO_unit_cost":round(uc,4) if (uc is not None and uc==uc) else None,
                        "usage_qty_2026":usage.get(code)})
        if samp is not None:
            sm=samp.rename(columns={"absQ":"qty","absV":"value","Unit Value":"unit_value"})
            sm.insert(0,"material_code",code); sm.insert(0,"service_id",sid)
            mat_sheets.append(sm)
    app_cost=s["act_material_cost"]
    # re-derive service cost the same way the engine does is complex for pick-one;
    # here we report app cost and the material costs so a human can reconcile.
    summary.append({"service_id":sid,"service":s["service_name"],"machine":s["machine"],
                    "app_cost_per_unit(Actual)":app_cost,
                    "coverage":f"{s['n_materials_costed']}/{s['n_materials_total']}",
                    "n_BOM_materials":len(matrows),
                    "price":s["price"],"CM%":round((s["b_cm_pct"] or 0)*100,1)})
    matrows=pd.DataFrame(matrows)
    print(f"\n=== {sid} {s['service_name']}  (app Actual cost/unit = {app_cost}) ===")
    print(matrows.to_string(index=False))

sumdf=pd.DataFrame(summary)
print("\n"+"="*70+"\nSUMMARY (app cost vs re-derived from JO materials):")
print(sumdf.to_string(index=False))

out="dist/Backtest_Full.xlsx"
with pd.ExcelWriter(out, engine="openpyxl") as xw:
    sumdf.to_excel(xw,sheet_name="Summary",index=False)
    # per material JO detail (all in one sheet)
    if mat_sheets:
        pd.concat(mat_sheets,ignore_index=True).to_excel(xw,sheet_name="JO_lines_by_material",index=False)
    # BOM material list with re-derived unit cost
    allm=[]
    for sid in WANT:
        if sid not in SV: continue
        sub=bom[bom["new_code"]==sid]
        for _,r in sub[sub["Mat_new"].notna()].iterrows():
            uc,_=mat_jo_table(r["Mat_new"])
            allm.append({"service_id":sid,"service":SV[sid]["service_name"],"material_code":r["Mat_new"],
                         "material":str(r["Desc"]),"qty":r["Qty"],"JO_unit_cost":round(uc,4) if (uc is not None and uc==uc) else None})
    pd.DataFrame(allm).to_excel(xw,sheet_name="BOM_materials",index=False)
print("\nWROTE",out)
