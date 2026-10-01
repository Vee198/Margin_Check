# -*- coding: utf-8 -*-
"""Detailed reconciliation: engine vs the previous Finance model (Q2 Peak), read
DIRECTLY from the workbook with a per-block self-check.

Per block (anchored on a "Cost" cell, everything in the same column):
  Revenue (amount col) · cost lines: label | rate(+formula) | amount · stated CM.
  SELF-CHECK: revenue - sum(amount) must equal stated CM (±1฿), else the block is
  marked 'extraction unreliable' and excluded from CM comparison.
Sheets: 4_Summary · 1_UnitCost · 2_Fees · 3_BlockCM · 5_Blocks_raw
"""
import re, json, numpy as np, pandas as pd, openpyxl
from openpyxl.utils import get_column_letter as CL

F="/mnt/user-data/uploads/BOM_COGS/Q2 - Y2025 Peak (1).xlsx"
fm=pd.read_csv("fee_master.csv"); D=json.load(open("public/margin_data.json")); SV=D["services"]
def norm(x): return re.sub(r"[^a-z0-9ก-๙]","",str(x).lower())
def ent(lab):
    m=re.search(r"\((.*?)\)",str(lab)); return m.group(1).strip() if m else ""
def isnum(x): return isinstance(x,(int,float)) and not isinstance(x,bool)

# ---------- engine unit cost per Q2 entity (clean services only) ----------
fm["ent"]=fm["source"].str.replace("^Q2:","",regex=True)
ent2mach={}
for _,r in fm[fm.source!="default"].iterrows(): ent2mach.setdefault(norm(r.ent),[]).append(r.machine)
clean={}
for s in SV:
    if (s["machine"] and s["act_material_cost"] and s["revenue"] and s["data_flag"]=="ok"
        and s["cost_tier"] in ("full","partial")):
        clean.setdefault(s["machine"],[]).append(s)
def engine_unit(entity):
    svcs=[s for m in ent2mach.get(norm(entity),[]) for s in clean.get(m,[])]
    if not svcs: return None,None,0
    w=sum(s["revenue"] for s in svcs)
    return (round(sum(s["act_material_cost"]*s["revenue"] for s in svcs)/w,4),
            max(svcs,key=lambda s:s["revenue"])["service_name"],len(svcs))

# ---------- read Q2 blocks directly ----------
wbv=openpyxl.load_workbook(F,read_only=True,data_only=True)
wbf=openpyxl.load_workbook(F,read_only=True,data_only=False)
blocks=[]
for ws in wbv.worksheets:
    gv=[list(r) for r in ws.iter_rows(values_only=True)]
    gf=[list(r) for r in wbf[ws.title].iter_rows(values_only=True)]
    H=len(gv)
    G=lambda r,c:(gv[r][c] if 0<=r<H and 0<=c<len(gv[r]) else None)
    GF=lambda r,c:(gf[r][c] if 0<=r<len(gf) and 0<=c<len(gf[r]) else None)
    for ri in range(H):
        for ci,v in enumerate(gv[ri]):
            if not (isinstance(v,str) and v.strip()=="Cost"): continue
            # block name & revenue (same column, above)
            name="";rev=None
            for k in range(ri-1,max(-1,ri-12),-1):
                c=G(k,ci)
                if isinstance(c,str) and c.strip()=="Revenue" and rev is None:
                    rev=G(k,ci+2) if isnum(G(k,ci+2)) else (G(k,ci+1) if isnum(G(k,ci+1)) else None)
                elif isinstance(c,str) and c.strip() and not c.strip().startswith(("-","−")) and c.strip()!="Revenue" and not name:
                    name=c.strip()
            lines=[];cm=None
            for k in range(ri+1,min(H,ri+24)):
                c=G(k,ci)
                if isinstance(c,str) and "Contribution" in c:
                    cm=G(k,ci+2) if isnum(G(k,ci+2)) else (G(k,ci+1) if isnum(G(k,ci+1)) else None); break
                if isinstance(c,str) and c.strip().startswith(("-","−")):
                    lines.append({"label":" ".join(c.split()),"rate":G(k,ci+1),"rate_f":GF(k,ci+1),
                                  "amount":G(k,ci+2),"cell":f"{CL(ci+1)}{k+1}"})
            if rev is None or cm is None or not lines: continue
            tot=sum(float(l["amount"]) for l in lines if isnum(l["amount"]))
            ok=abs(float(rev)-tot-float(cm))<1.0
            blocks.append({"sheet":ws.title,"block":name,"anchor":f"{CL(ci+1)}{ri+1}","revenue":float(rev),
                           "stated_cm":float(cm),"sum_lines":round(tot,2),"selfcheck":ok,"lines":lines})
B=pd.DataFrame(blocks)
print(f"blocks found {len(B)} | pass self-check {B.selfcheck.sum()} | fail {(~B.selfcheck).sum()}")

# ---------- 1) unit-cost reconciliation (from inventory lines, rate cell) ----------
urows=[]
for b in blocks:
    for l in b["lines"]:
        if not l["label"].lower().lstrip("-− ").startswith("inventory"): continue
        e=ent(l["label"]); rate=l["rate"]
        if not e or not isnum(rate) or rate<1: continue
        f=str(l["rate_f"] or ""); has107="1.07" in f.replace(" ","")
        urows.append({"entity":e,"sheet":b["sheet"],"block":b["block"],"cell":l["cell"],
                      "q2_rate":float(rate),"q2_rate_raw":float(rate)/1.07 if has107 else float(rate),
                      "x1.07_in_formula":has107,"rate_formula":f[:40]})
U=pd.DataFrame(urows)
uc=[]
for e,g in U.groupby("entity"):
    eu,top,n=engine_unit(e); q2=float(g["q2_rate_raw"].median())
    pct=None if (eu is None or not q2) else (eu-q2)/q2*100
    verdict=("no engine data" if eu is None else "q2 unit=0" if pct is None else "✓ <1%" if abs(pct)<1
             else "≈ <5%" if abs(pct)<5 else "~ <15%" if abs(pct)<15 else "⚠ >15% (unit basis?)")
    uc.append({"q2_entity":e,"n_blocks":len(g),"q2_unit_raw":round(q2,4),"q2_min":round(g.q2_rate_raw.min(),4),
               "q2_max":round(g.q2_rate_raw.max(),4),"any_x1.07":bool(g["x1.07_in_formula"].any()),
               "formula_sample":g["rate_formula"].iloc[0],"engine_unit":eu,"engine_top_service":top,
               "engine_n_clean_services":n,"diff_pct":None if pct is None else round(pct,2),"verdict":verdict,
               "note":("" if pct is None else "หน่วยน่าจะต่างกัน (ขวด/ไซริงค์ vs หน่วยบริการใน BOM) — ต้อง map หน่วยก่อนเทียบ" if abs(pct)>50
                       else "JO actual ต่ำกว่าตัวเลขตั้งในไฟล์ (ไฟล์ใช้ค่ากลมๆ/ราคาเก่า)" if pct<-5
                       else "JO actual สูงกว่าตัวเลขตั้งในไฟล์" if pct>5 else "ใกล้เคียง")})
UC=pd.DataFrame(uc).sort_values("n_blocks",ascending=False)

# ---------- 2) fee reconciliation ----------
COL={"DF":"df_pct","%DF":"df_pct","OTHERS":"others_pct","TF":"tf","NURSE":"nurse","COMMISSION":"commission",
     "COMM":"commission","PT":"pt","AGENCY":"agency","ดูแล":"ดูแล","REV SHARE":"rev_share"}
frows=[]
for b in blocks:
    for l in b["lines"]:
        core=re.sub(r"\s*\(.*?\)","",l["label"]).strip(" -−").upper()
        if core.startswith("INVENTORY") or core not in COL: continue
        e=ent(l["label"]) or b["sheet"]
        ms=ent2mach.get(norm(e),[]) or ent2mach.get(norm(b["sheet"]),[])
        row=fm[fm.machine.isin(ms)].head(1)
        rate=l["rate"]; amt=l["amount"]
        if isnum(rate) and 0<rate<1: q2v,kind=float(rate)*100,"%"
        elif isnum(rate) and rate>=1: q2v,kind=float(rate),"฿/unit"
        elif isnum(amt): q2v,kind=float(amt),"amount"
        else: q2v,kind=None,"?"
        fv=None
        if len(row):
            v=row.iloc[0][COL[core]]; fv=None if pd.isna(v) else float(v)
        match=("n/a" if fv is None or q2v is None or kind=="amount" else "✓" if abs(fv-q2v)<1e-6 else "✗")
        frows.append({"sheet":b["sheet"],"block":b["block"],"cell":l["cell"],"component":core,"label":l["label"],
                      "entity":e,"kind":kind,"q2_value":q2v,"fee_master":fv,"match":match,"mapped_machine":ms[0] if ms else ""})
FR=pd.DataFrame(frows)

# ---------- 3) block CM (self-checked blocks only) ----------
brows=[]
for b in blocks:
    rev=b["revenue"]; 
    if not b["selfcheck"] or not rev: continue
    eng_inv=q2_inv=0.0; mapped=unmapped=0; drivers=[]
    for l in b["lines"]:
        if not l["label"].lower().lstrip("-− ").startswith("inventory"): continue
        amt=float(l["amount"]) if isnum(l["amount"]) else 0.0; q2_inv+=amt
        e=ent(l["label"]); rate=l["rate"]
        eu,_,_=engine_unit(e) if e else (None,None,0)
        if eu is not None and isnum(rate) and rate>=1:
            qty=amt/float(rate)                      # Q2's implied quantity
            raw=float(rate)/1.07 if "1.07" in str(l["rate_f"] or "") else float(rate)
            eng_inv+=eu*qty; mapped+=1
            drivers.append(f"{e}: {raw:,.2f}→{eu:,.2f}/u ×{qty:g}")
        else: eng_inv+=amt; unmapped+=1
    fees=rev-q2_inv-b["stated_cm"]
    cm_eng=rev-eng_inv-fees; d=(cm_eng-b["stated_cm"])/rev*10000
    brows.append({"sheet":b["sheet"],"block":b["block"],"anchor":b["anchor"],"revenue":rev,
        "q2_inventory":round(q2_inv,2),"q2_fees":round(fees,2),"q2_CM":round(b["stated_cm"],2),"q2_CM%":round(b["stated_cm"]/rev*100,2),
        "engine_inventory":round(eng_inv,2),"CM_engine":round(cm_eng,2),"CM%_engine":round(cm_eng/rev*100,2),
        "delta_bps":round(d),"inv_mapped":mapped,"inv_unmapped":unmapped,"driver":" | ".join(drivers)[:120],
        "verdict":("no map" if mapped==0 else "✓ <50bps" if abs(d)<50 else "≈ <200bps" if abs(d)<200 else "⚠ >200bps")})
BK=pd.DataFrame(brows)

summ=pd.DataFrame({"metric":[
 "blocks found","  pass self-check (rev-Σcost=CM)","  FAIL self-check (excluded)",
 "unit-cost entities","  ✓ <1%","  ≈ <5%","  ~ <15%","  ⚠ >15% (unit basis?)","  no engine data",
 "fee lines","  ✓ match","  ✗ mismatch","  n/a",
 "CM blocks compared","  ✓ <50bps","  ≈ <200bps","  ⚠ >200bps","  no map"],
 "count":[len(B),int(B.selfcheck.sum()),int((~B.selfcheck).sum()),
 len(UC),(UC.verdict.str.startswith("✓")).sum(),(UC.verdict.str.startswith("≈")).sum(),(UC.verdict.str.startswith("~")).sum(),
 (UC.verdict.str.startswith("⚠")).sum(),(UC.verdict=="no engine data").sum(),
 len(FR),(FR.match=="✓").sum(),(FR.match=="✗").sum(),(FR.match=="n/a").sum(),
 len(BK),(BK.verdict.str.startswith("✓")).sum(),(BK.verdict.str.startswith("≈")).sum(),(BK.verdict.str.startswith("⚠")).sum(),(BK.verdict=="no map").sum()]})
raw=B.drop(columns=["lines"]).copy()
with pd.ExcelWriter("dist/Backtest_Detail.xlsx",engine="openpyxl") as xw:
    summ.to_excel(xw,sheet_name="4_Summary",index=False)
    UC.to_excel(xw,sheet_name="1_UnitCost",index=False)
    FR.to_excel(xw,sheet_name="2_Fees",index=False)
    BK.sort_values("delta_bps",key=abs,ascending=False).to_excel(xw,sheet_name="3_BlockCM",index=False)
    raw.to_excel(xw,sheet_name="5_Blocks_raw",index=False)
print(summ.to_string(index=False))
print("\n=== 1_UnitCost ===")
print(UC[["q2_entity","n_blocks","q2_unit_raw","any_x1.07","engine_unit","diff_pct","verdict"]].head(22).to_string(index=False))
print("\n=== 3_BlockCM (mapped, by |delta|) ===")
print(BK[BK.verdict!="no map"].sort_values("delta_bps",key=abs,ascending=False)[["sheet","block","revenue","q2_CM%","CM%_engine","delta_bps","verdict","driver"]].head(14).to_string(index=False))
