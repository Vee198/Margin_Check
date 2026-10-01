# -*- coding: utf-8 -*-
"""Audit every cost block in "Q2 - Y2025 Peak" and extract its fee structure:
which service/package has DF / TF / Nurse / Commission / PT / Agency / Others,
as % of revenue or flat baht. Output: dist/Fee_Audit.xlsx"""
import re, collections, pandas as pd, openpyxl
from openpyxl.utils import get_column_letter as CL

F="/mnt/user-data/uploads/BOM_COGS/Q2 - Y2025 Peak (1).xlsx"
wbv=openpyxl.load_workbook(F,read_only=True,data_only=True)
wbf=openpyxl.load_workbook(F,read_only=True,data_only=False)
def isnum(x): return isinstance(x,(int,float)) and not isinstance(x,bool)

rows=[]
for ws in wbv.worksheets:
    wsf=wbf[ws.title]
    gv=[list(r) for r in ws.iter_rows(values_only=True)]
    gf=[list(r) for r in wsf.iter_rows(values_only=True)]
    H=len(gv)
    for ri in range(H):
        for ci,v in enumerate(gv[ri]):
            if not (isinstance(v,str) and v.strip()=="Cost"): continue
            # block name: nearest non-empty text above in same column
            name=""
            for k in range(ri-1,max(-1,ri-14),-1):
                c=gv[k][ci] if ci<len(gv[k]) else None
                if isinstance(c,str) and c.strip() and not c.strip().startswith("-") \
                   and c.strip() not in ("Revenue","Cost"):
                    name=c.strip(); break
            # revenue of the block
            rev=None
            for k in range(max(0,ri-10),ri):
                c=gv[k][ci] if ci<len(gv[k]) else None
                if isinstance(c,str) and c.strip()=="Revenue":
                    for kk in (2,1,3):
                        cand=gv[k][ci+kk] if ci+kk<len(gv[k]) else None
                        if isnum(cand): rev=cand; break
            # walk down collecting cost lines
            for k in range(ri+1,min(H,ri+22)):
                c=gv[k][ci] if ci<len(gv[k]) else None
                if isinstance(c,str) and "Contribution" in c: break
                if not (isinstance(c,str) and (c.strip().startswith("-") or c.strip().startswith("−"))): continue
                lab=" ".join(c.split())
                core=re.sub(r"\s*\(.*?\)","",lab).strip(" -−")
                rate=gv[k][ci+1] if ci+1<len(gv[k]) else None
                amt =gv[k][ci+2] if ci+2<len(gv[k]) else None
                fam =gf[k][ci+2] if k<len(gf) and ci+2<len(gf[k]) else None
                if isnum(rate) and 0<rate<1: kind,val="% of revenue",rate
                elif isnum(rate) and rate>=1: kind,val="flat/unit",rate
                elif isnum(amt): kind,val="amount only",amt
                else: kind,val="?",None
                rows.append({"sheet":ws.title,"block":name,"cell":f"{CL(ci+1)}{k+1}",
                    "component":core,"label":lab,"kind":kind,
                    "rate_or_unit":val,"amount":amt if isnum(amt) else None,
                    "revenue":rev,"formula":str(fam) if fam is not None else ""})
df=pd.DataFrame(rows)
df=df[df["component"]!=""]
# fee components only (exclude Inventory)
fees=df[~df["component"].str.lower().str.startswith("inventory")].copy()
fees["component_norm"]=fees["component"].str.upper().str.replace("COMM$","COMMISSION",regex=True)
piv=(fees.groupby(["sheet","component_norm","kind","rate_or_unit"])
        .size().reset_index(name="n").sort_values(["sheet","component_norm"]))
import os; os.makedirs("dist",exist_ok=True)
with pd.ExcelWriter("dist/Fee_Audit.xlsx",engine="openpyxl") as xw:
    df.to_excel(xw,sheet_name="ALL_cost_lines",index=False)
    fees.to_excel(xw,sheet_name="FEES_only",index=False)
    piv.to_excel(xw,sheet_name="Fee_by_sheet",index=False)
print("cost lines captured:",len(df),"| fee lines:",len(fees),"| blocks:",df['block'].nunique())
print("\nFEE TYPES SUMMARY (component x kind):")
print(fees.groupby(["component_norm","kind"]).size().sort_values(ascending=False).head(20).to_string())
print("\nWROTE dist/Fee_Audit.xlsx")
