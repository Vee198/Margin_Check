# -*- coding: utf-8 -*-
"""Build fee_master.csv — editable fee structure per machine.

Builds ON the previous Finance model (Q2 Peak): its STRUCTURE (which service
carries which fee) is the valuable part and is kept. Its NUMBERS are surfaced
with source + confidence and are fully editable — nothing is trusted blindly.

Key refinement over a naive read: a fee is attributed to the entity named in the
label's brackets ("- TF (CS Elite)" -> CS Elite, "- DF (Venus)" -> Venus), not to
the whole sheet. Without this, CoolSculpting would wrongly inherit Venus's DF.
"""
import re, difflib, json, os, pandas as pd

BASE=os.path.dirname(os.path.abspath(__file__))
fees=pd.read_excel(f"{BASE}/dist/Fee_Audit.xlsx",sheet_name="FEES_only")
D=json.load(open(f"{BASE}/public/margin_data.json"))

ALIAS={"PEOFHILO":"PROPHILO","MPT 4D Lift":"MPT","Longevity IV-Therapy":"S'Rene Longivity",
       "Coolsculpting ELITE":"CS Elite","Cool Sculpting":"CS Elite","Cool Elite":"CS Elite",
       "Pico Plus Laser":"Pico","Pico Plus":"Pico","Venus":"Venus"}
GLOBAL={"df_pct":12.0,"others_pct":10.0}
DF_NET_MACHINES={"Juvgen"}   # DF = df% × (revenue − inventory) — see comment below
EXTRA=["TF","NURSE","COMMISSION","PT","AGENCY","ดูแล","REV SHARE"]

fees["entity"]=fees["label"].map(lambda l:(re.search(r"\((.*?)\)",str(l)).group(1).strip()
                                           if re.search(r"\((.*?)\)",str(l)) else ""))
def norm(x): return re.sub(r"[^a-z0-9ก-๙]","",str(x).lower())

def pack(sub,scope):
    """collapse a set of fee rows into one fee profile"""
    out={"df_pct":None,"df_flat":None,"others_pct":None,"df_range":"","confidence":"none"}
    for e in EXTRA: out[e.lower().replace(" ","_")]=None
    d=sub[(sub.component_norm.isin(["DF","%DF"]))&(sub.kind=="% of revenue")]["rate_or_unit"].dropna()
    if len(d):
        out["df_pct"]=round(float(d.mode().iloc[0])*100,2)
        out["df_range"]=f"{d.min()*100:g}-{d.max()*100:g}"
        out["confidence"]="single" if d.nunique()==1 else "range"
    dfl=sub[(sub.component_norm.isin(["DF","%DF"]))&(sub.kind.isin(["flat/unit","amount only"]))]
    dflv=pd.concat([dfl["rate_or_unit"].dropna(),dfl["amount"].dropna()]) if len(dfl) else pd.Series(dtype=float)
    if len(dflv): out["df_flat"]=round(float(dflv.mode().iloc[0]),2)
    o=sub[(sub.component_norm=="OTHERS")&(sub.kind=="% of revenue")]["rate_or_unit"].dropna()
    if len(o): out["others_pct"]=round(float(o.mode().iloc[0])*100,2)
    for e in EXTRA:
        g=sub[sub.component_norm==e]
        v=g["rate_or_unit"].dropna()
        if not len(v): continue
        mult=100 if g["kind"].iloc[0]=="% of revenue" else 1
        out[e.lower().replace(" ","_")]=round(float(v.mode().iloc[0])*mult,2)
    out["scope"]=scope
    return out

# 1) entity-level profiles (precise)  2) sheet-level (fallback, excl. other entities)
ENT={}
for ename,sub in fees[fees.entity!=""].groupby("entity"):
    if len(sub)>=1: ENT[norm(ename)]=(ename,pack(sub,"entity"))
SHE={}
for sh,sub in fees.groupby("sheet"):
    own=sub[(sub.entity=="")|(sub.entity.map(norm)==norm(sh))]
    SHE[norm(sh)]=(sh,pack(own if len(own) else sub,"sheet"))

rev={}
for s in D["services"]:
    if s["machine"]: rev[s["machine"]]=rev.get(s["machine"],0)+(s["revenue"] or 0)

def lookup(m):
    key=ALIAS.get(m,m); n=norm(key)
    for TBL,kind in ((ENT,"entity"),(SHE,"sheet")):
        if n in TBL: return TBL[n]
        for k,v in TBL.items():
            if k and (k in n or n in k) and min(len(k),len(n))>=4: return v
        g=difflib.get_close_matches(n,list(TBL),n=1,cutoff=0.85)
        if g: return TBL[g[0]]
    return None

rows=[]
for m in sorted({s["machine"] for s in D["services"] if s["machine"]}):
    r={"machine":m,"revenue":round(rev.get(m,0))}
    hit=lookup(m)
    if hit:
        name,prof=hit
        r.update(prof); r["source"]=f"Q2:{name}"
    else:
        r.update({"df_pct":None,"df_flat":None,"others_pct":None,"df_range":"","confidence":"none","scope":"default"})
        for e in EXTRA: r[e.lower().replace(" ","_")]=None
        r["source"]="default"
    if r["df_pct"] is None and r["source"]=="default": r["df_pct"]=GLOBAL["df_pct"]
    if r["others_pct"] is None: r["others_pct"]=GLOBAL["others_pct"]
    r["verified"]="N"
    # DF basis: Q2 audit 2026-09-10 (scratch df_net_audit) — only the Juvgen sheet computes DF on revenue NET of
    # inventory (=($F$6-$F10-$F11)*$E$12); every other DF line is rate × revenue (allocation-share formulas like
    # =(Z8/SUM(Z8:Z9))*Z5*Y10 are revenue splits, not net). Owner can flip per machine in the app's fee tab.
    r["df_net"]="Y" if r["machine"] in DF_NET_MACHINES else "N"
    rows.append(r)
df=pd.DataFrame(rows).sort_values("revenue",ascending=False)
cols=["machine","revenue","source","scope","confidence","verified","df_pct","df_flat","df_range","others_pct",
      "tf","nurse","commission","pt","agency","ดูแล","rev_share","df_net"]
df=df[[c for c in cols if c in df.columns]]
df.to_csv(f"{BASE}/fee_master.csv",index=False,encoding="utf-8-sig")
tot=df.revenue.sum() or 1
print(f"machines {len(df)} | อ้างอิง Q2 ได้ {(df.source!='default').sum()} "
      f"({df[df.source!='default'].revenue.sum()/tot*100:.1f}% ของรายได้) | "
      f"entity-level {(df.scope=='entity').sum()} · sheet-level {(df.scope=='sheet').sum()} · default {(df.scope=='default').sum()}")
show=["machine","revenue","source","scope","confidence","df_pct","others_pct","tf","commission"]
print("\n"+df.head(14)[show].to_string(index=False))
for k in ["Coolsculpting ELITE","Cool Sculpting","Ulthera","Oligio"]:
    row=df[df.machine==k]
    if len(row): print("\nCHECK",k,":",row[show].to_dict("records")[0])
