# -*- coding: utf-8 -*-
"""Seed unit_map.csv — repairs unit-basis mismatches between how the BOM costs a
service and how Revones prices it (the review_unit flag).

Two repair modes:
  divide   : service is SOLD per unit/shot but the BOM books the whole pack
             (Botox "1 Unit" ← 100-unit vial; Thermage "900 shot" ← 1 tip).
             divisor = pack size parsed from the SERVICE name (the last "N unit/shot").
  pick_one : the BOM lists alternative consumables as additive (e.g. CS ELITE
             card 30CY AND 50CY) so cost is double-counted; treat as choose-one.
Everything else is written with apply=N for human review (applicators/fibers
may legitimately be single-use and expensive).
Veerachai edits this file; build_margin_data.py applies rows with apply=Y.
"""
import re, json, os, pandas as pd
BASE=os.path.dirname(os.path.abspath(__file__))
D=json.load(open(f"{BASE}/public/margin_data.json")); M=D["materials"]
PACK=re.compile(r"(\d[\d,]*)\s*(units?|u\b|ยูนิต|shots?|sh\b|lines?|cc\b|ml\b)",re.I)
rows=[]
for s in D["services"]:
    if s["data_flag"]!="review_unit": continue
    name=s["service_name"] or ""; mats=[]
    for b in (s["bom_detail"] or []):
        for c in (b.get("codes") or []): mats.append((c,(M.get(c,{}) or {}).get("name") or b.get("desc") or ""))
    matnames=" | ".join(f"{c} {n}" for c,n in mats[:3])
    nums=[int(m.group(1).replace(",","")) for m in PACK.finditer(name)]
    pack=max(nums) if nums else None
    card_codes=[c for c,n in mats if "ELITE CARD" in n.upper()]
    if len(card_codes)>=2:
        mode,div,apply,reason="pick_one",None,"Y","BOM รวม CS ELITE card 30CY+50CY เป็นบวกทั้งคู่ → ควรเลือก 1 (JO คิดต่อ cycle อยู่แล้ว ≈3,850 ตรง Q2 3,857)"
    elif pack and pack>1:
        mode,div,apply,reason="divide",pack,"Y",f"ขายต่อหน่วย (Revones นับ {pack} หน่วย) แต่ BOM ลงทั้งแพ็ก → หาร {pack}"
    else:
        mode,div,apply,reason="divide",None,"N","ตรวจสอบเอง: applicator/fiber อาจใช้ครั้งเดียวจริง หรือราคาขายต่ำผิดปกติ"
    rows.append({"service_id":s["service_id"],"service_name":name,"machine":s["machine"],
                 "price_per_unit":round(s["price"],2),"cost_before":round(s["act_material_cost"],2),
                 "cost_ratio_before":s["cost_ratio"],"materials":matnames[:120],
                 "mode":mode,"divisor":div,"apply":apply,"reason":reason,"revenue":round(s["revenue"] or 0)})
df=pd.DataFrame(rows).sort_values("revenue",ascending=False)
df.to_csv(f"{BASE}/unit_map.csv",index=False,encoding="utf-8-sig")
ap=df["apply"]=="Y"; md=df["mode"]
print(f"unit_map.csv: {len(df)} rows | apply=Y: {int(ap.sum())} (divide {int((ap&(md=='divide')).sum())}, pick_one {int((ap&(md=='pick_one')).sum())}) | review: {int((~ap).sum())}")
print(df[["service_id","service_name","cost_before","mode","divisor","apply"]].head(30).to_string(index=False))
