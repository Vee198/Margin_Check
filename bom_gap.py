# -*- coding: utf-8 -*-
"""
bom_gap.py — "BOM ที่เห็นจริง" (observed BOM) จาก JO ที่มีบริการเดียว + รายการช่องว่างเทียบ BOM

หลักการ: JO ที่ Revones บันทึกว่ามี ServiceID เดียว (≈85k JO ในปี 2026) → ทุกรายการที่เบิกใน JO นั้น
เป็นของบริการนั้นแน่นอน จึงนับได้ว่าแต่ละวัสดุโผล่ในกี่ % ของ JO, เบิกกี่ชิ้นต่อ JO และต่อหน่วยที่ขาย
  share ≥ GAP_SHARE  และไม่อยู่ใน BOM  → "เบิกจริงแต่ไม่อยู่ใน BOM"  (เจ้าของกดบันทึกเข้า bom_overrides.csv ได้)
  อยู่ใน BOM แต่ share < UNUSED_SHARE (และ JO ≥ 20) → "อยู่ใน BOM แต่แทบไม่เคยเบิก"
qty_per_unit = Σqty ÷ Σหน่วยที่ขาย (ServedSessionConvert) — เป็นหน่วย "ต่อ 1 หน่วยขาย" ตรงกับที่ engine ใช้ทันที
(Dressing Set บน Botox (U): 0.0146/ยูนิต = 1 ชุดต่อ ~68 ยูนิต)
"""
import pandas as pd
from jo_io import read_jo
import numpy as np

GAP_SHARE = 0.50       # owner decision 2026-09-04
UNUSED_SHARE = 0.10
MIN_JO = 5             # ต้องมี JO บริการเดียวอย่างน้อยเท่านี้จึงเชื่อถือ
TOP_ITEMS = 15


def observed_bom(jo_path, rev_ok, jo=None):
    """rev_ok: Revones revenue rows (Joborderno, ServiceID, sess). Returns
    {service_id: {"n_jo": N, "items": [{code, name, uom, n_jo, share, qty_per_jo, qty_per_unit}]}}"""
    if jo is None:
        jo = read_jo(jo_path, usecols=["Job Order No", "รหัสสินค้า", "ชื่อสินค้า (Product)", "หน่วย", "Quantity"])
    jo = jo.copy()
    jo["q"] = pd.to_numeric(jo["Quantity"], errors="coerce").abs()
    jo = jo[jo["q"] > 0]
    r = rev_ok[["Joborderno", "ServiceID", "sess"]].copy()
    nsvc = r.groupby("Joborderno")["ServiceID"].nunique()
    single = nsvc[nsvc == 1].index
    rs = (r[r["Joborderno"].isin(single)].groupby(["Joborderno", "ServiceID"])["sess"].sum()
            .reset_index())
    rs = rs[rs["sess"] > 0]
    m = jo.merge(rs, left_on="Job Order No", right_on="Joborderno", how="inner")
    if m.empty:
        return {}
    njo = m.groupby("ServiceID")["Job Order No"].nunique()
    sess_by_svc = rs.groupby("ServiceID")["sess"].sum()
    g = (m.groupby(["ServiceID", "รหัสสินค้า"])
           .agg(n_jo=("Job Order No", "nunique"), qty=("q", "sum"),
                name=("ชื่อสินค้า (Product)", "first"), uom=("หน่วย", "first"))
           .reset_index())
    g["share"] = g["n_jo"] / g["ServiceID"].map(njo)
    g["qty_per_jo"] = g["qty"] / g["n_jo"]
    g["qty_per_unit"] = g["qty"] / g["ServiceID"].map(sess_by_svc)
    out = {}
    for sid, x in g.groupby("ServiceID"):
        n = int(njo.get(sid, 0))
        if n < MIN_JO:
            continue
        x = x.sort_values(["share", "qty"], ascending=False).head(TOP_ITEMS)
        out[str(sid)] = {"n_jo": n, "items": [
            {"code": str(r["รหัสสินค้า"]), "name": str(r["name"]) if pd.notna(r["name"]) else "",
             "uom": str(r["uom"]) if pd.notna(r["uom"]) else "",
             "n_jo": int(r["n_jo"]), "share": round(float(r["share"]), 3),
             "qty_per_jo": round(float(r["qty_per_jo"]), 3),
             "qty_per_unit": round(float(r["qty_per_unit"]), 5)}
            for _, r in x.iterrows() if r["share"] >= 0.05]}
    return out


def flag_gaps(observed, records):
    """Annotate each observed item with status vs the service's BOM/overrides; return gap rows for Excel."""
    by_id = {s["service_id"]: s for s in records}
    gap_missing, gap_unused = [], []
    for sid, ob in observed.items():
        s = by_id.get(sid)
        if not s:
            continue
        det = s.get("bom_detail") or []
        bom_codes = {c for b in det for c in (b.get("codes") or [])}
        ovr_codes = {c for b in det if b.get("override") for c in (b.get("codes") or [])}
        seen = set()
        for it in ob["items"]:
            c = it["code"]; seen.add(c)
            if c in ovr_codes:
                it["status"] = "override"
            elif c in bom_codes:
                it["status"] = "in_bom"
            elif it["share"] >= GAP_SHARE:
                it["status"] = "missing"
                gap_missing.append({"service_id": sid, "service_name": s["service_name"], "machine": s.get("machine"),
                                    "revenue": s.get("revenue"), "single_jo": ob["n_jo"],
                                    "material_code": c, "material_name": it["name"], "uom": it["uom"],
                                    "share_of_jo": it["share"], "qty_per_jo": it["qty_per_jo"],
                                    "qty_per_unit": it["qty_per_unit"]})
            else:
                it["status"] = "rare"
        s["observed"] = ob
        if ob["n_jo"] >= 20:
            share_of = {it["code"]: it["share"] for it in ob["items"]}
            for b in det:
                for c in (b.get("codes") or []):
                    sh = share_of.get(c, 0.0)
                    if sh < UNUSED_SHARE and b["type"] == "fixed":
                        gap_unused.append({"service_id": sid, "service_name": s["service_name"], "machine": s.get("machine"),
                                           "single_jo": ob["n_jo"], "material_code": c, "material_desc": b.get("desc"),
                                           "share_of_jo": sh, "bom_cost": b.get("cost")})
    return gap_missing, gap_unused


def write_gap_xlsx(path, gap_missing, gap_unused, observed, records):
    by_id = {s["service_id"]: s for s in records}
    rows = []
    for sid, ob in observed.items():
        s = by_id.get(sid, {})
        for it in ob["items"]:
            rows.append({"service_id": sid, "service_name": s.get("service_name"), "single_jo": ob["n_jo"],
                         "material_code": it["code"], "material_name": it["name"], "uom": it["uom"],
                         "n_jo": it["n_jo"], "share_of_jo": it["share"], "qty_per_jo": it["qty_per_jo"],
                         "qty_per_unit": it["qty_per_unit"], "status": it.get("status")})
    with pd.ExcelWriter(path, engine="xlsxwriter") as xw:
        pd.DataFrame(gap_missing).sort_values(["revenue", "share_of_jo"], ascending=False).to_excel(
            xw, sheet_name="1_Missing_in_BOM", index=False) if gap_missing else pd.DataFrame().to_excel(xw, sheet_name="1_Missing_in_BOM")
        pd.DataFrame(gap_unused).to_excel(xw, sheet_name="2_InBOM_not_drawn", index=False)
        pd.DataFrame(rows).to_excel(xw, sheet_name="3_Observed_all", index=False)
        readme = pd.DataFrame({"note": [
            "1_Missing_in_BOM : วัสดุที่โผล่ใน ≥50% ของ JO บริการเดียว แต่ไม่อยู่ใน BOM → copy บรรทัดไปใส่ bom_overrides.csv (หรือกดบันทึกในแอป)",
            "2_InBOM_not_drawn: อยู่ใน BOM (แถว Fix) แต่โผล่ <10% ของ JO (เฉพาะบริการที่มี ≥20 JO) → BOM อาจเก่า/วัสดุเปลี่ยน",
            "3_Observed_all   : ทุกวัสดุที่เบิกจริงราย service (share ≥5%) พร้อม qty ต่อ JO และต่อหน่วยขาย",
            "qty_per_unit = Σqty ÷ Σหน่วยที่ขาย (ServedSessionConvert) — ใช้เป็น qty ใน bom_overrides.csv ได้เลย (หน่วยเดียวกับ engine)",
        ]})
        readme.to_excel(xw, sheet_name="README", index=False)
