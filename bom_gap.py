# -*- coding: utf-8 -*-
"""
bom_gap.py — "BOM ที่เห็นจริง" (observed BOM) จาก JO ที่มีบริการเดียว + รายการช่องว่างเทียบ BOM

หลักการ: JO ที่ Revones บันทึกว่ามี ServiceID เดียว (≈85k JO ในปี 2026) → ทุกรายการที่เบิกใน JO นั้น
เป็นของบริการนั้นแน่นอน จึงนับได้ว่าแต่ละวัสดุโผล่ในกี่ % ของ JO, เบิกกี่ชิ้นต่อ JO และต่อหน่วยที่ขาย
  share ≥ GAP_SHARE  และไม่อยู่ใน BOM  → "เบิกจริงแต่ไม่อยู่ใน BOM"  (เจ้าของกดบันทึกเข้า bom_overrides.csv ได้)
  อยู่ใน BOM แต่ share < UNUSED_SHARE (และ JO ≥ 20) → "อยู่ใน BOM แต่แทบไม่เคยเบิก"
qty_per_unit = Σqty ÷ Σหน่วยที่ขาย (ServedSessionConvert) ของ JO ที่มีข้อมูล stock เท่านั้น (แก้ 2026-10-22: เดิมหารด้วยทุก JO รวมปี 2025 → ต่ำกว่าจริง ~2 เท่า)
val_per_unit = Σ|มูลค่าเบิก| ÷ Σหน่วยที่ขาย (฿ ที่ Odoo ตัด stock จริง) — ใช้จัดอันดับรายการที่แพง + แสดงเมื่อไม่มีราคาสินค้า
รายการที่แสดง: ทุกแถวที่ share ≥ GAP_SHARE (ไม่ตัดอีกแล้ว — เดิม top15 ตาม share ทำให้เข็ม ฿4,392 ที่เบิก 53% หลุด) + แถวหายากที่ ฿ สูงสุด — เป็นหน่วย "ต่อ 1 หน่วยขาย" ตรงกับที่ engine ใช้ทันที
(Dressing Set บน Botox (U): 0.0146/ยูนิต = 1 ชุดต่อ ~68 ยูนิต)
"""
import pandas as pd
from jo_io import read_jo
import numpy as np

GAP_SHARE = 0.50       # owner decision 2026-09-04
UNUSED_SHARE = 0.10
MIN_JO = 5             # ต้องมี JO บริการเดียวอย่างน้อยเท่านี้จึงเชื่อถือ
TOP_ITEMS = 15         # extra "rare" rows kept besides the gap rows (ranked by ฿ impact, not by share)
MAX_ITEMS = 45         # hard cap per service (gap rows alone can never be cut below this)


def observed_bom(jo_path, rev_ok, jo=None):
    """rev_ok: Revones revenue rows (Joborderno, ServiceID, sess). Returns
    {service_id: {"n_jo": N, "items": [{code, name, uom, n_jo, share, qty_per_jo, qty_per_unit}]}}"""
    if jo is None:
        jo = read_jo(jo_path, usecols=["Job Order No", "รหัสสินค้า", "ชื่อสินค้า (Product)", "หน่วย", "Quantity", "Total Value"])
    jo = jo.copy()
    jo["q"] = pd.to_numeric(jo["Quantity"], errors="coerce").abs()
    # ฿ drawn (Odoo stock-move value) — used to rank rare items by money, so a costly item is never hidden by a cheap one
    jo["val"] = (pd.to_numeric(jo["Total Value"], errors="coerce").abs().fillna(0.0)
                 if "Total Value" in jo.columns else 0.0)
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
    # denominator = sessions of the JOs that actually have stock lines in the JO_Inventory file(s). It used to be ALL
    # single-service JOs in Revones; the inventory workbook only covers 2026, so every 2025 JO (no stock data at all)
    # inflated the denominator and qty_per_unit / ฿ per unit came out ~2x too LOW (Long Hair Transplant FUE: 176 JOs in
    # the file, 367 sessions counted -> Punch Needle 0.27/unit instead of 0.56). Same population as `share` now.
    in_inv = set(m["Job Order No"].unique())
    sess_by_svc = rs[rs["Joborderno"].isin(in_inv)].groupby("ServiceID")["sess"].sum()
    g = (m.groupby(["ServiceID", "รหัสสินค้า"])
           .agg(n_jo=("Job Order No", "nunique"), qty=("q", "sum"), val=("val", "sum"),
                name=("ชื่อสินค้า (Product)", "first"), uom=("หน่วย", "first"))
           .reset_index())
    g["share"] = g["n_jo"] / g["ServiceID"].map(njo)
    g["qty_per_jo"] = g["qty"] / g["n_jo"]
    g["qty_per_unit"] = g["qty"] / g["ServiceID"].map(sess_by_svc)
    g["val_per_unit"] = g["val"] / g["ServiceID"].map(sess_by_svc)
    out = {}
    for sid, x in g.groupby("ServiceID"):
        n = int(njo.get(sid, 0))
        if n < MIN_JO:
            continue
        # 2026-10-22 (owner: Long Hair Transplant FUE cost ฿1,035 instead of ~฿6,800 — the ฿4,392 Punch Needle,
        # drawn in 53 % of JOs, was missing): the old code kept only the TOP 15 rows by SHARE, so any costly
        # material drawn in ~50 % of JOs fell off the list behind 15 cheap ones (gauze, gloves, saline …) and was
        # never flagged. Now EVERY row with share ≥ GAP_SHARE is kept (they are the gap candidates), plus the rare
        # rows with the biggest ฿ impact per unit sold; the table is still shown sorted by share.
        x = x[x["share"] >= 0.05]
        core = x[x["share"] >= GAP_SHARE].sort_values(["share", "qty"], ascending=False).head(MAX_ITEMS)
        rest = x[x["share"] < GAP_SHARE].sort_values(["val_per_unit", "share"], ascending=False)
        rest = rest.head(max(5, min(TOP_ITEMS, MAX_ITEMS - len(core))))
        x = pd.concat([core, rest]).sort_values(["share", "qty"], ascending=False)
        out[str(sid)] = {"n_jo": n, "items": [
            {"code": str(r["รหัสสินค้า"]), "name": str(r["name"]) if pd.notna(r["name"]) else "",
             "uom": str(r["uom"]) if pd.notna(r["uom"]) else "",
             "n_jo": int(r["n_jo"]), "share": round(float(r["share"]), 3),
             "qty_per_jo": round(float(r["qty_per_jo"]), 3),
             "qty_per_unit": round(float(r["qty_per_unit"]), 5),
             "val_per_unit": round(float(r["val_per_unit"]), 2)}
            for _, r in x.iterrows()]}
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
                                    "qty_per_unit": it["qty_per_unit"], "val_per_unit": it.get("val_per_unit")})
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
                         "qty_per_unit": it["qty_per_unit"], "val_per_unit": it.get("val_per_unit"),
                         "status": it.get("status")})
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
