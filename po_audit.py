# -*- coding: utf-8 -*-
"""po_audit.py -> output/PO_Audit_<date>.xlsx  — review of EVERY product's Odoo purchase price used by SLC Margin Studio.

Owner 2026-11-13 ("เช็คอย่างละเอียด และ Review Product ทุกตัวใน odoo ใหม่ให้หมด"), after MPT 4D Lift showed ฿3.09 instead of ฿4.48.
Reads data/odoo/purchase_lines.csv (the same pull build_purchase.py uses), public/purchase_price.json (what the app reads) and
public/margin_data.json (JO prices, BOM). Re-run after `.\\RUN.bat odoo`:  py po_audit.py

Sheets
  สรุป              counts per check + how to read
  ทุกสินค้า          one row per product the app can price from Odoo: JO latest, PO latest (ex / incl), PO ref, date, vendor,
                    normal price (median of other POs ±365 d), latest vs normal, PO ÷ JO, flags
  1_PO_พร้อมเครื่อง  machine-bundle PO × product, excluded from the price (≥25 % below normal + equipment line / machine-instalment note)
  2_ราคาล่าสุดผิดปกติ  latest PO more than ±25 % from normal (kept — check unit / price in Odoo)
  3_PO_vs_JO        Odoo price vs JO valuation differ more than ±25 % (unit-of-measure suspicion when the ratio is a round multiple)
  4_ซื้อในกลุ่ม       latest PO bought from a group company (transfer price)
  5_ของฟรีรอตรวจ     data/odoo/po_free_review.csv (FOC in the note that could not be matched to a line)
  6_เงินตราต่างประเทศ  products bought only in USD/EUR (no THB PO → no Odoo price)
  7_ผลต่อบริการ       material cost per service under "ราคาซื้อ Odoo · ล่าสุด + VAT": before (old file, plain-mean ratio) vs now
"""
import json, os, re, sys, datetime
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import build_purchase as bp

TOL = 0.25


def load_json(p):
    return json.loads(open(p, encoding="utf-8").read().replace("NaN", "null"))


def main(old_pp_path=None):
    lines = os.path.join(BASE, "data", "odoo", "purchase_lines.csv")
    out_dir = os.path.join(BASE, "output"); os.makedirs(out_dir, exist_ok=True)
    prices_new, _ = bp.from_odoo(lines)
    prices_new = bp.apply_pins(prices_new)
    df = bp.DF_LINES[0]
    pp = bp.PP_ALL[0]
    md = load_json(os.path.join(BASE, "public", "margin_data.json"))
    P = md.get("products", {})
    used_bom = {}
    for s in md.get("services", []):
        for b in s.get("bom_detail") or []:
            for c in b.get("codes") or []:
                used_bom.setdefault(c, set()).add(s["service_id"])
    usable = set(P) | set(used_bom)
    generic = lambda c: "-G00000-" in c
    name = lambda c: (P.get(c) or {}).get("name") or (df.loc[df["product_code"] == c, "product_name"].iloc[0] if (df["product_code"] == c).any() else "")
    pm_path = os.path.join(BASE, "data", "odoo", "product_master.csv")
    std = {}
    if os.path.exists(pm_path):
        pm = pd.read_csv(pm_path, dtype={"default_code": str}, encoding="utf-8-sig")
        std = pm.dropna(subset=["default_code"]).groupby("default_code")["standard_price"].max().to_dict()

    # ---- every product ----
    rows = []
    for c, r in sorted(prices_new.items()):
        if c not in usable or generic(c):
            continue
        p = P.get(c) or {}
        jo = p.get("latest")
        po_in = r.get("incl") or None
        flags = []
        if r.get("bund"):
            flags.append(f"PO พร้อมเครื่อง {r['bund'][0]} ฿{r['bund'][2]:,.2f} ไม่ใช้")
        if r.get("warn"):
            flags.append(f"PO ล่าสุด {r['warn']*100:+.0f}% จากปกติ")
        if r.get("ic"):
            flags.append("ซื้อจากบริษัทในกลุ่ม")
        ratio = (po_in / jo) if (po_in and jo) else None
        if ratio and abs(ratio - 1) > TOL:
            flags.append(f"PO÷JO {ratio:.2f}")
        if r.get("pinned"):
            flags.append("ราคาที่เจ้าของกำหนด (PINNED)")
        if r.get("n", 0) == 1 and r.get("date") and r["date"] < (datetime.date.today() - datetime.timedelta(days=365)).isoformat():
            flags.append("PO ใบเดียว เก่ากว่า 1 ปี")
        rows.append({"รหัส": c, "ชื่อ": name(c), "หน่วย": r.get("uom") or p.get("uom", ""),
                     "ใช้ในบริการ (BOM)": len(used_bom.get(c, ())), "มูลค่าเบิก JO ฿": round((p.get("qty") or 0) * (jo or 0), 2),
                     "JO ล่าสุด ฿": jo, "Odoo std ฿": std.get(c),
                     "PO ล่าสุด ก่อน VAT ฿": r.get("ex") or None, "PO ล่าสุด รวม VAT ฿": po_in, "PO Ref": r.get("ref", ""),
                     "วันที่ PO": r.get("date", ""), "ผู้ขาย": r.get("vendor", ""), "จำนวน PO": r.get("n", 0),
                     "ปกติ (มัธยฐาน ±1 ปี) ก่อน VAT ฿": r.get("med"), "PO ล่าสุด vs ปกติ": r.get("warn"),
                     "PO รวม VAT ÷ JO": round(ratio, 4) if ratio else None,
                     "สถานะ": "⚠ ตรวจ" if flags else "OK", "หมายเหตุ": " · ".join(flags)})
    allp = pd.DataFrame(rows).sort_values(["สถานะ", "มูลค่าเบิก JO ฿"], ascending=[True, False])

    # ---- 1 bundles ----
    b = bp.BUNDLES[0]
    b = b[b["product_code"].isin(usable) & ~b["product_code"].str.contains("-G00000-")]
    note = df.groupby("order_ref")["po_note"].first()
    bund = pd.DataFrame({"รหัส": b["product_code"], "ชื่อ": b["product_code"].map(name), "PO": b["order_ref"],
                         "วันที่": b["date"].dt.strftime("%Y-%m-%d"), "ผู้ขาย": b["partner"],
                         "ราคา PO ก่อน VAT ฿": b["ex"].round(4), "ปกติ ฿": b["peer_med"].round(4), "ต่ำกว่าปกติ": b["dev"].round(4),
                         "จำนวน (หน่วยฐาน)": b["paid"], "หมายเหตุ PO": b["order_ref"].map(lambda r: str(note.get(r, ""))[:250])})

    # ---- 2 latest outliers ----
    out2 = allp[allp["PO ล่าสุด vs ปกติ"].notna()].copy()

    def why(r):
        d = r["PO ล่าสุด vs ปกติ"]
        k = 1 + d
        for m in (2, 3, 4, 5, 6, 10, 12, 20, 24, 25, 30, 50, 100):
            if abs(k / m - 1) < 0.08:
                return f"แพงกว่า ≈ ×{m} — น่าจะหน่วยซื้อ (กล่อง/แพ็ก) ไม่ได้แปลงเป็นหน่วยฐาน"
            if abs(k * m - 1) < 0.08:
                return f"ถูกกว่า ≈ ÷{m} — น่าจะหน่วยไม่ตรง หรือของแถมไม่ได้แยก"
        return "ราคาเปลี่ยนจริง / ส่วนลดพิเศษ — ตรวจใน Odoo"
    out2["น่าจะเป็น"] = out2.apply(why, axis=1)
    out2 = out2.sort_values("PO ล่าสุด vs ปกติ")

    # ---- 3 PO vs JO ----
    out3 = allp[allp["PO รวม VAT ÷ JO"].notna() & ((allp["PO รวม VAT ÷ JO"] - 1).abs() > TOL)].copy()

    def why3(x):
        for m in (2, 3, 4, 5, 6, 10, 12, 20, 24, 25, 30, 50, 100):
            if abs(x / m - 1) < 0.08:
                return f"PO ≈ ×{m} ของ JO — หน่วยซื้อกับหน่วยเบิกต่างกัน?"
            if abs(x * m - 1) < 0.08:
                return f"PO ≈ ÷{m} ของ JO — JO ตีมูลค่าต่อหน่วยใหญ่กว่า?"
        return "ราคาซื้อเปลี่ยน / มูลค่าคลัง (valuation) ไม่ตาม PO"
    out3["น่าจะเป็น"] = out3["PO รวม VAT ÷ JO"].map(why3)
    out3 = out3.sort_values("มูลค่าเบิก JO ฿", ascending=False)

    # ---- 4 intercompany (every PO line from a group vendor, latest per product) ----
    ic = pp[pp["partner"].astype(str).str.contains(bp.GROUP_VENDOR_RX) & pp["product_code"].isin(usable)]
    comp = df.groupby("order_ref")["company"].first()
    out4 = ic.sort_values("date").groupby("product_code").tail(1)
    out4 = pd.DataFrame({"รหัส": out4["product_code"], "ชื่อ": out4["product_code"].map(name), "PO": out4["order_ref"],
                         "วันที่": out4["date"].dt.strftime("%Y-%m-%d"), "ผู้ขาย (บริษัทในกลุ่ม)": out4["partner"],
                         "ผู้ซื้อ": out4["order_ref"].map(comp), "ราคา ก่อน VAT ฿": out4["ex"].round(4),
                         "ปกติ (มัธยฐาน) ฿": out4["peer_med"].round(4),
                         "เป็น PO ล่าสุดของสินค้า": out4["product_code"].map(lambda c: bool((prices_new.get(c) or {}).get("ic")))})

    # ---- 5 free review ----
    fr_p = os.path.join(BASE, "data", "odoo", "po_free_review.csv")
    out5 = pd.read_csv(fr_p, encoding="utf-8-sig") if os.path.exists(fr_p) else pd.DataFrame()
    if len(out5):
        out5 = out5[out5["product_code"].isin(usable)]

    # ---- 6 foreign currency only ----
    raw = pd.read_csv(lines, encoding="utf-8-sig", dtype={"product_code": str}, usecols=["product_code", "currency", "order_ref", "date_order", "price_unit", "purchase_uom"])
    fx = raw[raw["currency"].fillna("THB").str.upper() != "THB"]
    fx = fx[fx["product_code"].isin(usable) & ~fx["product_code"].isin(prices_new.keys())]
    out6 = fx.sort_values("date_order").groupby("product_code").tail(1).assign(ชื่อ=lambda x: x["product_code"].map(name))

    # ---- 7 impact per service (basis po · latest · incl VAT) ----
    def poin(prices, c):
        r = prices.get(c) or {}
        return r.get("incl") if (r.get("ex") or 0) > 0 else None
    old = None
    if old_pp_path and os.path.exists(old_pp_path):
        old = json.load(open(old_pp_path, encoding="utf-8")).get("prices", {})
    jo_of = lambda c: (P.get(c) or {}).get("latest") if ((P.get(c) or {}).get("latest") or 0) > 0 else None

    def ratio_old(bl, prices):
        rs = [poin(prices, c) / jo_of(c) for c in bl.get("codes") or [] if poin(prices, c) and jo_of(c)]
        return sum(rs) / len(rs) if rs else None

    def ratio_new(bl, prices):
        cs = bl.get("codes") or []
        num = den = ne = de = 0.0; hit = 0
        for c in cs:
            j = jo_of(c)
            if not j:
                continue
            x = poin(prices, c); v = x if x else j; hit += bool(x)
            w = ((P.get(c) or {}).get("qty") or 0) if len(cs) > 1 else 1
            num += w * v; den += w * j; ne += v; de += j
        if not hit:
            return None
        return num / den if den > 0 else (ne / de if de > 0 else None)
    imp = []
    for s in md.get("services", []):
        bd = s.get("bom_detail") or []
        if not bd or s.get("act_material_cost") is None:
            continue
        t0 = sum(float(x.get("cost") or 0) for x in bd)
        if t0 <= 0:
            continue
        def tot(fn, prices):
            return sum(float(x.get("cost") or 0) * (fn(x, prices) if fn(x, prices) is not None else 1) for x in bd)
        before = s["act_material_cost"] * tot(ratio_old, old) / t0 if old is not None else None
        now = s["act_material_cost"] * tot(ratio_new, prices_new) / t0
        imp.append({"service_id": s["service_id"], "บริการ": s.get("service_name", ""), "รายได้ ฿": s.get("revenue"),
                    "JO ล่าสุด ฿/หน่วย": round(s["act_material_cost"], 2),
                    "Odoo เดิม ฿/หน่วย": round(before, 2) if before is not None else None, "Odoo ใหม่ ฿/หน่วย": round(now, 2),
                    "เปลี่ยน ฿": round(now - before, 2) if before is not None else None,
                    "เปลี่ยน %": round(now / before - 1, 4) if before else None})
    out7 = pd.DataFrame(imp)
    if len(out7) and out7["เปลี่ยน ฿"].notna().any():
        out7 = out7.reindex(out7["เปลี่ยน %"].abs().sort_values(ascending=False).index)

    # ---- summary ----
    n_ok = int((allp["สถานะ"] == "OK").sum())
    summ = pd.DataFrame([
        ["สินค้าที่แอปใช้ราคาซื้อ Odoo ได้", len(allp), "ทุกสินค้าในชีต ทุกสินค้า"],
        ["  ไม่มีข้อสังเกต (OK)", n_ok, ""],
        ["  มีข้อสังเกต (⚠ ตรวจ)", len(allp) - n_ok, "ดูคอลัมน์ หมายเหตุ"],
        ["1. PO ซื้อพร้อมเครื่อง (ตัดออกจากราคาแล้ว)", len(bund), "ราคาต่ำกว่าปกติ ≥25% + PO มีรายการเครื่อง (PPE) หรือหมายเหตุพูดถึงเครื่อง/ผ่อนงวด"],
        ["2. PO ล่าสุดต่างจากปกติเกิน ±25% (ยังใช้อยู่ — แอปขึ้น ⚠)", len(out2), "ปกติ = มัธยฐานของ PO อื่นในรอบ ±1 ปี (ต้องมี ≥3 ใบ)"],
        ["3. ราคา PO ต่างจากราคาเบิก JO เกิน ±25%", len(out3), "เทียบ PO ล่าสุดรวม VAT กับ JO ล่าสุด"],
        ["4. PO ล่าสุดซื้อจากบริษัทในกลุ่ม (ราคาโอน)", int(out4["เป็น PO ล่าสุดของสินค้า"].sum()) if len(out4) else 0, "เอสเทติก อานเซอร์ / เอสแอลซี อินเตอร์ แล็บ / แคลร์ เอสเทติก / ลูมิ เฮ้าส์"],
        ["5. ของฟรีในหมายเหตุ PO ที่จับคู่บรรทัดไม่ได้", len(out5), "ยังไม่ได้หัก — ตรวจเอง (data/odoo/po_free_review.csv)"],
        ["6. ซื้อเป็น USD/EUR อย่างเดียว (ไม่มีราคา Odoo)", len(out6), "แอปใช้ราคา JO แทน"],
        ["7. บริการที่ต้นทุน (ฐานราคาซื้อ Odoo) เปลี่ยนเกิน 5%", int((out7["เปลี่ยน %"].abs() > 0.05).sum()) if len(out7) and "เปลี่ยน %" in out7 else 0, "เทียบไฟล์ราคาเดิมกับวิธีคิดใหม่"],
    ], columns=["รายการ", "จำนวน", "คำอธิบาย"])

    path = os.path.join(out_dir, f"PO_Audit_{datetime.date.today():%Y%m%d}.xlsx")
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for nm, d in [("สรุป", summ), ("ทุกสินค้า", allp), ("1_PO_พร้อมเครื่อง", bund), ("2_ราคาล่าสุดผิดปกติ", out2),
                      ("3_PO_vs_JO", out3), ("4_ซื้อในกลุ่ม", out4), ("5_ของฟรีรอตรวจ", out5), ("6_เงินตราต่างประเทศ", out6),
                      ("7_ผลต่อบริการ", out7)]:
            d.to_excel(xw, sheet_name=nm, index=False)
    fmt(path)
    print(f"  po audit: {len(allp)} products · {len(allp) - n_ok} flagged · bundles {len(bund)} · outliers {len(out2)} → {path}")
    return path


def fmt(path):
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = load_workbook(path)
    hdr = PatternFill("solid", fgColor="0F5C6B"); warn = PatternFill("solid", fgColor="FDECEA")
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = hdr
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "A2"
        heads = [c.value for c in ws[1]]
        for col in ws.columns:
            h = str(col[0].value or "")
            w = min(max([len(str(x.value)) if x.value is not None else 0 for x in col[:200]] + [len(h)]) + 2, 60)
            ws.column_dimensions[col[0].column_letter].width = max(w, 8)
            for x in col[1:]:
                x.font = Font(name="Arial", size=10)
                if isinstance(x.value, float):
                    if any(k in h for k in ("vs ปกติ", "ต่ำกว่าปกติ", "เปลี่ยน %")):
                        x.number_format = "+0.0%;-0.0%;0.0%"
                    elif "÷" in h:
                        x.number_format = "0.00"
                    else:
                        x.number_format = "#,##0.00##"
        if "สถานะ" in heads:
            k = heads.index("สถานะ")
            for row in ws.iter_rows(min_row=2):
                if row[k].value != "OK":
                    for x in row:
                        x.fill = warn
        ws.auto_filter.ref = ws.dimensions
    wb.save(path)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else None)
