# -*- coding: utf-8 -*-
"""build_fee_service.py — per-SERVICE fee master from the Finance/HR workbook
"1SLC_ค่ามือTx DF ส่งให้โอ๊ค.xlsx" (owner 2026-09-10: "master ค่า DF กับค่าแนะนำแต่ละบริการ latest update").

Sheets used (precedence high → low for the same field):
  DF RATE SKIN        per service ID (709): %จ่าย(ใหม่) = DF % of selling price (Standard doctor tier; Senior/Junior
                      and Case-MK halves are in "Group Rate DF SKIN."), DF fix (฿/unit, with ราคาตั้งของ DF FIX — when the
                      realised price is below the reference price the fix is prorated: "ถ้าขายไม่เต็มให้ลดตามสัดส่วน"),
                      ค่าเปิดคอส (3%/8% course-opening fee, paid when the customer buys >1 session), ค่าแนะนำ (referral
                      5–10%), DF Fix พนักงาน (staff cases only — NOT applied), หัตถการ 1500 (doctor-specific — NOT applied),
                      หมายเหตุ / เงือนไข. Effective 01/05/2025.
  DF_rate Srene       per service ID (403, S'Rene wellness): Rate DF % (3 rows), ค่าแนะนำ % (referral), DF Fix rate
                      (฿100/300 care fee per visit — applied as flat per unit). Effective 2025-08-21.
  MasterService       per service ID (3,911): Tx / Nurse / PT / ATTM fees (฿ per case; MK columns = marketing-case
                      halves, not applied), ค่าเปิดคอส for 186 services (used when DF RATE SKIN has none).
  Supplement_rate     product code → Doctor fee 5% of selling price (written to fee_product.csv for the product add-ons).
Output: fee_service.csv (one row per service ID) — build_margin_data.load_fee_service() applies it BEFORE the
machine-level fee_master.csv fallback. Re-run:  py build_fee_service.py "<path to xlsx>"
"""
import sys, os, re
import pandas as pd, openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))


def _sheet(wb, name, hdr_row):
    rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
    hdr = rows[hdr_row - 1]
    cols = [str(h).strip() if h is not None else f"c{i}" for i, h in enumerate(hdr)]
    return pd.DataFrame(rows[hdr_row:], columns=cols)


def _num(x):
    try:
        v = float(x)
        return None if pd.isna(v) else v
    except Exception:
        return None


def _pct(x):
    v = _num(x)
    if v is None:
        return None
    return round(v * 100, 2) if v <= 1 else round(v, 2)      # sheets store 0.2 = 20%


def build(xlsx):
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    out = {}

    def rec(sid):
        sid = str(sid).strip()
        if sid not in out:
            out[sid] = {"service_id": sid, "service_name": "", "df_pct": None, "df_flat": None, "df_ref_price": None,
                        "course_open_pct": None, "referral_pct": None, "tx": None, "nurse": None, "pt": None,
                        "attm": None, "df_net": "N", "staff_df_flat": None, "proc_1500": "N",
                        "source": "", "effective": "", "note": "", "condition": ""}
        return out[sid]

    # ---- DF RATE SKIN ----
    d = _sheet(wb, "DF RATE SKIN", 6)
    d = d[d["service ID"].notna()]
    for _, r in d.iterrows():
        x = rec(r["service ID"])
        x["service_name"] = str(r.get("Service Name") or "")
        x["df_pct"] = _pct(r.get("%จ่าย(ใหม่)")) if _num(r.get("%จ่าย(ใหม่)")) is not None else _pct(r.get("%จ่ายเก่า"))
        x["df_flat"] = _num(r.get("DF fix"))
        x["df_ref_price"] = _num(r.get("ราคาตั้งของ DF FIX"))
        x["course_open_pct"] = _pct(r.get("ค่าเปิดคอส"))
        x["referral_pct"] = _pct(r.get("ค่าแนะนำ"))
        x["staff_df_flat"] = _num(r.get("DF Fix พนักงาน"))
        x["proc_1500"] = "Y" if (_num(r.get("หัตถการ 1500")) or 0) > 0 else "N"
        note = " ".join(str(v) for v in [r.get("หมายเหตุ"), r.get("เงือนไข")] if v not in (None, 0, "0", "") and str(v) != "nan")
        x["note"] = note.strip()
        x["condition"] = str(r.get("เงือนไข") or "") if str(r.get("เงือนไข")) not in ("0", "None", "nan") else ""
        if "หักราคาต้นทุน" in note or "หักต้นทุน" in note:
            x["df_net"] = "Y"
        x["source"] = "DFmaster:DF RATE SKIN"
        x["effective"] = "2025-05-01"

    # ---- DF_rate Srene ----
    s = _sheet(wb, "DF_rate Srene", 1)
    s = s[s["รหัสหัตถการ"].notna()]
    for _, r in s.iterrows():
        sid = str(r["รหัสหัตถการ"]).strip()
        if not re.match(r"^[A-Z]{2,4}\d", sid):
            continue
        x = rec(sid)
        if not x["service_name"]:
            x["service_name"] = str(r.get("หัตถการ") or "")
        if x["df_pct"] is None and _num(r.get("Rate DF %")) is not None:
            x["df_pct"] = _pct(r.get("Rate DF %"))
        if x["referral_pct"] is None and _num(r.get("ค่าแนะนำ %")) is not None:
            x["referral_pct"] = _pct(r.get("ค่าแนะนำ %"))
        if x["df_flat"] is None and _num(r.get("DF Fix rate")) is not None:
            x["df_flat"] = _num(r.get("DF Fix rate"))
        nt = str(r.get("หมายเหตุ") or "")
        if nt and nt != "nan":
            x["note"] = (x["note"] + " " + nt).strip()
        if not x["source"]:
            x["source"] = "DFmaster:DF_rate Srene"
            x["effective"] = "2025-08-21"

    # ---- MasterService: Tx / Nurse / PT / ATTM + ค่าเปิดคอส fallback ----
    m = _sheet(wb, "MasterService", 1)
    m = m[m["รหัสบริการ"].notna()]
    for _, r in m.iterrows():
        sid = str(r["รหัสบริการ"]).strip()
        vals = {k: _num(r.get(k)) for k in ["Tx", "Nurse", "PT", "ATTM"]}
        co = _pct(r.get("ค่าเปิดคอส"))
        pay = _pct(r.get("%จ่าย"))
        if not any(v for v in vals.values()) and not co and not pay:
            continue
        x = rec(sid)
        if not x["service_name"]:
            x["service_name"] = str(r.get("ชื่อบริการ") or "")
        for k, col in [("tx", "Tx"), ("nurse", "Nurse"), ("pt", "PT"), ("attm", "ATTM")]:
            if vals[col]:
                x[k] = vals[col]
        if x["course_open_pct"] is None and co:
            x["course_open_pct"] = co
        if x["df_pct"] is None and pay:
            x["df_pct"] = pay
        if not x["source"]:
            x["source"] = "DFmaster:MasterService"
        elif "MasterService" not in x["source"] and any(vals.values()):
            x["source"] += "+MasterService"

    df = pd.DataFrame(list(out.values()))
    cols = ["service_id", "service_name", "df_pct", "df_flat", "df_ref_price", "df_net", "course_open_pct", "referral_pct",
            "tx", "nurse", "pt", "attm", "staff_df_flat", "proc_1500", "source", "effective", "note", "condition"]
    df = df[cols].sort_values("service_id")
    df.to_csv(os.path.join(BASE, "fee_service.csv"), index=False, encoding="utf-8-sig")

    # ---- Supplement_rate → fee_product.csv ----
    p = _sheet(wb, "Supplement_rate", 2)
    p = p[p["รหัสสินค้า"].notna()]
    prod = pd.DataFrame({"product_code": p["รหัสสินค้า"].astype(str).str.strip(),
                         "product_name": p["ชื่อสินค้า"].astype(str),
                         "df_pct": p["Doctor fee"].map(_pct),
                         "basis": p.iloc[:, 3].astype(str)})
    prod = prod[prod["df_pct"].notna()]
    prod.to_csv(os.path.join(BASE, "fee_product.csv"), index=False, encoding="utf-8-sig")
    print(f"fee_service.csv: {len(df)} services (DF% {df.df_pct.notna().sum()}, DF fix {df.df_flat.notna().sum()}, "
          f"referral {df.referral_pct.notna().sum()}, course-open {df.course_open_pct.notna().sum()}, "
          f"Tx {df.tx.notna().sum()}, Nurse {df.nurse.notna().sum()}, PT {df.pt.notna().sum()}, ATTM {df.attm.notna().sum()}, "
          f"df_net {(df.df_net=='Y').sum()}) · fee_product.csv: {len(prod)} products")
    return df, prod


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, "1SLC_ค่ามือTx DF ส่งให้โอ๊ค.xlsx")
    build(src)
