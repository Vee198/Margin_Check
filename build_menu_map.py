# -*- coding: utf-8 -*-
"""build_menu_map.py — propose `bom_menu_map.csv` (owner 2026-09-15: "บาง package ไม่มีต้นทุน
เช่น Vascular & Hormone Therapy").

The S'Rene BOM sheet defines several IV-drip "buffet" services — one service code listing many complete
recipes in its `Type` column, the customer picks ONE (WLW0328001 "SRN - IV Drip Buffet 1 ครั้ง" lists 13).
Revones ALSO sells some of those recipes as standalone services under their own codes
(WHH0501001 "SRN - Vascular & Hormone Therapy" = the buffet's "Vascular and Hormone Therapy" menu), and
those codes appear in NO BOM sheet at all — which is why they showed cost 0.

This script matches such services to a buffet menu by normalised name (`cost_engine._menu_key`: drops the
"SRN -" prefix, spells "&" as "and", keeps letters+digits) and writes one reviewable row each:
    service_id, service_name, src_service, src_service_name, menu, match, apply, revenue, n_jo, note
`apply=Y` only for an EXACT normalised-name match; anything looser is written `apply=N` for the owner to
approve, exactly like unit_map.csv. cost_engine.load_menu_map() then reads the apply=Y rows and
apply_menu_map() copies that menu's BOM lines under the standalone code.

Run:  py build_menu_map.py            (reads the BOM + public/margin_data.json for revenue context)
"""
import json
import os
import sys

import pandas as pd

import cost_engine as ce

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = "bom_menu_map.csv"


def build(bom_x, margin_json=None, out_dir=BASE):
    bom = ce.load_bom(bom_x)
    # every buffet menu available, keyed by normalised name
    menus = {}
    for sid, sub in bom.groupby("new_code"):
        for mn in ce.buffet_menus(sub):
            k = ce._menu_key(mn)
            if k:
                menus.setdefault(k, (str(sid), str(sub["Service"].iloc[0]), mn))
    have = set(bom["new_code"].dropna().astype(str).str.strip())

    svc = {}
    if margin_json and os.path.exists(margin_json):
        for s in json.load(open(margin_json, encoding="utf-8"))["services"]:
            svc[s["service_id"]] = s
    if not svc:
        print("  ⚠ ไม่พบ margin_data.json — เสนอจากชื่อบริการในไฟล์ BOM เท่านั้น")

    old = {}
    path = os.path.join(out_dir, OUT)
    if os.path.exists(path):                      # never overwrite the owner's apply decisions
        for _, r in pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("").iterrows():
            old[str(r.get("service_id", "")).strip()] = str(r.get("apply", "")).strip().upper()

    rows = []
    for sid, s in svc.items():
        # a service that only has a BOM BECAUSE of this map must stay in the map (otherwise the second
        # run drops the row and the service loses its cost again)
        own_bom = s.get("has_bom") and not s.get("bom_menu_src")
        if sid in have or own_bom or not (s.get("revenue") or 0) > 0:
            continue
        k = ce._menu_key(s.get("service_name"))
        if not k:
            continue
        hit, match = menus.get(k), "exact"
        if not hit:                               # a menu name contained in the service name
            cands = [(mk, v) for mk, v in menus.items() if len(mk) > 8 and mk in k]
            if len(cands) == 1:
                hit, match = cands[0][1], "contains"
        if not hit:
            continue
        rows.append({"service_id": sid, "service_name": s.get("service_name"),
                     "src_service": hit[0], "src_service_name": hit[1], "menu": hit[2],
                     "match": match, "apply": old.get(sid) or ("Y" if match == "exact" else "N"),
                     "revenue": round(s.get("revenue") or 0), "n_jo": s.get("n_jo"),
                     "note": "ชื่อบริการตรงกับเมนูในบุฟเฟต์" if match == "exact" else "ชื่อเมนูอยู่ในชื่อบริการ — ตรวจก่อนเปิดใช้"})
    df = pd.DataFrame(rows).sort_values(["apply", "revenue"], ascending=[True, False])
    df.to_csv(path, index=False, encoding="utf-8-sig")
    n_y = int((df["apply"].str.upper() == "Y").sum()) if len(df) else 0
    print(f"  {OUT}: {len(df):,} แถว (apply=Y {n_y:,} · รายได้ที่จะได้ต้นทุน "
          f"฿{df.loc[df['apply'].str.upper() == 'Y', 'revenue'].sum():,.0f})" if len(df) else f"  {OUT}: ไม่มีรายการ")
    return df


if __name__ == "__main__":
    bom = sys.argv[1] if len(sys.argv) > 1 else None
    if not bom:
        import glob
        c = glob.glob(os.path.join(BASE, "*FinalBom*.xlsx"))
        bom = c[0] if c else None
    if not bom:
        raise SystemExit("ไม่พบไฟล์ *FinalBom*.xlsx — ระบุ path เป็น argument")
    build(bom, os.path.join(BASE, "public", "margin_data.json"))
