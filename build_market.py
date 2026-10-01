# -*- coding: utf-8 -*-
"""build_market.py — competitor price reference → public/market_prices.json (owner 2026-09-21:
"research และโชว์ให้หน่อยว่าสินค้าประมาณนี้ คู่แข่งมันขายเท่าไร").

Input  market_prices.csv (owner-editable): key, clinic, item, price_thb, qty, unit, per_unit_thb, promo, url, seen, apply
Output public/market_prices.json = {generated, keys:{key:{label, unit, n, min, p25, median, p75, max, n_promo, rows[]}}}

Rules
- Only rows with apply=Y count. A row whose unit does not match the key's canonical unit is kept for display
  but excluded from the statistics (e.g. an "MPT per session" row when the key is priced per shot).
- Every row carries its URL and the month it was seen — the same "ทุกอย่างต้องมีที่มาที่ไป" rule as costs.
- Research 2026-09 was gathered from clinic price pages and GoWabi listings. HDmall rows were EXCLUDED: the site
  blocks automated access, and working around a block is not an acceptable way to collect data.
"""
import csv, json, os, statistics, datetime

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "market_prices.csv")
OUT = os.path.join(BASE, "public", "market_prices.json")

# canonical unit + Thai label per key (units that mean the same thing are listed together)
KEYS = {
    "ulthera_shot":          ("Ulthera / Ulthera SPT", {"shot", "line"}),
    "ulthera_prime_shot":    ("Ulthera Prime", {"shot", "line"}),
    "thermage_flx_face_900": ("Thermage FLX หน้า 900 shots", {"session"}),
    "oligio_shot":           ("Oligio / Oligio X", {"shot"}),
    "volnewmer_shot":        ("Volnewmer", {"shot"}),
    "mpt4d_shot":            ("MPT 4D / Ultraformer MPT", {"shot"}),
    "emface_face":           ("EMFACE หน้า", {"session"}),
    "coolsculpting_cycle":   ("CoolSculpting", {"cycle"}),
    "sylfirmx_face":         ("SylfirmX หน้า", {"session"}),
    "morpheus8_face":        ("Morpheus8 หน้า", {"session"}),
    "pico_face":             ("Pico Laser ทั่วหน้า", {"session"}),
    "botox_dysport_unit":    ("Dysport", {"unit"}),
    "botox_allergan_unit":   ("Botox Allergan", {"unit"}),
    "botox_xeomin_unit":     ("Xeomin", {"unit"}),
    "botox_korean_unit":     ("Botox เกาหลี (Nabota/Aestox/Hutox…)", {"unit"}),
    "profhilo_box":          ("Profhilo", {"box"}),
    "sculptra_vial":         ("Sculptra", {"vial"}),
    "harmonyca_dose":        ("HArmonyCa", {"dose"}),
    "radiesse_dose":         ("Radiesse", {"dose"}),
    "filler_ha_1cc":         ("Filler HA (ต่อ cc)", {"cc"}),
    "skinvive_1ml":          ("SkinVive", {"ml", "cc"}),
    "rejuran_2cc":           ("Skin booster (Rejuran, ต่อ cc)", {"cc"}),
    "mounjaro_2_5mg_pen":    ("Mounjaro 2.5 mg", {"pen"}),
    "mounjaro_5mg_pen":      ("Mounjaro 5 mg", {"pen"}),
    "hair_removal_armpit":   ("กำจัดขนรักแร้", {"session"}),
    "iv_drip_vitamin":       ("IV Drip วิตามิน / NAD+", {"session"}),
    "hair_transplant_fue_graft": ("ปลูกผม FUE (ต่อกราฟต์)", {"graft"}),
    "breast_aug_motiva":     ("เสริมหน้าอก Motiva", {"case"}),
    "hydrafacial_face":      ("Hydrafacial / ทรีตเมนต์หน้า", {"session"}),
    "venus_body_session":    ("Venus Legacy", {"session"}),
}
# rows the researchers themselves flagged as not comparable (kept visible, excluded from stats)
SUSPECT = {("coolsculpting_cycle", "HE Clinic")}


def q(v, p):
    v = sorted(v)
    if not v:
        return None
    k = (len(v) - 1) * p
    f = int(k)
    c = min(f + 1, len(v) - 1)
    return round(v[f] + (v[c] - v[f]) * (k - f), 2)


def build():
    rows = list(csv.DictReader(open(SRC, encoding="utf-8-sig")))
    out = {}
    for r in rows:
        if str(r.get("apply", "Y")).strip().upper() != "Y":
            continue
        key = r["key"].strip()
        label, units = KEYS.get(key, (key, set()))
        try:
            pu = float(r["per_unit_thb"])
        except ValueError:
            continue
        unit_ok = (r["unit"].strip().lower() in units) if units else True
        stat = unit_ok and (key, r["clinic"].split(" (")[0].strip()) not in SUSPECT
        d = out.setdefault(key, {"label": label, "unit": sorted(units)[0] if units else r["unit"], "rows": []})
        d["rows"].append({"clinic": r["clinic"], "item": r["item"], "price": float(r["price_thb"]),
                          "qty": float(r["qty"]), "unit": r["unit"], "pu": pu,
                          "promo": r["promo"].strip().upper() == "Y", "url": r["url"], "seen": r["seen"],
                          "stat": stat})
    for key, d in out.items():
        v = [x["pu"] for x in d["rows"] if x["stat"]]
        d.update(n=len(v), min=min(v) if v else None, p25=q(v, .25), median=q(v, .5), p75=q(v, .75),
                 max=max(v) if v else None, n_promo=sum(1 for x in d["rows"] if x["stat"] and x["promo"]))
        d["rows"].sort(key=lambda x: x["pu"])
    payload = {"generated": datetime.date.today().isoformat(), "source": "market_prices.csv", "keys": out}
    json.dump(payload, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print(f"  market_prices.json: {len(out)} keys, {sum(d['n'] for d in out.values())} rows in stats")
    return payload


if __name__ == "__main__":
    build()
