"""build_jo_stats.py -> public/jo_price_stats.json

Owner 2026-10-01: "ต้นทุนมีเหตุการณ์เช่นได้ของแถม ของฟรีมา ซึ่งไม่ relate กับความเป็นจริง อยากให้เลือกได้ เช่นจาก JO เลือก Max, Min,
Mode, Average ได้ และเลือกจาก Odoo ได้".  JO_Inventory "Unit Value" per issue line can be 0 (free / vendor-bonus goods
issued at no value) or a one-off odd lot, which drags the year average and the latest price around. Per material code:
  min   lowest PAID unit value (lines with value > 0)        max   highest unit value
  mode  most frequent paid unit value (2 dp, by line count; ties → the higher, conservative)
  med   median paid unit value (by line)                     avgp  Σvalue ÷ Σqty over PAID lines only (free lines out)
  n     issue lines   nfree  lines issued at 0 (free / bonus)
Reads every *JO_Inventory_Detail*.xlsx in this folder (via jo_io when available).
"""
import glob, json, os, sys
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)


def main():
    paths = [p for p in sorted(glob.glob(os.path.join(BASE, "*JO_Inventory_Detail*.xlsx"))) if not os.path.basename(p).startswith("~$")]
    if not paths:
        print("  jo stats: no JO_Inventory file — skipped"); return
    try:
        from jo_io import read_jo
        jo = read_jo(paths if len(paths) > 1 else paths[0])
    except Exception:
        jo = pd.concat([pd.read_excel(p, sheet_name="JO_Inventory_Detail") for p in paths], ignore_index=True)
    jo = jo.rename(columns={"รหัสสินค้า": "code", "Quantity": "qty", "Unit Value": "unit", "Total Value": "val"})
    jo["code"] = jo["code"].astype(str).str.strip()
    jo["qty"] = pd.to_numeric(jo["qty"], errors="coerce").abs()
    jo["val"] = pd.to_numeric(jo["val"], errors="coerce").abs()
    jo["unit"] = pd.to_numeric(jo["unit"], errors="coerce").abs()
    jo = jo[(jo["qty"] > 0) & jo["unit"].notna()]
    out = {}
    for code, g in jo.groupby("code"):
        paid = g[g["unit"] > 0]
        r = {"n": int(len(g)), "nfree": int((g["unit"] <= 0).sum())}
        if len(paid):
            u = paid["unit"].round(2)
            vc = u.value_counts()
            top = vc[vc == vc.max()].index.max()
            r.update({"min": round(float(u.min()), 4), "max": round(float(u.max()), 4), "mode": round(float(top), 4),
                      "med": round(float(u.median()), 4),
                      "avgp": round(float(paid["val"].sum() / paid["qty"].sum()), 4) if paid["qty"].sum() else None})
        out[code] = r
    with open(os.path.join(BASE, "public", "jo_price_stats.json"), "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"  jo stats: {len(out)} materials · {sum(1 for v in out.values() if v['nfree'])} with free (value 0) issues")


if __name__ == "__main__":
    main()
