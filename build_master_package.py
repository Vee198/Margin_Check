"""build_master_package.py -> public/master_package.json

Revones › Master Package (owner 2026-10-21: "เพิ่มอีกช่องทางนึงคือเอามาจาก Master Package … ราคาที่ขาย + Service ที่ทำ
… ใช้สถานะ 'ใช้งาน' เท่านั้น · ข้อมูล JO เดิมไม่ต้องลบ เก็บไว้เปรียบเทียบ").

Input : data/revones/master_package_raw.json  — from tools/revones_master_package_export.js (run in the owner's logged-in
        Chrome on the MasterPackage page; it POSTs package_search + packageproduct_search, read-only).
        {exported, src, packages:[package_search rows], products:{packageid:[packageproduct_search rows]}, failed:[]}
Output: public/master_package.json (compact; the app's surgery tab › 📦 Master Package mode)
        {generated, src, n, n_lines, failed, pk:[{id,name,price,mpl,remark,cat,grp,type,start,end,
         lines:[[code,name,transtype,qty,line_price,mpl_per_unit,unit,fix_qty], ...]}]}
Only isvoid = 0 packages and isvoid = 0 component rows are kept. line_price = PackageUnitPrice, which is the WHOLE LINE's share
of the package (Σ line_price = package price; checked 2026-10-21 on 1,096 packages — for qty > 1 it is NOT per unit, e.g. Botox
Hutox 50 units → 2,900 = the line). mpl_per_unit = the component's normal list price per unit (MPL).
"""
import json, os

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "data", "revones", "master_package_raw.json")
OUT = os.path.join(BASE, "public", "master_package.json")


def num(v):
    try:
        return round(float(v), 2)
    except (TypeError, ValueError):
        return 0.0


def main():
    if not os.path.exists(SRC):
        print("  master package: data/revones/master_package_raw.json not found — skipped (see tools/revones_master_package_export.js)")
        if not os.path.exists(OUT):
            json.dump({"generated": "", "src": "", "n": 0, "n_lines": 0, "pk": []}, open(OUT, "w", encoding="utf-8"))
        return
    raw = json.load(open(SRC, encoding="utf-8"))
    prods = raw.get("products", {})
    pk, n_lines, n_missing = [], 0, 0
    for p in raw.get("packages", []):
        if str(p.get("isvoid", "0")) not in ("0", "0.0"):
            continue
        if p.get("packageid") not in prods:      # components not fetched (partial export) — counted, not shown
            n_missing += 1
            continue
        lines = []
        for r in prods.get(p.get("packageid"), []) or []:
            if str(r.get("isvoid", "0")) not in ("0", "0.0"):
                continue
            lines.append([r.get("productid") or "", (r.get("productname") or "").strip(), r.get("transtype") or "",
                          num(r.get("qty")), num(r.get("packageunitprice")), num(r.get("mpl_perunit") or r.get("productprice")),
                          r.get("unitname") or "", int(r.get("fix_qty") or 0)])
        n_lines += len(lines)
        pk.append({"id": p.get("packageid"), "name": (p.get("packagename") or "").strip(), "price": num(p.get("packageprice")),
                   "mpl": num(p.get("productpricetotal")), "remark": (p.get("packageremark") or "").strip(),
                   "cat": p.get("packagecategoryname") or "", "grp": p.get("packagegroupname") or "",
                   "type": p.get("packagestypename") or "", "start": (p.get("startdate") or "")[:10],
                   "end": (p.get("enddate") or "")[:10], "lines": lines})
    out = {"generated": (raw.get("exported") or "")[:10], "src": "Revones MasterPackage (isvoid=0)", "n": len(pk),
           "n_lines": n_lines, "n_missing": n_missing, "failed": raw.get("failed", []), "pk": pk}
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"  master package: {len(pk)} active packages · {n_lines} component lines · not fetched {n_missing} · failed {len(out['failed'])}")


if __name__ == "__main__":
    main()
