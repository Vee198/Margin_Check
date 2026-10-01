# -*- coding: utf-8 -*-
"""product_names.py — brand names for JO product codes (owner 2026-09-11:
"สินค้า ฉันหาชื่อไม่เจอ มันต้องใช้รหัสเท่านั้น เช่นหา Mounjaro ที่เป็นปากกา ให้ search ชื่อได้ด้วย").

WHY this exists: the JO_Inventory export's `ชื่อสินค้า (Product)` column carries only Odoo's VARIANT suffix for
variant products — FGP-81-M45001-02 comes through as "(Volume: 0.6 ml, Strength: 5 mg)", with the brand word
"Mounjaro" missing entirely. 158 of the 885 JO codes are unsearchable by name because of this. Nothing in the
pipeline's own inputs can invent the brand, so names are gathered from every master we DO have, and whatever is
still missing is written to an owner-editable CSV.

Sources, highest precedence first:
  1. product_alias.csv   (BOM_COGS, owner-editable — paste rows from any SKU list; also written by the app's
                          "📇 ชื่อสินค้า" importer). Columns: code, name, source.
  2. item_SLC sheet      (in the *FinalBom*.xlsx workbook) — SLC's own item master: IN code · new FM/FG code ·
                          "Old name" · "Item" · UOM. Covers 614 of 885 JO codes and adds the IN code as a second
                          searchable key (Wegovy, Hutox, Collaju, Oligio tips…). Dated with the BOM file, so new
                          SKUs (the Mounjaro pens) are not in it yet.
  3. Odoo product master (data/odoo/product_master.csv, only after `.\\RUN.bat odoo`) — handled in
                          build_margin_data.load_odoo_master(); this module only flags what it still misses.

Output per code: {"alias": display name or None, "alt": [extra searchable strings], "src": where alias came from}.
`write_alias_todo()` refreshes product_alias.csv so it always lists the codes still without a name (blank `name`
for the owner to fill) while preserving every row he has already filled in.
"""
import os
import re

import pandas as pd

ALIAS_FILE = "product_alias.csv"
ITEM_SHEET = "item_SLC"
# a JO name that is only a variant suffix — "(Volume: 0.6 ml, Strength: 5 mg)" — or empty, tells us nothing
_USELESS = re.compile(r"^\s*[\(\[]|^\s*$")


def is_nameless(name):
    """True when the JO product name carries no brand word (empty, or starting with the variant parenthesis)."""
    return bool(_USELESS.match(str(name or "")))


def _clean(v):
    s = str(v or "").strip()
    return "" if s.lower() in ("", "nan", "none", "0") else s


def load_alias_file(bom_dir):
    """product_alias.csv -> {code: {"name": str, "source": str}} (blank names skipped)."""
    path = os.path.join(bom_dir, ALIAS_FILE)
    if not os.path.exists(path):
        return {}
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    out = {}
    for _, r in df.iterrows():
        code, name = _clean(r.get("code")), _clean(r.get("name"))
        if code and name:
            out[code] = {"name": name, "source": _clean(r.get("source")) or "product_alias.csv"}
    if out:
        print(f"  product_alias.csv: {len(out):,} ชื่อสินค้าที่เติมเอง")
    return out


def load_item_master(bom_x):
    """BOM workbook sheet item_SLC -> {new_code: {"in_code","old_name","item","uom"}}.
    Layout is positional (the header row is unnamed): IN code · new code · Old name · _ · UOM V.16 · Item · Head."""
    try:
        d = pd.read_excel(bom_x, sheet_name=ITEM_SHEET)
    except Exception as e:                                   # sheet renamed / workbook changed → just skip
        print(f"  item_SLC: อ่านไม่ได้ ({e}) — ข้ามการเติมชื่อจาก BOM")
        return {}
    if d.shape[1] < 6:
        print(f"  item_SLC: คอลัมน์ไม่ครบ ({d.shape[1]}) — ข้าม")
        return {}
    d = d.iloc[:, :7]
    d.columns = ["in_code", "new_code", "old_name", "_x", "uom", "item", "head"][:d.shape[1]]
    out = {}
    for _, r in d.iterrows():
        code = _clean(r.get("new_code"))
        if not code:
            continue
        out[code] = {"in_code": _clean(r.get("in_code")), "old_name": _clean(r.get("old_name")),
                     "item": _clean(r.get("item")), "uom": _clean(r.get("uom"))}
    print(f"  item_SLC: {len(out):,} รหัสสินค้า (ชื่อเก่า/Item/รหัส IN สำหรับค้นหา)")
    return out


def enrich(products, bom_x, bom_dir):
    """Attach `alias` / `alt` / `name_src` to each product record, in place. Returns (n_named, still_missing[])."""
    alias_csv = load_alias_file(bom_dir)
    items = load_item_master(bom_x) if bom_x else {}
    named, missing = 0, []
    for code, p in products.items():
        jo_name = _clean(p.get("name"))
        it = items.get(code) or {}
        # every extra string worth searching on, in a stable order, de-duplicated against what is already shown
        alt, seen = [], {jo_name.lower()}
        for v in (it.get("old_name"), it.get("item"), it.get("in_code"), _clean(p.get("odoo_name"))):
            v = _clean(v)
            if v and v.lower() not in seen:
                alt.append(v)
                seen.add(v.lower())
        # the display alias is only needed when the JO name itself says nothing
        alias, src = None, None
        if code in alias_csv:
            alias, src = alias_csv[code]["name"], alias_csv[code]["source"]
        elif is_nameless(jo_name):
            for v, s in ((it.get("old_name"), "BOM:item_SLC"), (it.get("item"), "BOM:item_SLC"),
                         (_clean(p.get("odoo_name")), "Odoo")):
                if _clean(v):
                    alias, src = _clean(v), s
                    break
        if alias:
            p["alias"], p["name_src"] = alias, src
            named += 1
            alt = [v for v in alt if v.lower() != alias.lower()]
        elif is_nameless(jo_name):
            missing.append(code)
        if alt:
            p["alt"] = alt
    print(f"  ชื่อสินค้า: เติมได้ {named:,} รหัส · ยังไม่มีชื่อ {len(missing):,} รหัส "
          f"(เติมใน {ALIAS_FILE} หรือปุ่ม 📇 ชื่อสินค้า ในแอป)")
    return named, missing


def write_alias_todo(bom_dir, products, missing):
    """Rewrite product_alias.csv = every row the owner already filled + a blank row per still-nameless code.
    Sorted by JO usage so the codes he actually sells come first."""
    path = os.path.join(bom_dir, ALIAS_FILE)
    have = load_alias_file(bom_dir)
    rows = [{"code": c, "name": v["name"], "source": v["source"],
             "jo_name": _clean((products.get(c) or {}).get("name")), "n_jo": (products.get(c) or {}).get("n_jo") or 0}
            for c, v in have.items()]
    for c in missing:
        p = products.get(c) or {}
        rows.append({"code": c, "name": "", "source": "", "jo_name": _clean(p.get("name")), "n_jo": p.get("n_jo") or 0})
    if not rows:
        return
    df = pd.DataFrame(rows).drop_duplicates("code").sort_values(["name", "n_jo"], ascending=[True, False])
    df = df[["code", "name", "source", "jo_name", "n_jo"]]
    try:
        df.to_csv(path, index=False, encoding="utf-8-sig")
        print(f"  เขียน {ALIAS_FILE}: {len(df):,} แถว (ว่าง {int((df['name'] == '').sum()):,} แถวรอเติมชื่อ)")
    except PermissionError:                                   # the owner has it open in Excel — never fail the run
        print(f"  ⚠ เขียน {ALIAS_FILE} ไม่ได้ (เปิดค้างใน Excel?) — ข้าม")
