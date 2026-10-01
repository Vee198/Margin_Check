# -*- coding: utf-8 -*-
"""
cost_engine.py — SLC BOM / COGS cost engine
Turns the manual BOM lookup into deterministic rules.

Core idea
---------
A "service" (BOM new_code == Revones ServiceID) consumes materials listed in the
BOM sheet. Materials are organised in GROUPS separated by blank rows:
  - a group with 1 material          -> additive (qty x unit_cost)
  - the 'cond' column (col E) decides:  'Fix' -> additive (qty x unit_cost)
    '*', '**', '***'… -> rows sharing the same star string are ALTERNATIVES
    ("pick one"): cost = usage-weighted average of members (weight = real 2026
    usage qty from JO). Blank cond -> legacy heuristic ('*' in Qty / Remark เลือก).
    NOTE: a '*' inside Qty ("1*") is NOT a pick-one signal — it appears on Fix rows.
Rows flagged "ไม่มี Consume" cost 0. Duplicated blocks are de-duped by signature.

Unit cost has three bases:
  - STANDARD : Q2 "Unit Cost" master, keyed by Material code (IN...)
  - ACTUAL   : price on the material's LATEST JO draw date (headline, owner 2026-09-03)
  - AVERAGE  : whole-file weighted-avg from JO_Inventory_Detail 2026 (reference —
               shows where the price has been moving); keyed by FM code, each
               falls back to the next when missing.
"""
import re
import numpy as np
import pandas as pd
from jo_io import read_jo
import openpyxl

# ---- tunable business constants (also overridable in the web app) ----
WASTAGE_UPLIFT = 0.00     # wastage is already inside Others% (owner decision 2026-09-02)
DEFAULT_DF_PCT = 0.12     # doctor fee as % of allocated revenue (Set A: Ulthera 12%)
DEFAULT_OTHERS_PCT = 0.10 # marketing/overhead as % of price (Set A: 10%)

BOM_SHEET = "SLC รวมรหัสเก่า-ใหม่ (อัพเดต)"
# The BOM workbook holds THREE separate BOM sheets, not one (owner 2026-09-15: "บาง package ไม่มีต้นทุน
# เช่น Vascular & Hormone Therapy"). Reading only the SLC sheet left every S'Rene wellness and every
# HCN hair/surgery service with no BOM at all — 77 services with revenue / ฿238M booked at zero cost.
# Column layouts differ per sheet, so each is mapped POSITIONALLY to the canonical 12 columns.
# `menu` (S'Rene "Type") is the buffet menu a row belongs to — see the buffet rule in build_service_costs.
BOM_SHEETS = [
    # sheet name,                      col index per canonical field,                        menu col
    (BOM_SHEET, dict(Category=0, MN=1, new_code=2, Service=3, cond=4, Mat_code=5,
                     Mat_new=6, Desc=7, Qty=8, UOM=9, Remark=10, Machine=11), None),
    ("S'Rene",  dict(Category=0, MN=1, new_code=3, Service=4, cond=5, Mat_code=6,
                     Mat_new=7, Desc=8, Qty=9, UOM=10, Remark=11, Machine=12), 2),
    ("HCN",     dict(Category=None, MN=None, new_code=0, Service=1, cond=2, Mat_code=3,
                     Mat_new=4, Desc=5, Qty=6, UOM=7, Remark=8, Machine=9), None),
]
_CANON = ["Category", "MN", "new_code", "Service", "cond", "Mat_code",
          "Mat_new", "Desc", "Qty", "UOM", "Remark", "Machine"]

_NOCONSUME = ["ไม่มี consume", "ไม่มีเครื่อง"]
_PICKONE_HINT = ["เลือก", "pick", "1 item"]


def _num(x, default=np.nan):
    """Parse a Qty token: strip '*', handle ranges '0-3' (take upper), fractions."""
    if x is None:
        return default
    s = str(x).replace("*", "").strip()
    if s == "" or s.lower() == "none":
        return default
    m = re.match(r"^\s*([0-9]*\.?[0-9]+)\s*-\s*([0-9]*\.?[0-9]+)\s*$", s)  # range
    if m:
        return float(m.group(2))          # upper bound (conservative)
    m = re.search(r"[0-9]*\.?[0-9]+", s)
    return float(m.group(0)) if m else default


def normalize_code(x):
    """Repair malformed BOM material codes so they join to the JO/Unit-Cost data:
    strip spaces & stray [] brackets; missing leading F (M2->FM2); transposed MF->FM."""
    if x is None or (isinstance(x, float) and x != x):   # None or NaN
        return None
    s = str(x).strip().strip("[]").strip()
    if not s or s.lower() == "nan":
        return None
    if s[:3] in ("M2-", "M1-", "M3-"):      # missing leading F (e.g. Oligio tip)
        s = "F" + s
    elif s.startswith("MF"):                 # transposed MF2 -> FM2
        s = "FM" + s[2:]
    return s


# A buffet menu header is written in the Remark column on the first row of its block. Most are also
# spelled in the Type column, but NOT all — so a value is accepted as a header when it is either a known
# Type or a short Latin-script title. Thai notes ("เลือกใช้ 1 item", "รหัสเก่า") and qty rules
# ("1-3 CC ได้เข็ม 1 PC") are therefore never mistaken for menu names.
_MENU_TITLE = re.compile(r"^[A-Za-z][A-Za-z0-9''`&\-\. ]{3,39}$")


def _menus_from_remark(rows, cmap, menu_col):
    """Resolve each row's buffet menu. The Type column ALONE is not trustworthy: in the 2026-07 workbook
    the "Metabolism Activator" block (13 rows) still carries Type "Vascular and Hormone Therapy" because
    whoever inserted it never updated column C — which handed Vascular a second recipe and doubled its
    cost (฿1,278 vs ฿679 actually drawn per JO). The Remark header is the maintained one, so it wins;
    Type is the fallback until the first header of that service is seen."""
    def cell(r, i):
        return None if i is None or i >= len(r) else r[i]
    vocab = {str(cell(r, menu_col)).strip() for r in rows if cell(r, menu_col)}
    vocab.discard("")
    out, hdr, cur_code, prev_blank = [], None, None, True
    for r in rows:
        code = cell(r, cmap["new_code"])
        code = str(code).strip() if code not in (None, "") else None
        if code and code != cur_code:              # a new service block resets the menu tracker
            cur_code, hdr = code, None
        mat = cell(r, cmap["Mat_new"])
        blank = mat is None or (isinstance(mat, float) and mat != mat)
        rem = cell(r, cmap["Remark"])
        rem = str(rem).strip() if rem not in (None, "") else ""
        if rem and prev_blank and (rem in vocab or _MENU_TITLE.match(rem)):
            hdr = rem
        typ = cell(r, menu_col)
        out.append(hdr or (str(typ).strip() if typ not in (None, "") else None))
        prev_blank = blank
    return out


def _read_bom_sheet(wb, sheet, cmap, menu_col):
    """One BOM sheet -> canonical dataframe. Blank rows are KEPT: they are the segment
    separators the pick-one heuristic relies on."""
    if sheet not in wb.sheetnames:
        return None
    rows = list(wb[sheet].iter_rows(min_row=2, values_only=True))
    def cell(r, i):
        return None if i is None or i >= len(r) else r[i]
    df = pd.DataFrame([[cell(r, cmap[c]) for c in _CANON] for r in rows], columns=_CANON)
    df["menu"] = _menus_from_remark(rows, cmap, menu_col) if menu_col is not None else None
    df["sheet"] = sheet
    return df


def load_bom(path):
    """Read EVERY BOM sheet (SLC + S'Rene + HCN) into one tidy dataframe of service/material
    rows, preserving blank-row separators as group breaks. A service defined on more than one
    sheet keeps the SLC sheet's rows (it is the maintained master)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    parts, seen = [], set()
    for sheet, cmap, menu_col in BOM_SHEETS:
        d = _read_bom_sheet(wb, sheet, cmap, menu_col)
        if d is None:
            print(f"  ⚠ BOM: ไม่พบชีต {sheet} — ข้าม")
            continue
        codes = set(d["new_code"].ffill().dropna().astype(str).str.strip())
        if parts:                       # later sheets never override the SLC master
            dup = codes & seen
            if dup:
                keep = ~d["new_code"].ffill().astype(str).str.strip().isin(dup)
                d = d[keep]
            print(f"  BOM ชีต {sheet}: {len(codes - seen):,} บริการใหม่ (ซ้ำกับชีตหลัก {len(dup):,} — ใช้ชีตหลัก)")
        else:
            print(f"  BOM ชีต {sheet}: {len(codes):,} บริการ")
        seen |= codes
        parts.append(d)
    wb.close()
    df = pd.concat(parts, ignore_index=True)
    df["Mat_new_raw"] = df["Mat_new"]
    df["Mat_new"] = df["Mat_new"].map(normalize_code)
    df["Mat_code"] = df["Mat_code"].map(
        lambda v: None if (v is None or (isinstance(v, float) and v != v))
        else (str(v).strip().strip("[]").strip() or None))
    # forward-fill service identity across its block (blank Mat_new rows are breaks)
    df["new_code"] = df.groupby("sheet")["new_code"].ffill()
    df = df[df["new_code"].notna()].copy()
    for c in ["Category", "MN", "Service", "Machine", "menu"]:
        df[c] = df.groupby("new_code")[c].ffill().bfill()
    df["is_break"] = df["Mat_new"].isna()
    return df


def load_unit_cost_master(path_q2):
    uc = pd.read_excel(path_q2, sheet_name="Unit Cost")
    uc.columns = ["IN", "UnitPrice"][:uc.shape[1]]
    uc = uc.dropna(subset=["IN"])
    return dict(zip(uc["IN"].astype(str), pd.to_numeric(uc["UnitPrice"], errors="coerce")))


def load_jo_material_cost(path_jo):
    """From JO_Inventory_Detail -> per material (FM code):
       wac    : weighted-avg actual unit cost over the whole file (Σvalue / Σqty)
       usage  : total qty drawn (used for OR-group weighting)
       latest : unit cost on the material's LATEST JO date (weighted over that day's lines)
                — the owner's headline basis (2026-09-03): "ราคาเบิกล่าสุด"
       latest_date : that date (ISO) per material"""
    jo = read_jo(path_jo, usecols=["วันที่", "รหัสสินค้า", "Quantity", "Total Value"])
    jo["q"] = pd.to_numeric(jo["Quantity"], errors="coerce").abs()
    jo["tv"] = pd.to_numeric(jo["Total Value"], errors="coerce").abs()
    jo["d"] = pd.to_datetime(jo["วันที่"], errors="coerce").dt.normalize()
    jo = jo[jo["q"] > 0]
    g = jo.groupby("รหัสสินค้า").agg(val=("tv", "sum"), q=("q", "sum"))
    g["wac"] = g["val"] / g["q"].replace(0, np.nan)
    wac = g["wac"].to_dict()
    usage = g["q"].to_dict()
    last_d = jo.groupby("รหัสสินค้า")["d"].max()
    jl = jo.merge(last_d.rename("ld"), left_on="รหัสสินค้า", right_index=True)
    jl = jl[jl["d"] == jl["ld"]]
    gl = jl.groupby("รหัสสินค้า").agg(val=("tv", "sum"), q=("q", "sum"), d=("d", "max"))
    latest = (gl["val"] / gl["q"].replace(0, np.nan)).to_dict()
    latest_date = {k: (v.strftime("%Y-%m-%d") if pd.notna(v) else None) for k, v in gl["d"].items()}
    return wac, usage, latest, latest_date


def _segment_groups(sub):
    """Split a service's rows into groups on blank(is_break) rows."""
    groups, cur = [], []
    for _, r in sub.iterrows():
        if r["is_break"]:
            if cur:
                groups.append(cur); cur = []
            continue
        cur.append(r)
    if cur:
        groups.append(cur)
    return groups


def _cond_class(r):
    """Classify the BOM 'cond' column (col E): 'fix' = additive, '*'/'**'/'***'… = an
    OR-group id (all rows sharing the same star string are alternatives — pick one),
    'none' = blank (fall back to Qty-'*' / Remark heuristics)."""
    c = r["cond"]
    s = "" if c is None or (isinstance(c, float) and c != c) else str(c).strip()
    if s.lower() == "fix":
        return "fix"
    if s and set(s) <= {"*"}:
        return s
    return "none"


def _is_pickone(grp, force=False):
    """Legacy heuristic — only used for rows whose cond column is blank."""
    if len(grp) <= 1:
        return False
    if force:
        return True
    star = any("*" in str(r["Qty"]) for r in grp)
    hint = any(any(h in str(r["Remark"]).lower() for h in _PICKONE_HINT) for r in grp)
    return star or hint


def _collect_units(grps, force=False):
    """Turn a service's blank-row segments into costing units [(pickone, rows, cond)].
    Rule (2026-09-03 fix): the cond column decides — NOT the '*' in Qty (which appears on
    Fix rows too, e.g. Skinvive '1*').
      Fix rows      -> additive, de-duplicated by material code across the service
                       (the same service block is often pasted twice with small edits)
      '*','**',...  -> rows sharing the same star string are ONE pick-one group across
                       the whole service (members are unioned across duplicate blocks)
      blank cond    -> joins the star group of its own segment when that segment has
                       exactly one; otherwise the legacy Qty/Remark heuristic per segment."""
    if force:                      # unit_map mode=pick_one: every segment is an OR-group
        units, seen = [], set()
        for seg in grps:
            sig = frozenset(str(r["Mat_new"]) for r in seg)
            if sig in seen:
                continue
            seen.add(sig)
            units.append((len(seg) > 1, list(seg), "force"))
        return units
    fixed, stars, loose = {}, {}, []
    for seg in grps:
        seg_stars, seg_none = set(), []
        for r in seg:
            k = _cond_class(r)
            if k == "fix":
                fixed.setdefault(str(r["Mat_new"]), r)
            elif k == "none":
                seg_none.append(r)
            else:
                seg_stars.add(k)
                stars.setdefault(k, {}).setdefault(str(r["Mat_new"]), r)
        if seg_none:
            if len(seg_stars) == 1:
                k = next(iter(seg_stars))
                for r in seg_none:
                    stars[k].setdefault(str(r["Mat_new"]), r)
            else:
                loose.append((_is_pickone(seg_none), seg_none, "none"))
    units = [(False, [r], "fix") for r in fixed.values()]
    for k in sorted(stars):
        mem = list(stars[k].values())
        units.append((len(mem) > 1, mem, k))
    units.extend(loose)
    return units


def _line_cost(r, unit_price_map, key_col):
    rem = str(r["Remark"]).lower()
    if any(k in rem for k in _NOCONSUME):
        return 0.0, True   # (cost, costed_ok)
    key = str(r[key_col]) if r[key_col] is not None else None
    up = unit_price_map.get(key, np.nan)
    qty = _num(r["Qty"], 1.0)
    if np.isnan(up):
        return np.nan, False
    return qty * up, True


def compute_service_cost(grps, unit_price_map, usage_map, key_col, force_pickone=False):
    """Return (total_cost, n_costed, n_total, detail_list) for one service."""
    total, n_ok, n_tot, detail = 0.0, 0, 0, []
    for pickone, grp, cond in _collect_units(grps, force_pickone):
        if pickone:
            costs, weights, ok_any = [], [], False
            for r in grp:
                c, ok = _line_cost(r, unit_price_map, key_col)
                n_tot += 1
                if ok and not np.isnan(c):
                    w = usage_map.get(str(r["Mat_new"]), 0.0) or 0.0
                    costs.append(c); weights.append(w); n_ok += 1; ok_any = True
            if ok_any:
                if sum(weights) > 0:
                    gcost = float(np.average(costs, weights=weights))
                else:
                    gcost = float(np.mean(costs))
                total += gcost
                members = [str(r["Mat_new"]) for r in grp
                           if not np.isnan(_line_cost(r, unit_price_map, key_col)[0])]
                detail.append({"type": "pick_one", "n_alt": len(grp),
                               "cost": round(gcost, 2),
                               "desc": str(grp[0]["Desc"]),
                               "cond": cond, "codes": members})
        else:
            for r in grp:
                c, ok = _line_cost(r, unit_price_map, key_col)
                n_tot += 1
                if ok:
                    n_ok += 1
                    if not np.isnan(c):
                        total += c
                        detail.append({"type": "fixed", "cost": round(c, 2),
                                       "desc": str(r["Desc"]),
                                       "qty": _num(r["Qty"], 1.0),
                                       "cond": cond, "codes": [str(r["Mat_new"])]})
    return round(total, 2), n_ok, n_tot, detail


def _menu_key(name):
    """Normalise a service / buffet-menu name for matching: drop the SRN- prefix, spell '&' as
    'and', keep letters+digits only ("SRN - Vascular & Hormone Therapy" == "Vascular and Hormone Therapy")."""
    s = str(name or "").lower().replace("&", " and ")
    s = re.sub(r"^\s*srn\s*[-–—]?\s*", "", s)
    return re.sub(r"[^a-z0-9]", "", s)


def buffet_menus(sub):
    """The distinct buffet menus of one service (S'Rene 'Type'), or [] when it is not a buffet.
    A buffet lists several complete IV-drip recipes under ONE service code and the customer picks
    ONE (WLW0328001 'SRN - IV Drip Buffet 1 ครั้ง' lists 13). Costing them additively would charge
    all 13 drips, so they are averaged by real JO usage exactly like a star pick-one group."""
    m = sub[sub["Mat_new"].notna()]["menu"].dropna().astype(str).str.strip()
    m = [x for x in m.unique() if x]
    return m if len(m) > 1 else []


def apply_menu_map(bom, menu_map):
    """menu_map: {target_service_id: {"src": source_service_id, "menu": menu name, ...}} from
    bom_menu_map.csv — a Revones service sold on its own that IS one menu of a buffet
    (WHH0501001 'SRN - Vascular & Hormone Therapy' = the buffet's 'Vascular and Hormone Therapy').
    Copies that menu's rows under the target code so the whole pipeline treats it as a normal BOM."""
    if not menu_map:
        return bom, {}
    add, used = [], {}
    for tgt, m in menu_map.items():
        src, menu = str(m.get("src") or ""), str(m.get("menu") or "")
        sub = bom[(bom["new_code"].astype(str) == src)
                  & (bom["menu"].astype(str).str.strip().str.lower() == menu.strip().lower())]
        if sub.empty:
            continue
        cp = sub.copy()
        cp["new_code"] = tgt
        cp["Service"] = m.get("service_name") or f"{menu} (จาก {src})"
        cp["bom_from"] = f"{src}:{menu}"
        add.append(cp)
        used[tgt] = {"src": src, "menu": menu, "n_lines": int(sub["Mat_new"].notna().sum())}
    if not add:
        return bom, {}
    bom = pd.concat([bom] + add, ignore_index=True)
    print(f"  BOM เมนูบุฟเฟต์ → บริการเดี่ยว: {len(used):,} บริการ (bom_menu_map.csv)")
    return bom, used


def load_menu_map(path):
    """bom_menu_map.csv -> {service_id: {src, menu, service_name}} for apply=Y rows."""
    import os
    if not path or not os.path.exists(path):
        return {}
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    out = {}
    for _, r in df.iterrows():
        if str(r.get("apply", "")).strip().upper() != "Y":
            continue
        sid = str(r.get("service_id", "")).strip()
        if sid and str(r.get("src_service", "")).strip() and str(r.get("menu", "")).strip():
            out[sid] = {"src": str(r["src_service"]).strip(), "menu": str(r["menu"]).strip(),
                        "service_name": str(r.get("service_name", "")).strip()}
    return out


def compute_buffet_cost(sub, unit_price_map, usage_map, key_col, menus, seg):
    """A buffet service: cost each menu on its own, then average the menus by how often the JOs
    actually draw them (the same usage weighting a star pick-one group uses). Returns the same
    (total, n_ok, n_tot, detail) tuple as compute_service_cost, with ONE pick_one detail entry
    carrying the per-menu breakdown so the app can show which menus it averaged."""
    rows, tot_ok, tot_all, codes = [], 0, 0, []
    for mn in menus:
        m_sub = sub[sub["menu"].astype(str).str.strip() == mn]
        c, ok, n, det = compute_service_cost(seg(m_sub), unit_price_map, usage_map, key_col)
        if not n:
            continue
        mcodes = [str(x) for d in det for x in (d.get("codes") or [])]
        rows.append({"menu": mn, "cost": round(c, 2), "codes": set(mcodes), "n_ok": ok, "n_tot": n})
        codes += mcodes
        tot_ok += ok; tot_all += n
    if not rows:
        return 0.0, 0, 0, []
    # Weight each menu by JO draws of the materials that make it DISTINCTIVE. Weighting by all of its
    # materials would be meaningless here: every drip shares the same NSS / infusion set / IV catheter,
    # which are drawn tens of thousands of times and swamp the drug that actually identifies the menu.
    shared = set.intersection(*(r["codes"] for r in rows)) if len(rows) > 1 else set()
    for r in rows:
        uniq = r["codes"] - shared
        r["w"] = sum(usage_map.get(x, 0.0) or 0.0 for x in (uniq or r["codes"]))
        r.pop("codes")
    ws = [r["w"] for r in rows]
    cs = [r["cost"] for r in rows]
    total = float(np.average(cs, weights=ws)) if sum(ws) > 0 else float(np.mean(cs))
    detail = [{"type": "pick_one", "n_alt": len(rows), "cost": round(total, 2),
               "desc": f"บุฟเฟต์ — เลือก 1 เมนู จาก {len(rows)} เมนู (ถัวเฉลี่ยตามการเบิกจริง)",
               "cond": "menu", "codes": sorted(set(str(c) for c in codes)),
               "menus": sorted(rows, key=lambda r: -r["cost"])}]
    # n_ok/n_tot are reported as ONE unit so cost_coverage does not read as partial
    return round(total, 2), (1 if tot_ok else 0), 1, detail


def load_bom_overrides(path):
    """bom_overrides.csv -> {service_id: [{code, qty, mode, name, note}]} (apply=Y only).
    mode fix    : add material (qty per 1 SOLD unit — use observed qty_per_unit from the app/BOM_Gap.xlsx)
    mode remove : drop that material from the BOM-derived cost lines"""
    import os
    if not path or not os.path.exists(path):
        return {}
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    out = {}
    for _, r in df.iterrows():
        if str(r.get("apply", "")).strip().upper() != "Y":
            continue
        sid = str(r.get("service_id", "")).strip(); code = normalize_code(r.get("material_code", ""))
        if not sid or not code:
            continue
        try:
            qty = float(r.get("qty") or 1)
        except ValueError:
            qty = 1.0
        out.setdefault(sid, []).append({"code": code, "qty": qty, "mode": (r.get("mode") or "fix").strip().lower(),
                                        "name": r.get("material_name", ""), "note": r.get("note", ""),
                                        "service_name": r.get("service_name", "")})
    return out


def build_service_costs(bom_path, q2_path, jo_path, unit_map=None, overrides=None, menu_map=None):
    """unit_map: {service_id: {"mode":"divide","divisor":N} | {"mode":"pick_one"}}
    — repairs unit-basis mismatches (see unit_map.csv).
    overrides: from load_bom_overrides() — extra/removed materials per service (bom_overrides.csv).
    Cost bases per service:
      std_material_cost : BOM × Unit-Cost master (IN)          -> planning/standard
      act_material_cost : BOM × LATEST JO draw price (FM)      -> headline ("ราคาเบิกล่าสุด")
      avg_material_cost : BOM × whole-file weighted avg (FM)   -> reference ("เฉลี่ยทั้งปี")
    bom_detail entries carry cost (latest) and cost_avg."""
    unit_map = unit_map or {}
    overrides = overrides or {}
    bom = load_bom(bom_path)
    bom, menu_used = apply_menu_map(bom, menu_map or {})
    in_price = load_unit_cost_master(q2_path)                 # IN -> standard price
    wac, usage, latest, _ = load_jo_material_cost(jo_path)   # FM -> actual prices / usage
    jo_names = _jo_product_names(jo_path)

    def price_of(code):
        """(std, act, avg) unit prices for any FM code — BOM map first, else JO directly"""
        lat, avg = latest.get(code, np.nan), wac.get(code, np.nan)
        act = lat if not np.isnan(lat) else avg
        return (avg, act, avg)

    def apply_overrides(sid, detail, detail_avg, std_cost, act_cost, avg_cost, n_ok, n_tot):
        for o in overrides.get(str(sid), []):
            if o["mode"] == "remove":
                keep, keep_avg = [], []
                for b, ba in zip(detail, detail_avg):
                    if o["code"] in (b.get("codes") or []):
                        act_cost -= b["cost"]; avg_cost -= ba["cost"]; std_cost -= b["cost"]
                        n_tot -= 1; n_ok -= 1
                    else:
                        keep.append(b); keep_avg.append(ba)
                detail[:], detail_avg[:] = keep, keep_avg
                continue
            std_u, act_u, avg_u = price_of(o["code"])
            n_tot += 1
            if np.isnan(act_u):
                detail.append({"type": "fixed", "cost": 0.0, "desc": o["name"] or jo_names.get(o["code"], o["code"]),
                               "qty": o["qty"], "cond": "override", "codes": [o["code"]], "override": True,
                               "note": o["note"], "no_price": True})
                detail_avg.append({"cost": 0.0})
                continue
            n_ok += 1
            c_act, c_avg = round(o["qty"] * act_u, 4), round(o["qty"] * avg_u, 4)
            detail.append({"type": "fixed", "cost": c_act, "desc": o["name"] or jo_names.get(o["code"], o["code"]),
                           "qty": o["qty"], "cond": "override", "codes": [o["code"]], "override": True, "note": o["note"]})
            detail_avg.append({"cost": c_avg})
            act_cost += c_act; avg_cost += c_avg; std_cost += c_act
        return round(std_cost, 4), round(act_cost, 4), round(avg_cost, 4), n_ok, n_tot

    fm_to_in = dict(zip(bom["Mat_new"].astype(str), bom["Mat_code"].astype(str)))
    std_by_fm, act_by_fm, avg_by_fm = {}, {}, {}
    for fm in bom["Mat_new"].dropna().astype(str).unique():
        inn = fm_to_in.get(fm)
        std = in_price.get(inn, np.nan)
        avg = wac.get(fm, np.nan)
        lat = latest.get(fm, np.nan)
        std_by_fm[fm] = std if not np.isnan(std) else avg
        avg_by_fm[fm] = avg if not np.isnan(avg) else std
        act_by_fm[fm] = lat if not np.isnan(lat) else avg_by_fm[fm]

    recs = []
    for sid, sub in bom.groupby("new_code"):
        grps = _segment_groups(sub)
        um = unit_map.get(str(sid)) or {}
        fp = um.get("mode") == "pick_one"
        menus = buffet_menus(sub)
        if menus:                     # IV-drip buffet: one menu per visit, not all of them
            std_cost, ns_ok, ns_tot, _ = compute_buffet_cost(sub, std_by_fm, usage, "Mat_new", menus, _segment_groups)
            avg_cost, _, _, detail_avg = compute_buffet_cost(sub, avg_by_fm, usage, "Mat_new", menus, _segment_groups)
            act_cost, na_ok, na_tot, detail = compute_buffet_cost(sub, act_by_fm, usage, "Mat_new", menus, _segment_groups)
        else:
            std_cost, ns_ok, ns_tot, _ = compute_service_cost(grps, std_by_fm, usage, "Mat_new", fp)
            avg_cost, _, _, detail_avg = compute_service_cost(grps, avg_by_fm, usage, "Mat_new", fp)
            act_cost, na_ok, na_tot, detail = compute_service_cost(grps, act_by_fm, usage, "Mat_new", fp)
        std_cost, act_cost, avg_cost, na_ok, na_tot = apply_overrides(sid, detail, detail_avg, std_cost, act_cost, avg_cost, na_ok, na_tot)
        for b, ba in zip(detail, detail_avg):
            b["cost_avg"] = ba["cost"]
        unit_adj = None
        if um.get("mode") == "divide" and um.get("divisor"):
            d = float(um["divisor"])
            std_cost, act_cost, avg_cost = round(std_cost / d, 4), round(act_cost / d, 4), round(avg_cost / d, 4)
            for b in detail:
                b["cost"] = round(b["cost"] / d, 4); b["cost_avg"] = round(b["cost_avg"] / d, 4)
            unit_adj = {"mode": "divide", "divisor": d, "reason": um.get("reason", "")}
        elif fp:
            unit_adj = {"mode": "pick_one", "reason": um.get("reason", "")}
        head = sub.iloc[0]
        recs.append({
            "service_id": sid,
            "service_name": str(head["Service"]) if head["Service"] else "",
            "category": str(head["Category"]) if head["Category"] else "(ไม่ระบุ)",
            "machine": str(head["MN"]) if head["MN"] else "(ไม่ระบุ)",
            "std_material_cost": std_cost,     # per 1 service unit
            "act_material_cost": act_cost,     # latest JO price (headline)
            "avg_material_cost": avg_cost,     # whole-file weighted average (reference)
            "n_materials_costed": na_ok,
            "n_materials_total": na_tot,
            "cost_coverage": round(na_ok / na_tot, 3) if na_tot else None,
            "bom_detail": detail,
            "unit_adj": unit_adj,
            # provenance: which BOM sheet these lines came from, and — for a standalone service that is
            # one menu of a buffet — which buffet + menu (owner: "ทุกอย่างต้องมีที่มาที่ไป")
            "bom_sheet": str(head.get("sheet") or ""),
            "bom_menu": (str(sub["menu"].dropna().iloc[0]) if sub["menu"].notna().any() else ""),
            "bom_menu_src": menu_used.get(str(sid)),
            "bom_is_buffet": bool(menus),
        })
    have = {r["service_id"] for r in recs}
    for sid, ovs in overrides.items():
        if sid in have or not any(o["mode"] == "fix" for o in ovs):
            continue
        detail, detail_avg = [], []
        std_cost, act_cost, avg_cost, n_ok, n_tot = apply_overrides(sid, detail, detail_avg, 0.0, 0.0, 0.0, 0, 0)
        for b, ba in zip(detail, detail_avg):
            b["cost_avg"] = ba["cost"]
        recs.append({
            "service_id": sid, "service_name": ovs[0].get("service_name") or "",
            "category": "(BOM เสริม)", "machine": "(BOM เสริม)",
            "std_material_cost": std_cost, "act_material_cost": act_cost, "avg_material_cost": avg_cost,
            "n_materials_costed": n_ok, "n_materials_total": n_tot,
            "cost_coverage": round(n_ok / n_tot, 3) if n_tot else None,
            "bom_detail": detail, "unit_adj": None, "bom_source": "overrides",
        })
    out = pd.DataFrame(recs)
    return out, bom


def _jo_product_names(path_jo):
    """FM code -> product name from the JO detail (for override lines without a name)."""
    try:
        jo = read_jo(path_jo, usecols=["รหัสสินค้า", "ชื่อสินค้า (Product)"])
        jo = jo.dropna().drop_duplicates("รหัสสินค้า")
        return dict(zip(jo["รหัสสินค้า"].astype(str), jo["ชื่อสินค้า (Product)"].astype(str)))
    except Exception:
        return {}


if __name__ == "__main__":
    import sys, json
    base = sys.argv[1] if len(sys.argv) > 1 else "/mnt/user-data/uploads"
    df, _ = build_service_costs(
        f"{base}/BOM_COGS/20260717_FinalBom.xlsx",
        f"{base}/BOM_COGS/Q2 - Y2025 Peak (1).xlsx",
        f"{base}/BOM_COGS/3_JO_Inventory_Detail_JO ปี 2026.xlsx")
    print("services costed:", len(df))
    print(df.head(12).to_string(index=False))
    print("\nUlthera Shot (NS001010101):")
    print(df[df.service_id == "NS001010101"].T)
