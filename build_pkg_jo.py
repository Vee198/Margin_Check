# -*- coding: utf-8 -*-
"""build_pkg_jo.py -> public/pkg_jo.json

Owner 2026-10-28 (staff-price tab): "Search ราคาจาก Package master ได้ไหมว่ามันขายราคาเท่าไร และต้นทุนก็เอาจาก JO … เทียบ Similar score กันได้
กี่ % เอาให้ Similar score มากที่สุด และเอา JO นั้นมาใช้เป็นต้นทุน ส่วนราคาก็เอาจาก Package Master".

For every active Revones Master Package (public/master_package.json, build_master_package.py) find the real JOs whose SERVICE MIX is the
most similar to the package's service components, and take that JO's material (INV) cost.
  package set P = ServiceIDs of the package's SV lines (PD = product lines are not services → not in the score)
  JO set J      = ServiceIDs served on the JO (Revones Jo_Master_data, Status ≠ Void, ServedSessionConvert > 0)
  JO cost is scaled to the PACKAGE's units through its main shared service (k = package qty ÷ units served on the JO)
  score         = Jaccard |P ∩ J| ÷ |P ∪ J| × 100   (100 = the JO did exactly the package's services, nothing more, nothing less)
  cov           = |P ∩ J| ÷ |P| × 100             (how much of the package the JO covers)
Only JOs that HAVE a material withdrawal are candidates (cost source: data/odoo/jo_inventory.csv from odoo_jo_inventory.py, else the
*JO_Inventory_Detail*.xlsx). Ranking: score ↓, then cov ↓; among the JOs tied on the best score the one whose scaled cost is the MEDIAN is used
(newest on a tie) — a single odd JO cannot set the cost. JO cost = Σ net value of every material withdrawn on it.
Output {meta:{generated, inv_src, inv_last, rev_last, n_pk, n_match}, pk:{package_id:{best:{jo,d,br,score,cov,cost,ns,miss[],extra[],items[≤8]},
alt:[{jo,d,br,score,cov,cost,jo_cost,k,n,ns,miss,extra}…≤4], n_cand, same:<# JOs with the best score>, med:<median cost of those>}}}
+ top-level jo:{JO: items[[code,name,qty,val]≤8]} for every JO referenced (best + alternatives) → drill-down for any choice.
Re-run: py build_pkg_jo.py   (RUN.bat runs it after build_master_package.py)
"""
import glob, json, os, sys
from collections import defaultdict
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
REV = os.path.normpath(os.path.join(BASE, "..", "Rental", "data", "Jo_Master_data.parquet"))
# 2026-11-14 owner: "โชว์ทั้งหมดเลย หัวหน้าไม่เชื่อถ้าเห็นแค่ 8" — no longer capped at 8 (every material on the JO)
MAX_JO_ITEMS = 500
COLS = ["Joborderno", "Branch", "Date", "ServiceID", "ServedSessionConvert", "Status"]


def read_rev(path):
    try:
        import pyarrow  # noqa
        return pd.read_parquet(path, columns=COLS)
    except Exception:
        pass
    parts = sorted(glob.glob(os.path.join(path.replace(".parquet", ".csvparts"), "part-*.csv.gz")))
    if parts:
        return pd.concat([pd.read_csv(p, compression="gzip", usecols=COLS, low_memory=False) for p in parts], ignore_index=True)
    return pd.read_parquet(path, columns=COLS)


def read_inv():
    odoo_csv = os.path.join(BASE, "data", "odoo", "jo_inventory.csv")
    if os.path.exists(odoo_csv):
        return pd.read_csv(odoo_csv, encoding="utf-8-sig", dtype={"Job Order No": str, "รหัสสินค้า": str}, low_memory=False), "Odoo"
    paths = [p for p in sorted(glob.glob(os.path.join(BASE, "*JO_Inventory_Detail*.xlsx"))) if not os.path.basename(p).startswith("~$")]
    if not paths:
        return None, ""
    return pd.concat([pd.read_excel(p, sheet_name="JO_Inventory_Detail") for p in paths], ignore_index=True), "xlsx"


def main():
    mp_path = os.path.join(BASE, "public", "master_package.json")
    if not os.path.exists(mp_path):
        print("  pkg↔JO: public/master_package.json missing — skipped"); return
    mp = json.load(open(mp_path, encoding="utf-8"))
    inv, src = read_inv()
    if inv is None or (not os.path.exists(REV) and not os.path.isdir(REV.replace(".parquet", ".csvparts"))):
        print("  pkg↔JO: no JO inventory / Revones data — skipped"); return
    inv = inv.rename(columns={"Job Order No": "jo", "รหัสสินค้า": "code", "ชื่อสินค้า (Product)": "name", "Quantity": "qty", "Total Value": "val"})
    inv["jo"] = inv["jo"].astype(str).str.strip()
    inv["qty"] = pd.to_numeric(inv["qty"], errors="coerce").fillna(0)
    inv["val"] = pd.to_numeric(inv["val"], errors="coerce").fillna(0)
    inv_last = pd.to_datetime(inv["วันที่"], errors="coerce").max()
    m = inv.groupby(["jo", "code"]).agg(name=("name", "first"), qty=("qty", "sum"), val=("val", "sum")).reset_index()
    m["qty"], m["val"] = -m["qty"], -m["val"]
    m = m[(m["qty"] > 0) | (m["val"] > 0)]
    cost = m.groupby("jo")["val"].sum().to_dict()
    nlin = m.groupby("jo").size().to_dict()

    r = read_rev(REV)
    r = r[(r["Status"] != "Void")].copy()
    r["sess"] = pd.to_numeric(r["ServedSessionConvert"], errors="coerce").fillna(0)
    r = r[r["sess"] > 0]
    r["Joborderno"] = r["Joborderno"].astype(str).str.strip()
    r["ServiceID"] = r["ServiceID"].astype(str).str.strip()
    r = r[r["Joborderno"].isin(cost.keys())]
    r["Date"] = pd.to_datetime(r["Date"], errors="coerce")
    jinfo = r.groupby("Joborderno").agg(d=("Date", "max"), br=("Branch", "first"))
    jdate = {j: (d.value if pd.notna(d) else 0) for j, d in jinfo["d"].items()}
    jds = {j: (d.strftime("%Y-%m-%d") if pd.notna(d) else "") for j, d in jinfo["d"].items()}
    jbr = jinfo["br"].astype(str).to_dict()
    jitems = {}
    for j, g in m.sort_values("val", ascending=False).groupby("jo"):
        jitems[j] = [[str(c), str(n)[:60], round(float(q), 3), round(float(v), 2)] for c, n, q, v in g[["code", "name", "qty", "val"]].head(MAX_JO_ITEMS).itertuples(index=False)]
    jset = r.groupby("Joborderno")["ServiceID"].agg(lambda s: frozenset(s)).to_dict()
    # units of each service on each JO — Revones repeats a service line per accounting entry, so take the MAX per JO×ServiceID, never the sum
    jsess = r.groupby(["Joborderno", "ServiceID"])["sess"].max().to_dict()
    idx = defaultdict(set)
    for j, ss in jset.items():
        for s in ss:
            idx[s].add(j)
    rev_last = r["Date"].max()

    out, n_match, used_jo = {}, 0, set()
    for pk in mp.get("pk", []):
        P = {str(l[0]).strip() for l in pk.get("lines", []) if len(l) > 2 and l[2] == "SV" and l[0]}
        if not P:
            continue
        cand = set().union(*(idx.get(s, set()) for s in P))
        if not cand:
            continue
        # package units per service (Σ qty of its SV lines) and line value → the "main" service = highest line price
        pq, pv = defaultdict(float), defaultdict(float)
        for l in pk.get("lines", []):
            if len(l) > 4 and l[2] == "SV" and l[0]:
                pq[str(l[0]).strip()] += float(l[3] or 0)
                pv[str(l[0]).strip()] += float(l[4] or 0)

        def scale(j):
            """JO cost is for the units served on THAT JO; bring it to the package's units through the main shared service
            (Ulthera 1 shot vs a 500-shot JO → ÷500; a surgery 1 vs 1 → ×1)."""
            sh = [x for x in P & jset[j]]
            if not sh:
                return 1.0
            mainsv = max(sh, key=lambda x: (pv.get(x, 0), pq.get(x, 0)))
            js = jsess.get((j, mainsv), 0) or 0
            return (pq.get(mainsv, 1) or 1) / js if js > 0 else 1.0

        rows = []
        for j in cand:
            J = jset[j]
            inter = len(P & J)
            rows.append((inter / len(P | J), inter / len(P), jdate.get(j, 0), j))
        rows.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)
        top = rows[0]
        same = [x for x in rows if abs(x[0] - top[0]) < 1e-9 and abs(x[1] - top[1]) < 1e-9]
        # among the equally-similar JOs pick the one whose (scaled) cost is the MEDIAN — robust against a JO that withdrew stock for
        # something else (one Diode-laser JO carried ฿21,596 of materials); newest wins a tie
        sc = sorted(((cost.get(x[3], 0) * scale(x[3]), x[2], x[3]) for x in same), key=lambda y: (y[0], y[1]))
        vals = [y[0] for y in sc]
        med = (vals[(len(vals) - 1) // 2] + vals[len(vals) // 2]) / 2   # sc is sorted by cost
        pick = min(sc, key=lambda y: (abs(y[0] - med), -y[1]))
        jb = pick[2]
        J = jset[jb]
        d = lambda j: jds.get(j, "")
        out[pk["id"]] = {
            "best": {"jo": jb, "d": d(jb), "br": jbr.get(jb, ""), "score": round(top[0] * 100, 1), "cov": round(top[1] * 100, 1),
                     "cost": round(float(cost.get(jb, 0) * scale(jb)), 2), "jo_cost": round(float(cost.get(jb, 0)), 2),
                     "k": round(scale(jb), 6), "n": int(nlin.get(jb, 0)), "ns": len(J),
                     "miss": sorted(P - J), "extra": sorted(J - P)[:12],
                     "items": jitems.get(jb, [])},
            # every alternative carries the same drill-down fields as best (owner 2026-10-30: "Dig down ได้ทุกช่อง") —
            # its materials live once in the top-level `jo` dict (many packages share the same JOs)
            "alt": [{"jo": x[3], "d": d(x[3]), "br": jbr.get(x[3], ""), "score": round(x[0] * 100, 1), "cov": round(x[1] * 100, 1),
                     "cost": round(float(cost.get(x[3], 0) * scale(x[3])), 2), "jo_cost": round(float(cost.get(x[3], 0)), 2),
                     "k": round(scale(x[3]), 6), "n": int(nlin.get(x[3], 0)), "ns": len(jset[x[3]]),
                     "miss": sorted(P - jset[x[3]]), "extra": sorted(jset[x[3]] - P)[:12]} for x in rows if x[3] != jb][:4],
            "n_cand": len(rows), "same": len(same),
            "med": round(med, 2),
        }
        for o in [jb] + [a["jo"] for a in out[pk["id"]]["alt"]]:
            used_jo.add(o)
        n_match += 1
    meta = {"generated": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M"), "inv_src": src,
            "inv_last": inv_last.strftime("%Y-%m-%d") if pd.notna(inv_last) else "",
            "rev_last": rev_last.strftime("%Y-%m-%d") if pd.notna(rev_last) else "", "n_pk": len(mp.get("pk", [])), "n_match": n_match}
    with open(os.path.join(BASE, "public", "pkg_jo.json"), "w", encoding="utf-8") as f:
        json.dump({"meta": meta, "pk": out, "jo": {j: jitems.get(j, []) for j in sorted(used_jo)}}, f, ensure_ascii=False, separators=(",", ":"))
    sc = [v["best"]["score"] for v in out.values()]
    print(f"  pkg↔JO: {n_match:,} of {meta['n_pk']:,} packages matched to a JO with cost [{src} to {meta['inv_last']}] · "
          f"score 100%: {sum(1 for s in sc if s >= 99.9):,} · ≥50%: {sum(1 for s in sc if s >= 50):,}")


if __name__ == "__main__":
    main()
