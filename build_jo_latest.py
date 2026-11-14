# -*- coding: utf-8 -*-
"""build_jo_latest.py -> public/jo_latest.json

Owner 2026-10-28 (staff-price tab): "ขอเลข JO ล่าสุดด้วย เพราะ JO แต่ละอัน มันน่าจะมี inv cost อยู่ว่าหัตถการ JO นี้ มีต้นทุน INV เท่าไร".
Per ServiceID:
  last  = the latest JO in Revones (Jo_Master_data.parquet, revenue lines: AccountCode 4*, not CP contracts, not Void)
          {jo, d (date), br (branch), u (units of this service on the JO), p (price/unit on that JO), ns (# services on the JO)}
  inv   = the latest JO that ALSO appears in the JO Inventory file (every *JO_Inventory_Detail*.xlsx here), preferring a JO
          where this is the ONLY service (so the materials belong to it); falls back to the latest mixed JO.
          {jo, d, br, u, ns, cost (Σ|Total Value| of every material drawn on that JO), n (material lines), solo (bool),
           items [[code, name, qty, value] top 8 by value]}
  n_inv = how many JOs of this service are in the inventory file (solo / total)
Inventory source: data/odoo/jo_inventory.csv (LIVE, odoo_jo_inventory.py, run by .\\RUN.bat odoo) when present, else the stale xlsx
(ends 2026-07-31). A JO that was just served may not be withdrawn in Odoo yet, so `inv` can still be older than `last`.
Re-run: py build_jo_latest.py   (RUN.bat calls it; needs ..\\Rental\\data\\Jo_Master_data.parquet or its .csvparts sidecar)
"""
import glob, json, os, sys
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
REV = os.path.normpath(os.path.join(BASE, "..", "Rental", "data", "Jo_Master_data.parquet"))
# 2026-11-14 owner: show every material on the JO (was capped at 8)
MAX_JO_ITEMS = 500
COLS = ["Joborderno", "Branch", "Date", "ContractID", "ServiceID", "ServedSessionConvert", "rc_amount_plan_a", "AccountCode", "Status"]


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


def main():
    out_path = os.path.join(BASE, "public", "jo_latest.json")
    if not os.path.exists(REV) and not os.path.isdir(REV.replace(".parquet", ".csvparts")):
        print("  jo latest: Revones parquet not found — skipped"); return
    r = read_rev(REV)
    r["AccountCode"] = r["AccountCode"].astype(str)
    r = r[r["AccountCode"].str.startswith("4") & ~r["ContractID"].astype(str).str.startswith("CP") & (r["Status"] != "Void")].copy()
    r["Date"] = pd.to_datetime(r["Date"], errors="coerce")
    r["rev"] = pd.to_numeric(r["rc_amount_plan_a"].astype(str).str.replace(",", ""), errors="coerce").fillna(0)
    r["sess"] = pd.to_numeric(r["ServedSessionConvert"], errors="coerce").fillna(0)
    r["ServiceID"] = r["ServiceID"].astype(str).str.strip()
    r["Joborderno"] = r["Joborderno"].astype(str).str.strip()
    js = (r.groupby(["ServiceID", "Joborderno"])
            .agg(d=("Date", "max"), br=("Branch", "first"), u=("sess", "sum"), rev=("rev", "sum")).reset_index())
    js = js[js["u"] > 0]
    ns = r.groupby("Joborderno")["ServiceID"].nunique()
    js["ns"] = js["Joborderno"].map(ns).fillna(1).astype(int)

    # JO inventory: material cost per JO — LIVE Odoo pull first (odoo_jo_inventory.py → data/odoo/jo_inventory.csv, same columns as the
    # xlsx), else the old *JO_Inventory_Detail*.xlsx export (stale, ends 2026-07-31)
    odoo_csv = os.path.join(BASE, "data", "odoo", "jo_inventory.csv")
    paths = [p for p in sorted(glob.glob(os.path.join(BASE, "*JO_Inventory_Detail*.xlsx"))) if not os.path.basename(p).startswith("~$")]
    inv_tot, inv_items, inv_n = {}, {}, {}
    src = ""
    jo = None
    if os.path.exists(odoo_csv):
        jo = pd.read_csv(odoo_csv, encoding="utf-8-sig", dtype={"Job Order No": str, "รหัสสินค้า": str}, low_memory=False)
        src = "Odoo"
        paths = [odoo_csv]
    elif paths:
        src = "xlsx"
        try:
            from jo_io import read_jo
            jo = read_jo(paths if len(paths) > 1 else paths[0])
        except Exception:
            jo = pd.concat([pd.read_excel(p, sheet_name="JO_Inventory_Detail") for p in paths], ignore_index=True)
    if jo is not None:
        inv_last = pd.to_datetime(jo["วันที่"], errors="coerce").max()
        jo = jo.rename(columns={"Job Order No": "jo", "รหัสสินค้า": "code", "ชื่อสินค้า (Product)": "name", "Quantity": "qty", "Total Value": "val"})
        jo["jo"] = jo["jo"].astype(str).str.strip()
        jo["qty"] = pd.to_numeric(jo["qty"], errors="coerce").fillna(0)
        jo["val"] = pd.to_numeric(jo["val"], errors="coerce").fillna(0)
        # net per JO × material (returns come back as + lines), then absolute
        m = jo.groupby(["jo", "code"]).agg(name=("name", "first"), qty=("qty", "sum"), val=("val", "sum")).reset_index()
        m["qty"], m["val"] = -m["qty"], -m["val"]
        m = m[(m["qty"] > 0) | (m["val"] > 0)]
        inv_tot = m.groupby("jo")["val"].sum().to_dict()
        inv_n = m.groupby("jo").size().to_dict()
        for j, g in m.sort_values("val", ascending=False).groupby("jo"):
            inv_items[j] = [[str(c), str(n)[:60], round(float(q), 3), round(float(v), 2)] for c, n, q, v in g[["code", "name", "qty", "val"]].head(MAX_JO_ITEMS).itertuples(index=False)]
    js["in_inv"] = js["Joborderno"].isin(inv_tot.keys())

    out = {}
    js = js.sort_values(["ServiceID", "d", "Joborderno"])
    if jo is None:
        inv_last = None
    for sid, g in js.groupby("ServiceID"):
        L = g.iloc[-1]
        rec = {"last": {"jo": L.Joborderno, "d": L.d.strftime("%Y-%m-%d") if pd.notna(L.d) else "", "br": str(L.br),
                        "u": round(float(L.u), 3), "p": round(float(L.rev / L.u), 2) if L.u else None, "ns": int(L.ns)}}
        gi = g[g["in_inv"]]
        if len(gi):
            solo = gi[gi["ns"] == 1]
            I = (solo if len(solo) else gi).iloc[-1]
            rec["inv"] = {"jo": I.Joborderno, "d": I.d.strftime("%Y-%m-%d") if pd.notna(I.d) else "", "br": str(I.br),
                          "u": round(float(I.u), 3), "ns": int(I.ns), "solo": bool(I.ns == 1),
                          "cost": round(float(inv_tot.get(I.Joborderno, 0)), 2), "n": int(inv_n.get(I.Joborderno, 0)),
                          "items": inv_items.get(I.Joborderno, [])}
            rec["n_inv"] = [int(len(solo)), int(len(gi))]
        out[sid] = rec
    meta = {"rev_last": js["d"].max().strftime("%Y-%m-%d") if len(js) else "",
            "inv_last": inv_last.strftime("%Y-%m-%d") if inv_last is not None and pd.notna(inv_last) else "",
            "inv_src": src, "inv_files": [os.path.basename(p) for p in paths]}
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump({"meta": meta, "svc": out}, f, ensure_ascii=False, separators=(",", ":"))
    print(f"  jo latest: {len(out)} services · {sum(1 for v in out.values() if 'inv' in v)} with an inventory JO "
          f"(Revones to {meta['rev_last']}, inventory [{src or '—'}] to {meta['inv_last']})")


if __name__ == "__main__":
    main()
