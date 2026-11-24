# -*- coding: utf-8 -*-
"""build_jo_cost.py -> public/jo_cost.bin  (gzip of the JSON below; tab "🔎 JO Inventory Cost")

Owner 2026-11-24: "สร้าง Tab ใหม่ ชื่อ JO Inventory Cost — JO ที่ค้นหามี Inventory Cost อะไรบ้าง รวมราคาเท่าไร ราคาขายเท่าไร
คิดเป็น Margin กี่% … ช่อง Text search ที่หา Similar Package และเลข JO ได้".

One record per JO served from 2026-01-01 (the period the Odoo withdrawal pull covers):
  services  = Revones Jo_Master_data, revenue lines only (AccountCode 4*, Status ≠ Void) — the SELLING PRICE of the JO is
              Σ rc_amount_plan_a (the same revenue field the rest of the app uses); units = max ServedSessionConvert per service
  materials = every material withdrawn on the JO in Odoo (data/odoo/jo_inventory.csv from odoo_jo_inventory.py, else the
              *JO_Inventory_Detail*.xlsx): net per JO × product × withdrawal document (returns come back as + lines), value =
              Odoo stock valuation (Total Value), and the WID document + the field the JO number was found in, so the owner can
              open the same document in Odoo (Inventory → Transfers → External Doc / Source Document contains <JO>)
Written GZIPPED (≈ 21 MB of JSON → ≈ 3.4 MB) because Cloudflare Pages refuses files over 25 MB and the double-click HTML must stay
small; the app un-gzips it in the browser (DecompressionStream). build_standalone.py inlines it as window.JOCOST_B64.
Compact layout (≈ 120 k JOs):
  {meta:{generated, rev_last, inv_last, inv_src, n_jo, n_inv},
   svc:[[ServiceID, ServiceName], …], mat:[[code, name, uom], …], doc:[[WID ref, where-found], …],
   br:[branch, …],
   jo:{JO:[date 'YYYY-MM-DD', branchIdx, company 0=SLC/1=Lumie, revenue, [[svcIdx, units, rev], …], [[matIdx, qty, value, docIdx], …]]}}
No customer name / ID is written (privacy).
Re-run: py build_jo_cost.py   (RUN.bat runs it after build_jo_latest.py)
Owner check: JOHP026090401 → ราคาขาย ฿88,999.97 · วัสดุ 12 รายการ ฿2,462.76 (WID/ORD-JOB-BX08-2609-0006 + WID/TLH-PHM-2609-0255).
"""
import glob, gzip, json, os, sys
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
REV = os.path.normpath(os.path.join(BASE, "..", "Rental", "data", "Jo_Master_data.parquet"))
COLS = ["company", "Branch", "Joborderno", "Date", "ServiceID", "ServiceName", "ServedSessionConvert", "rc_amount_plan_a",
        "AccountCode", "Status"]
SINCE = "2026-01-01"


def read_rev(path):
    try:
        import pyarrow  # noqa
        return pd.read_parquet(path, columns=COLS)
    except Exception:
        pass
    parts = sorted(glob.glob(os.path.join(path.replace(".parquet", ".csvparts"), "part-*.csv.gz")))
    if parts:
        return pd.concat([pd.read_csv(p, compression="gzip", usecols=lambda c: c in COLS, low_memory=False) for p in parts],
                         ignore_index=True)
    return pd.read_parquet(path, columns=COLS)


def read_inv():
    odoo_csv = os.path.join(BASE, "data", "odoo", "jo_inventory.csv")
    if os.path.exists(odoo_csv):
        return pd.read_csv(odoo_csv, encoding="utf-8-sig", dtype=str, low_memory=False), "Odoo"
    paths = [p for p in sorted(glob.glob(os.path.join(BASE, "*JO_Inventory_Detail*.xlsx"))) if not os.path.basename(p).startswith("~$")]
    if not paths:
        return None, ""
    return pd.concat([pd.read_excel(p, sheet_name="JO_Inventory_Detail", dtype=str) for p in paths], ignore_index=True), "xlsx"


def main():
    out_path = os.path.join(BASE, "public", "jo_cost.bin")
    have_rev = os.path.exists(REV) or os.path.isdir(REV.replace(".parquet", ".csvparts"))
    inv, src = read_inv()
    if inv is None and not have_rev:
        print("  jo cost: no JO inventory and no Revones data — skipped"); return

    # ---- materials (Odoo withdrawals) ----
    mats, mix, docs, dix = [], {}, [], {}
    jmat, inv_last = {}, None
    if inv is not None:
        inv = inv.rename(columns={"Job Order No": "jo", "รหัสสินค้า": "code", "ชื่อสินค้า (Product)": "name", "Quantity": "qty",
                                  "Total Value": "val", "หน่วย": "uom", "เอกสาร (Reference)": "doc", "พบ JO ในคอลัมน์": "where",
                                  "วันที่": "d"})
        for c in ("doc", "where", "uom"):
            if c not in inv:
                inv[c] = ""
        inv["jo"] = inv["jo"].astype(str).str.strip()
        inv["qty"] = pd.to_numeric(inv["qty"], errors="coerce").fillna(0)
        inv["val"] = pd.to_numeric(inv["val"], errors="coerce").fillna(0)
        inv_last = pd.to_datetime(inv["d"], errors="coerce").max()
        inv[["doc", "where", "uom", "name"]] = inv[["doc", "where", "uom", "name"]].fillna("").astype(str)
        g = inv.groupby(["jo", "doc", "code"]).agg(name=("name", "first"), uom=("uom", "first"), where=("where", "first"),
                                                   qty=("qty", "sum"), val=("val", "sum")).reset_index()
        g["qty"], g["val"] = -g["qty"], -g["val"]           # issued = negative in Odoo
        g = g[(g["qty"].abs() > 1e-9) | (g["val"].abs() > 1e-9)]
        for r in g.sort_values(["jo", "val"], ascending=[True, False]).itertuples(index=False):
            if r.code not in mix:
                mix[r.code] = len(mats); mats.append([r.code, r.name[:70], r.uom])
            dk = (r.doc, r.where)
            if dk not in dix:
                dix[dk] = len(docs); docs.append([r.doc, r.where])
            jmat.setdefault(r.jo, []).append([mix[r.code], round(float(r.qty), 3), round(float(r.val), 2), dix[dk]])

    # ---- services + selling price (Revones) ----
    svcs, six, brs, bix, jrec = [], {}, [], {}, {}
    rev_last = None
    if have_rev:
        r = read_rev(REV)
        r["Date"] = pd.to_datetime(r["Date"], errors="coerce")
        r = r[(r["Date"] >= SINCE) & r["AccountCode"].astype(str).str.startswith("4") & (r["Status"] != "Void")].copy()
        r["Joborderno"] = r["Joborderno"].astype(str).str.strip()
        r["ServiceID"] = r["ServiceID"].astype(str).str.strip()
        r["rev"] = pd.to_numeric(r["rc_amount_plan_a"], errors="coerce").fillna(0)
        r["u"] = pd.to_numeric(r["ServedSessionConvert"], errors="coerce").fillna(0)
        rev_last = r["Date"].max()
        head = r.groupby("Joborderno").agg(d=("Date", "max"), br=("Branch", "first"), co=("company", "first"))
        sv = r.groupby(["Joborderno", "ServiceID"]).agg(name=("ServiceName", "first"), u=("u", "max"), rev=("rev", "sum")).reset_index()
        for j, h in head.iterrows():
            b = str(h["br"])
            if b not in bix:
                bix[b] = len(brs); brs.append(b)
            jrec[j] = [h["d"].strftime("%Y-%m-%d") if pd.notna(h["d"]) else "", bix[b], 1 if str(h["co"]) == "Lumie" else 0, 0.0, [], []]
        for x in sv.sort_values(["Joborderno", "rev"], ascending=[True, False]).itertuples(index=False):
            if x.ServiceID not in six:
                six[x.ServiceID] = len(svcs); svcs.append([x.ServiceID, str(x.name)[:80]])
            rec = jrec[x.Joborderno]
            rec[4].append([six[x.ServiceID], round(float(x.u), 3), round(float(x.rev), 2)])
            rec[3] += float(x.rev)

    # JOs with a withdrawal but no Revones revenue line (not served / void / other period) still get a record
    jdate = {}
    if inv is not None:
        jdate = pd.to_datetime(inv["d"], errors="coerce").groupby(inv["jo"]).min().to_dict()
    for j, m in jmat.items():
        if j not in jrec:
            d = jdate.get(j)
            jrec[j] = [d.strftime("%Y-%m-%d") if d is not None and pd.notna(d) else "", -1, -1, 0.0, [], []]
        jrec[j][5] = m
    for v in jrec.values():
        v[3] = round(v[3], 2)
    meta = {"generated": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M"), "since": SINCE, "inv_src": src,
            "inv_last": inv_last.strftime("%Y-%m-%d") if inv_last is not None and pd.notna(inv_last) else "",
            "rev_last": rev_last.strftime("%Y-%m-%d") if rev_last is not None and pd.notna(rev_last) else "",
            "n_jo": len(jrec), "n_inv": len(jmat)}
    raw = json.dumps({"meta": meta, "svc": svcs, "mat": mats, "doc": docs, "br": brs, "jo": jrec}, ensure_ascii=False,
                     separators=(",", ":")).encode("utf-8")
    with open(out_path, "wb") as f:
        f.write(gzip.compress(raw, 9, mtime=0))
    print(f"  jo cost: {len(jrec):,} JOs ({len(jmat):,} with a withdrawal) · Revones to {meta['rev_last']} · "
          f"inventory [{src}] to {meta['inv_last']} → {out_path} ({os.path.getsize(out_path) / 1e6:.1f} MB)")


if __name__ == "__main__":
    main()
