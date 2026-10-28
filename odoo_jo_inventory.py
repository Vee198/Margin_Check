"""odoo_jo_inventory.py -> data/odoo/jo_inventory.csv   (run by  .\\RUN.bat odoo  after odoo_purchase.py)

Owner 2026-10-28: "ไม่ค่อยอยากใช้ 3_JO_Inventory_Detail_JO ปี 2026.xlsx เพราะมันไม่ update" — the xlsx is an Odoo export that stops
at 2026-07-31. This script pulls the SAME data live from Odoo, so the JO material cost is as fresh as the day it runs.

Where it lives in Odoo (found 2026-10-28, read-only):
  stock.picking  type "Withdraw" (WID/<branch>-CNI-YYMM-NNNN). The JO is in `ex_docs` ("External Doc") for clinic/OR withdrawals,
                 in `origin` ("Source Document", e.g. "JOHP026050279/TL26000432/อนนท์/IPD") for PHARMACY withdrawals (ex_docs = patient
                 name there), sometimes mistyped ("๋JOSS…" with a stray Thai mark, "Jocw…" lower case) or in `note`. All are searched;
                 the column "พบ JO ในคอลัมน์" says which one matched (External Doc / Source Document / Note, "(ซ่อมรหัส)" = repaired).
  stock.move     one per product on the picking
  stock.valuation.layer   quantity (−issued) / unit_cost / value — the cost actually booked (FIFO/AVCO), the same numbers as the
                 xlsx "Unit Value / Total Value" (checked: WID/BKP-CNI-2601-0003 = JOBK026010006 → Restylane Kysse −1 × 5,521.20,
                 Dressing Set 17.12, Mirror Cannula 58.00 — identical to the xlsx rows).
Output columns = the xlsx column names, so jo_io / build_jo_latest can read either source:
  Job Order No, วันที่ (Bangkok time), เอกสาร (Reference), รหัสสินค้า, ชื่อสินค้า (Product), Lot (blank), Quantity (−issued),
  หน่วย, Unit Value, Total Value, ex_docs (raw), company, svl_id
Re-uses odoo_master.py's OdooSession / OdooRPC (Chrome persistent profile, JSON-RPC from the logged-in tab) — no password stored.
Usage:  py odoo_jo_inventory.py [--since 2026-01-01]
"""
import csv, re, sys
from datetime import datetime, timedelta
from odoo_master import CFG, HERE, OUT, OdooSession, OdooRPC, log, m2o_id, m2o_name

DEST = OUT / "jo_inventory.csv"
JO_RX = re.compile(r"JO[A-Z][A-Z0-9]{0,3}?\d{7,10}(?!\d)")
TAG_RX = re.compile(r"<[^>]+>")
CODE_RX = re.compile(r"^\s*(\[[^\]]*\]\s*)+")


def bkk(ts):
    """Odoo stores UTC; the xlsx (and Revones) use Bangkok time."""
    if not ts:
        return ""
    try:
        return (datetime.strptime(str(ts)[:19], "%Y-%m-%d %H:%M:%S") + timedelta(hours=7)).strftime("%Y-%m-%d %H:%M:%S")
    except ValueError:
        return str(ts)


def read_many(rpc, model, ids, fields, step=2000):
    out = {}
    ids = sorted(set(i for i in ids if i))
    for i in range(0, len(ids), step):
        for r in rpc.call(model, "read", [ids[i:i + step], fields]):
            out[r["id"]] = r
    return out


def main():
    since = "2026-01-01"
    if "--since" in sys.argv:
        since = sys.argv[sys.argv.index("--since") + 1]
    gl_profile = HERE.parent / "GL_Analytics_Odoo" / "profile"
    profile = gl_profile if gl_profile.exists() else HERE / "profile"
    with OdooSession(CFG["url"], profile, CFG["browser"]) as s:
        s.ensure_login(CFG["login_wait_minutes"])
        rpc = OdooRPC(s.page, CFG["company_ids"])
        # the JO number is written in DIFFERENT fields depending on who withdraws (found 2026-10-28, owner's "ไม่พบใน JO" rows):
        #   clinics / OR  → External Doc (ex_docs) "JOHP026050279"                        ฿318.0 M since 2026-01
        #   pharmacy PHM  → Source Document (origin) "JOHP026050279/TL26000432/อนนท์/IPD", ex_docs = patient name   ฿6.0 M
        #   typos         → ex_docs "๋JOSS026060109" (stray Thai tone mark) / "Jocw026060005" (lower case)          ฿1.7 M
        #   a few         → note                                                                                   ฿0.1 M
        # so search all three (case-insensitive) and let JO_RX decide.
        dom = ["|", "|", ["stock_move_id.picking_id.ex_docs", "ilike", "JO"], ["stock_move_id.picking_id.origin", "ilike", "JO"],
               ["stock_move_id.picking_id.note", "ilike", "JO"], ["create_date", ">=", since]]
        log(f"stock.valuation.layer on JO withdrawals since {since}: {rpc.call('stock.valuation.layer', 'search_count', [dom]):,} rows")
        svl, last = [], 0
        while True:   # id-keyset paging (offset paging gets slow on a related-field domain)
            rows = rpc.call("stock.valuation.layer", "search_read", [dom + [["id", ">", last]]],
                            fields=["product_id", "quantity", "unit_cost", "value", "stock_move_id", "create_date", "company_id"],
                            limit=5000, order="id asc")
            if not rows:
                break
            svl += rows
            last = rows[-1]["id"]
            log(f"  svl: {len(svl):,} …")
        moves = read_many(rpc, "stock.move", [m2o_id(r.get("stock_move_id")) for r in svl], ["picking_id", "product_uom", "date"])
        picks = read_many(rpc, "stock.picking", [m2o_id(m.get("picking_id")) for m in moves.values()], ["name", "ex_docs", "origin", "note", "date_done"])
        prods = read_many(rpc, "product.product", [m2o_id(r.get("product_id")) for r in svl], ["default_code", "display_name", "uom_id"])
    OUT.mkdir(parents=True, exist_ok=True)
    cols = ["Job Order No", "วันที่", "เอกสาร (Reference)", "รหัสสินค้า", "ชื่อสินค้า (Product)", "Lot", "Quantity", "หน่วย",
            "Unit Value", "Total Value", "พบ JO ในคอลัมน์", "ex_docs", "origin", "company", "svl_id"]
    k = skip = 0
    with open(DEST, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in svl:
            mv = moves.get(m2o_id(r.get("stock_move_id")), {})
            pk = picks.get(m2o_id(mv.get("picking_id")), {})
            m, where = None, ""
            for fld, lab in (("ex_docs", "External Doc"), ("origin", "Source Document"), ("note", "Note")):
                raw = str(pk.get(fld) or "")
                if not raw or raw == "False":
                    continue
                m = JO_RX.search(raw)
                if m:
                    where = lab
                    break
                m = JO_RX.search(TAG_RX.sub(" ", raw).upper())
                if m:
                    where = lab + " (ซ่อมรหัส)"
                    break
            pr = prods.get(m2o_id(r.get("product_id")), {})
            code = (pr.get("default_code") or "").strip()
            if not m or not code:
                skip += 1
                continue
            name = CODE_RX.sub("", str(pr.get("display_name") or "")).strip()
            w.writerow([m.group(0), bkk(pk.get("date_done") or mv.get("date") or r.get("create_date")), pk.get("name", ""), code, name, "",
                        r.get("quantity"), m2o_name(mv.get("product_uom")) or m2o_name(pr.get("uom_id")), r.get("unit_cost"), r.get("value"),
                        where, pk.get("ex_docs") or "", pk.get("origin") or "", m2o_name(r.get("company_id")), r.get("id")])
            k += 1
    log(f"-> {DEST}  ({k:,} lines, {len({m2o_id(m.get('picking_id')) for m in moves.values()}):,} pickings, skipped {skip:,})")


if __name__ == "__main__":
    main()
