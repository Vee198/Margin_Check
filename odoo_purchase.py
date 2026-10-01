"""odoo_purchase.py -> data/odoo/purchase_lines.csv   (run by  .\\RUN.bat odoo  right after odoo_master.py)

Owner 2026-09-30: "ที่ฉันเจอมาจาก Odoo ในส่วนของ Purchase คุณไป get data มาจากส่วนนี้ให้หน่อย".
Pulls every CONFIRMED purchase-order line (state purchase / done) with the price per PRODUCT BASE UNIT, ex- and
incl-VAT, so build_purchase.py can put "Odoo ซื้อ" next to "JO ล่าสุด" for every material.

Re-uses odoo_master.py's OdooSession / OdooRPC (Chrome persistent profile, JSON-RPC from the logged-in tab,
allowed_company_ids 1,2,3,4,9) — same login, no password stored.
order_id (2026-10-01) = Odoo's purchase.order id so the app can open the PO in Odoo ("ขอเลข PO Reference ... กดเข้าไปดูได้").
Usage:  py odoo_purchase.py [--since 2025-01-01]
"""
import csv, sys
from odoo_master import CFG, HERE, OUT, OdooSession, OdooRPC, log, m2o_id, m2o_name, pick_fields

DEST = OUT / "purchase_lines.csv"
WANT = ["order_id", "partner_id", "date_order", "date_approve", "product_id", "name", "product_qty", "product_uom",
        "product_uom_qty", "price_unit", "price_subtotal", "price_total", "currency_id", "state", "company_id", "qty_received"]


def main():
    since = "2025-01-01"
    if "--since" in sys.argv:
        since = sys.argv[sys.argv.index("--since") + 1]
    gl_profile = HERE.parent / "GL_Analytics_Odoo" / "profile"
    profile = gl_profile if gl_profile.exists() else HERE / "profile"
    with OdooSession(CFG["url"], profile, CFG["browser"]) as s:
        s.ensure_login(CFG["login_wait_minutes"])
        rpc = OdooRPC(s.page, CFG["company_ids"])
        avail = rpc.fields_get("purchase.order.line")
        fields = pick_fields(avail, WANT)
        dom = [["state", "in", ["purchase", "done"]], ["product_id", "!=", False]]
        if "date_order" in avail:
            dom.append(["date_order", ">=", since])
        log(f"purchase.order.line since {since}: {rpc.call('purchase.order.line', 'search_count', [dom]):,} lines")
        rows = rpc.search_read_all("purchase.order.line", dom, fields, batch=CFG["batch"])
        pids = sorted({m2o_id(r.get("product_id")) for r in rows if m2o_id(r.get("product_id"))})
        prod = {}
        for i in range(0, len(pids), 1000):
            for p in rpc.call("product.product", "read", [pids[i:i + 1000], ["default_code", "uom_id"]]):
                prod[p["id"]] = p
    OUT.mkdir(parents=True, exist_ok=True)
    cols = ["order_ref", "order_id", "date_order", "partner", "product_code", "product_name", "qty", "purchase_uom", "base_qty", "base_uom",
            "price_unit", "subtotal", "total", "price_ex_base", "price_incl_base", "currency", "state", "company"]
    k = 0
    with open(DEST, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in rows:
            pr = prod.get(m2o_id(r.get("product_id")), {})
            code = (pr.get("default_code") or "").strip()
            bq = r.get("product_uom_qty")
            base_qty = bq if bq not in (None, False, 0) else r.get("product_qty")
            if not code or not base_qty:
                continue
            sub, tot = float(r.get("price_subtotal") or 0), float(r.get("price_total") or 0)
            w.writerow([m2o_name(r.get("order_id")), m2o_id(r.get("order_id")) or "", r.get("date_order") or r.get("date_approve") or "", m2o_name(r.get("partner_id")),
                        code, r.get("name", ""), r.get("product_qty"), m2o_name(r.get("product_uom")), base_qty,
                        m2o_name(pr.get("uom_id")), r.get("price_unit"), sub, tot, round(sub / base_qty, 6),
                        round((tot or sub) / base_qty, 6), m2o_name(r.get("currency_id")), r.get("state"), m2o_name(r.get("company_id"))])
            k += 1
    log(f"-> {DEST}  ({k:,} lines, {len(prod):,} products)")


if __name__ == "__main__":
    main()
