"""odoo_purchase.py -> data/odoo/purchase_lines.csv   (run by  .\\RUN.bat odoo  right after odoo_master.py)

Owner 2026-09-30: "ที่ฉันเจอมาจาก Odoo ในส่วนของ Purchase คุณไป get data มาจากส่วนนี้ให้หน่อย".
Pulls every CONFIRMED purchase-order line (state purchase / done) with the price per PRODUCT BASE UNIT, ex- and
incl-VAT, so build_purchase.py can put "Odoo ซื้อ" next to "JO ล่าสุด" for every material.

Free goods (owner 2026-10-02: "skinvive มี Lot ที่เป็นของฟรี เค้าจะ Comment ว่า No Payment อันนี้ต้องไม่เอามาคิด … PO2609-0287
มีฟรี 20 ดังนั้นต้นทุนจริงต้องเป็น 66,500.71 / 20 … แก้ทุก Product"): this script only COLLECTS the evidence, build_purchase.py
decides. Extra columns per line:
  line_id, discount, qty_invoiced      purchase.order.line
  po_note                              purchase.order.notes (HTML stripped) — e.g. "FOC 20 box (40syringes)"
  lot_free_qty, lot_free_lots          quantity received on this line into LOTS whose text says "No Payment" / FOC / ฟรี / แถม
                                       (stock.lot text fields → stock.move.line → stock.move.purchase_line_id)
Re-uses odoo_master.py's OdooSession / OdooRPC (Chrome persistent profile, JSON-RPC from the logged-in tab,
allowed_company_ids 1,2,3,4,9) — same login, no password stored. order_id = purchase.order id (opens the PO in Odoo).
Usage:  py odoo_purchase.py [--since 2025-01-01]
"""
import csv, re, sys
from odoo_master import CFG, HERE, OUT, OdooSession, OdooRPC, log, m2o_id, m2o_name, pick_fields

DEST = OUT / "purchase_lines.csv"
WANT = ["id", "order_id", "partner_id", "date_order", "date_approve", "product_id", "name", "product_qty", "product_uom",
        "product_uom_qty", "price_unit", "discount", "price_subtotal", "price_total", "currency_id", "state", "company_id",
        "qty_received", "qty_invoiced"]
FREE_WORDS = ["no payment", "nopayment", "no pay", "foc", "f.o.c", "free of charge", "ฟรี", "แถม"]


def strip_html(s):
    if not s or s is False:
        return ""
    s = re.sub(r"<br\s*/?>|</p>", " ", str(s), flags=re.I)
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", s)).strip()


def free_lots(rpc):
    """{purchase_line_id: [qty, set(lot names)]} for lots whose text marks them as free (No Payment / FOC …)."""
    out = {}
    try:
        lf = rpc.fields_get("stock.lot")
    except Exception as e:
        log(f"stock.lot not readable ({e}) — lot-level 'No Payment' check skipped"); return out
    txt = [f for f, d in lf.items() if d.get("type") in ("char", "text", "html") and d.get("store", True)
           and (f in ("name", "ref", "note") or any(k in f.lower() for k in ("note", "comment", "remark", "descr", "x_")))]
    lots = {}
    for f in txt:
        for w in FREE_WORDS:
            try:
                for r in rpc.call("stock.lot", "search_read", [[[f, "ilike", w]]], fields=["name", "product_id"], limit=20000):
                    lots[r["id"]] = r["name"]
            except Exception:
                pass
    log(f"stock.lot marked free (No Payment/FOC/ฟรี/แถม in {', '.join(txt)}): {len(lots):,} lots")
    if not lots:
        return out
    mf = rpc.fields_get("stock.move.line")
    qf = "quantity" if "quantity" in mf else "qty_done"
    ids = list(lots)
    mls = []
    for i in range(0, len(ids), 500):
        mls += rpc.search_read_all("stock.move.line", [["lot_id", "in", ids[i:i + 500]]], ["move_id", "lot_id", qf])
    mids = sorted({m2o_id(m.get("move_id")) for m in mls if m2o_id(m.get("move_id"))})
    pl = {}
    for i in range(0, len(mids), 1000):
        for mv in rpc.call("stock.move", "read", [mids[i:i + 1000], ["purchase_line_id"]]):
            if m2o_id(mv.get("purchase_line_id")):
                pl[mv["id"]] = m2o_id(mv["purchase_line_id"])
    for m in mls:
        lid = pl.get(m2o_id(m.get("move_id")))
        if lid:
            o = out.setdefault(lid, [0.0, set()])
            o[0] += float(m.get(qf) or 0)
            o[1].add(str(lots.get(m2o_id(m.get("lot_id")), "")))
    log(f"  → {len(out):,} purchase lines received (partly) into free lots")
    return out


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
        oids = sorted({m2o_id(r.get("order_id")) for r in rows if m2o_id(r.get("order_id"))})
        notes = {}
        of = rpc.fields_get("purchase.order")
        if "notes" in of:
            for i in range(0, len(oids), 1000):
                for o in rpc.call("purchase.order", "read", [oids[i:i + 1000], ["notes"]]):
                    notes[o["id"]] = strip_html(o.get("notes"))
        lotfree = free_lots(rpc)
    OUT.mkdir(parents=True, exist_ok=True)
    cols = ["order_ref", "order_id", "line_id", "date_order", "partner", "product_code", "product_name", "qty", "purchase_uom",
            "base_qty", "base_uom", "price_unit", "discount", "subtotal", "total", "price_ex_base", "price_incl_base", "currency",
            "state", "company", "qty_invoiced", "po_note", "lot_free_qty", "lot_free_lots"]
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
            lf = lotfree.get(r.get("id"), [0, set()])
            w.writerow([m2o_name(r.get("order_id")), m2o_id(r.get("order_id")) or "", r.get("id", ""),
                        r.get("date_order") or r.get("date_approve") or "", m2o_name(r.get("partner_id")),
                        code, r.get("name", ""), r.get("product_qty"), m2o_name(r.get("product_uom")), base_qty,
                        m2o_name(pr.get("uom_id")), r.get("price_unit"), r.get("discount") or 0, sub, tot, round(sub / base_qty, 6),
                        round((tot or sub) / base_qty, 6), m2o_name(r.get("currency_id")), r.get("state"), m2o_name(r.get("company_id")),
                        r.get("qty_invoiced", ""), notes.get(m2o_id(r.get("order_id")), ""), round(lf[0], 4) or "",
                        "|".join(sorted(x for x in lf[1] if x))])
            k += 1
    log(f"-> {DEST}  ({k:,} lines, {len(prod):,} products)")


if __name__ == "__main__":
    main()
