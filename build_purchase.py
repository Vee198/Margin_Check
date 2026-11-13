"""build_purchase.py -> public/purchase_price.json

Second cost source for SLC Margin Studio (owner 2026-09-30: "ต้นทุน Oligio X ควรเป็น 13-14 บาท ... ส่วนแรกมาจาก JO
แต่ที่ฉันเจอมาจาก Odoo ในส่วนของ Purchase ... เทียบว่า JO ได้ xx แต่ Odoo ได้ yy ให้เลือกได้ และควรใกล้เคียง ±5%").

JO_Inventory's "Unit Value" is Odoo's STOCK VALUATION at issue time. For most codes it tracks the purchase price, but not
always: Oligio X tip FM2-79-W03005-04 is valued at 3.50/shot on every JO while the tip really costs 12.90 ex-VAT
(= 13.80 incl. 7 % VAT — exactly the 13.806/shot the Q2 Peak model used). So the app shows both and lets him choose.

Input, first one found:
  1. data/odoo/purchase_lines.csv   <- `.\\RUN.bat odoo` (odoo_master.py pulls purchase.order.line; price per PRODUCT
                                       base unit, ex- and incl-VAT, confirmed orders only)
  2. ../UNIT_COST/Cost per unit.xlsx (sheet "Cost per Unit": Product Code, Cost per Unit, Class) — Finance's own
                                       ex-VAT cost list, used until the Odoo pull has run
Output: public/purchase_price.json
  {src, asof, vat_pct, n, prices: {code: {ex, ex_avg, ex_max, ex_mode, incl, date, n, vendor, uom, src}}}
  ex = latest PO day (qty-weighted) · ex_avg = qty-weighted mean of all PO lines · ex_max = highest · ex_mode = most frequent
  (2 dp, ties → higher). The app picks one with "ราคา Odoo: ล่าสุด / เฉลี่ย / Max / Mode"; incl-VAT = chosen ex × incl/ex.
  `ex` = latest ex-VAT price per base unit, `incl` = latest incl-VAT (from Odoo when available, else ex × 1.07).
  2026-11-13: + med / med_incl / npeer (normal price = median of the other POs within ±365 d), warn (latest PO ±% vs normal,
  when > 25 %), ic = 1 (latest PO bought from a group company), bund = [ref, ex, incl, date, dev, n] (machine-bundle PO, excluded).
  Odoo source also writes  prices[code].ref / .refs (latest 3 PO numbers)  and  po: {ref: {id, d, v, c, st, cur, l:[...]}}
  (every line of those POs) so the app can show "PO P00123" and open what the PO contained.
"""
import json, os, re, sys, datetime
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "public", "purchase_price.json")
VAT = 7.0


FREE_RX = re.compile(r"no\s*-?\s*payment|no\s*pay\b|\bf\.?o\.?c\.?\b|free\s*of\s*charge|\bfree\b|ฟรี|แถม|bonus|sample", re.I)
LINE_RX = re.compile(r"no\s*-?\s*payment|no\s*pay\b|\bf\.?o\.?c\.?\b|free\s*of\s*charge|ฟรี|แถม", re.I)   # narrower: product names
NUM_RX = re.compile(r"\d[\d,]*(?:\.\d+)?")
# whole-PO "No Payment" (owner 2026-10-02: "เค้าจะ Comment ว่า No Payment อันนี้ต้องไม่เอามาคิด") — swap cases, claims, marketing
# support, supplier bonus … all carry the comment on the PO. Itemised notes ("item1: … no payment item2: stock replenishment",
# "รายการที่ 1-3") are partial → left in and listed in po_free_review.csv instead of being guessed.
NOPAY_RX = re.compile(r"no\s*-?\s*pay|nopay|no\s*paym|ไม่คิดเงิน|ไม่ชำระเงิน|ไม่จ่ายเงิน", re.I)
ITEMISED_RX = re.compile(r"item\s*\d|รายการที่\s*\d", re.I)
BUYFREE_RX = re.compile(r"(?:ซื้อ|buy|pro|โปร)?\s*(\d+)\s*(?:แถม|free)\s*(\d+)", re.I)
PACK_RX = re.compile(r"[x×]\s*(\d+)\s*[\]\)]", re.I)     # "[1 ml x 2]" → 2 units per box
# 2026-11-13 (owner: MPT cartridge showed ฿3.09, the real PO price is ฿4.48): PO2610-0632 / PO2610-0210 (28 Oct 2026) bought
# 4 MPT MACHINES together with 1.6 M cartridge shots at ฿2.30–2.47 (normal ฿4.19–4.49), paid in 18 instalments — the
# machine deal pushed the consumable price down, so it is not a unit price for costing (same story as the Oligio X tip,
# PINNED below). A PO × product is a MACHINE BUNDLE when its effective price is ≥ 25 % BELOW the product's normal price
# (median of its other paid POs within ±365 days, ≥ 3 of them) AND the PO also buys equipment (a PPE-* line) or its note
# talks about a machine / instalments. Bundles leave every price statistic (latest / mean / max / mode) and are kept in
# prices[code].bund for display. Other big jumps (|dev| > 25 %) are NOT removed — they are flagged (prices[code].warn) and
# listed by po_audit.py, because a real price change looks the same.
BUNDLE_RX = re.compile(r"สั่งเครื่อง|ซื้อเครื่อง|พร้อมเครื่อง|แถมเครื่อง|แบ่ง(?:ชำระ)?\s*(?:เป็น)?\s*\d+\s*งวด|ผ่อน|instal+ment", re.I)
BUNDLE_DEV, OUTLIER_DEV, WIN_DAYS, MIN_PEERS = -0.25, 0.25, 365, 3
# group companies selling to each other — the price on such a PO is a TRANSFER price (may carry an intercompany margin)
GROUP_VENDOR_RX = re.compile(r"เอสเทติก\s*อานเซอร์|เอสแอลซี\s*อินเตอร์\s*แล็บ|แคลร์\s*เอสเทติก|ลูมิ\s*เฮ้าส์|aesthetic answer|slc inter ?lab|claire aesthetic|lumie house", re.I)


def _foc_numbers(note):
    """numbers written right after a FOC/free word in the PO note: "FOC 20 box (40syringes)" → {20, 40}"""
    out = set()
    for m in FREE_RX.finditer(note or ""):
        seg = note[m.end(): m.end() + 40]
        for n in NUM_RX.findall(seg):
            try:
                out.add(float(n.replace(",", "")))
            except ValueError:
                pass
    return out


def from_odoo(path):
    """Effective purchase cost per PAID base unit (owner 2026-10-02: free lots / "No Payment" / FOC must not dilute the cost —
    PO2609-0287 Skinvive: 20 paid + 40 free on the PO, real cost = 66,500.71 ÷ 20, not ÷ 60).

    A line (or part of it) is FREE when any of:
      0. the PO note says No Payment (swap case / claim / marketing support …) → every line of the PO, quantity AND money
         (an itemised note is not guessed → review file)
      1. price_unit ≤ 0, subtotal ≤ 0 or discount ≥ 99.99 %
      2. its description says No Payment / FOC / free / ฟรี / แถม / bonus / sample
      3. it was received into a lot marked No Payment / FOC (lot_free_qty from odoo_purchase.py) — only that quantity
      4. the PO note says e.g. "FOC 20 box (40syringes)", the PO has ≥ 2 lines of the same product, and a line's quantity
         equals one of the numbers after the FOC word (or ×the pack size in the product name "[1 ml x 2]") → the LAST such
         line is free (FOC lines are keyed after the paid one: PO2508-0160 100 + 40 = 100 × 3,490.80 exactly; PO2601-0305
         100 + 20 = 100 × 3,037.39 exactly; PO2609-0287 20 + 40 = 20 × 3,107.51)
      5. "ซื้อ X แถม Y" / "X free Y" in the note of a single-product PO whose total quantity is a multiple of X+Y → Y/(X+Y)
         of the quantity is free (money kept)
    Per PO × product:  ex = Σ subtotal ÷ Σ paid base qty,  incl = Σ total ÷ Σ paid base qty. Money Odoo spread onto
    lot-/note-free units stays in the numerator (it is the bill: 66,500.71 ÷ 20); a line whose own text says No Payment / ฟรี
    contributes neither quantity nor money. A PO × product with no paid quantity carries no
    price. FOC mentioned in a note that cannot be matched to a line is NOT guessed — it is written to
    data/odoo/po_free_review.csv for a human check."""
    df = pd.read_csv(path, encoding="utf-8-sig", dtype={"product_code": str, "order_ref": str})
    df = df[df["product_code"].fillna("").str.strip() != ""].copy()
    df["product_code"] = df["product_code"].str.strip()
    for c in ("qty", "base_qty", "price_unit", "discount", "subtotal", "total", "price_ex_base", "price_incl_base", "lot_free_qty"):
        if c in df:
            df[c] = pd.to_numeric(df[c], errors="coerce")
        else:
            df[c] = 0.0
    df = df[df["base_qty"] > 0]
    if "currency" in df:                       # foreign-currency POs would mix units — THB only
        df = df[df["currency"].fillna("THB").astype(str).str.upper().isin(["THB", "", "NAN"])]
    for c in ("product_name", "po_note", "lot_free_lots"):
        df[c] = df[c].fillna("").astype(str) if c in df else ""
    df["date"] = pd.to_datetime(df["date_order"], errors="coerce")
    df["why"] = ""
    r1 = (df["price_unit"].fillna(0) <= 0) | (df["subtotal"].fillna(0) <= 0) | (df["discount"].fillna(0) >= 99.99)
    df.loc[r1, "why"] = "ราคา 0 / ส่วนลด 100%"
    r2 = (df["why"] == "") & df["product_name"].str.contains(LINE_RX)
    df.loc[r2, "why"] = "คำอธิบายบรรทัด: ฟรี/No Payment"
    df["free_qty"] = 0.0
    df.loc[df["why"] != "", "free_qty"] = df["base_qty"]
    lot = (df["why"] == "") & (df["lot_free_qty"].fillna(0) > 0)
    df.loc[lot, "free_qty"] = df.loc[lot, ["lot_free_qty", "base_qty"]].min(axis=1)
    df.loc[lot, "why"] = "Lot No Payment: " + df.loc[lot, "lot_free_lots"]
    review = []
    df["whole"] = False                      # whole PO is No Payment → quantity AND money out
    for ref, g in df.groupby("order_ref"):
        note = str(g["po_note"].iloc[0])
        if NOPAY_RX.search(note):
            if ITEMISED_RX.search(note):
                for code, gg in g.groupby("product_code"):
                    review.append({"order_ref": ref, "product_code": code, "product_name": gg["product_name"].iloc[0],
                                   "lines": len(gg), "qty": float(gg["base_qty"].sum()), "po_note": note[:300],
                                   "action": "หมายเหตุ No Payment แบบแยกรายการ — ไม่ได้หัก ตรวจเอง"})
            else:
                df.loc[g.index, "whole"] = True
                df.loc[g.index, "why"] = "PO หมายเหตุ No Payment: " + note[:50]
                df.loc[g.index, "free_qty"] = g["base_qty"]
    cands5 = []
    for (ref, code), g in df[~df["whole"]].groupby(["order_ref", "product_code"]):
        note = str(g["po_note"].iloc[0])
        if (g["why"] != "").any():          # a line is already explained as free (price 0 / text / lot) — the note is about it
            continue
        nums = _foc_numbers(note)
        if not nums:
            continue
        pk = PACK_RX.search(str(g["product_name"].iloc[0]))
        mult = float(pk.group(1)) if pk else 1.0
        want = set(nums) | {n * mult for n in nums}
        cand = g[g["qty"].isin(want) | g["base_qty"].isin(want)]
        if len(g) >= 2 and len(cand):
            lid = pd.to_numeric(cand["line_id"], errors="coerce") if "line_id" in cand else pd.Series(cand.index, index=cand.index)
            i = lid.idxmax()                 # LAST matching line
            df.loc[i, "free_qty"] = df.loc[i, "base_qty"]
            df.loc[i, "why"] = "หมายเหตุ PO: " + note[:60]
            continue
        # 5. buy X free Y on a single-product PO — only a CANDIDATE here; confirmed by the price check below
        ms = BUYFREE_RX.findall(note)
        if len(ms) == 1 and df.loc[df["order_ref"] == ref, "product_code"].nunique() == 1:
            x, y = float(ms[0][0]), float(ms[0][1])
            tq = float(g["base_qty"].sum())
            if x > 0 and y > 0 and y <= x and abs(tq / (x + y) - round(tq / (x + y))) < 1e-9:
                cands5.append((ref, code, list(g.index), x, y, tq, tq / (x + y) * y, note))
                continue
        review.append({"order_ref": ref, "product_code": code, "product_name": g["product_name"].iloc[0],
                       "lines": len(g), "qty": float(g["base_qty"].sum()), "po_note": note[:300],
                       "action": "ไม่ได้หักของฟรี — ตรวจเอง (หมายเหตุมี FOC/แถม แต่จับคู่บรรทัดไม่ได้)"})
    if review:
        rp = os.path.join(os.path.dirname(path), "po_free_review.csv")
        pd.DataFrame(review).to_csv(rp, index=False, encoding="utf-8-sig")
        print(f"  purchase: {len(review)} PO × product with FOC in the note not matched to a line → {rp}")
    # rule 5 needs proof: "ซื้อ 1 แถม 1" fits any even quantity, and Odoo's quantity may or may not already include the bonus.
    # Accept only when freeing Y/(X+Y) of it moves the paid unit price CLOSER to the product's normal price (median of the
    # lines nobody flagged) and within ±25 % of it; otherwise it goes to the review file.
    ok_rows = df[(df["why"] == "") & (df["price_unit"] > 0) & (df["base_qty"] > 0) & (~df["whole"])]
    med = (ok_rows["subtotal"] / ok_rows["base_qty"]).groupby(ok_rows["product_code"]).median()
    for ref, code, idx, x, y, tq, fq, note in cands5:
        sub = float(df.loc[idx, "subtotal"].sum()); m = float(med.get(code, 0) or 0)
        cur, new = sub / tq, (sub / (tq - fq) if tq > fq else 0)
        if m > 0 and new > 0 and abs(new / m - 1) < abs(cur / m - 1) and abs(new / m - 1) <= 0.25:
            left = fq
            for i in sorted(idx, key=lambda j: -float(df.loc[j, "base_qty"])):
                take = min(left, float(df.loc[i, "base_qty"]))
                df.loc[i, "free_qty"] = take
                df.loc[i, "why"] = f"หมายเหตุ PO: ซื้อ {x:g} แถม {y:g} (ราคายืนยัน)"
                left -= take
                if left <= 1e-9:
                    break
        else:
            review.append({"order_ref": ref, "product_code": code, "product_name": df.loc[idx[0], "product_name"], "lines": len(idx),
                           "qty": tq, "po_note": note[:300],
                           "action": f"ซื้อ {x:g} แถม {y:g} — ราคาต่อหน่วยไม่ยืนยันว่าจำนวนรวมของแถมแล้ว ไม่ได้หัก ตรวจเอง"})
    df["paid_qty"] = (df["base_qty"] - df["free_qty"]).clip(lower=0)
    # money: a line whose OWN text says No Payment / ฟรี was not paid for → its amount leaves the numerator too. Lot- and
    # note-based free quantities keep the line's money (Odoo spread the bill over paid + free units, e.g. PO2609-0287).
    df["sub_paid"] = df["subtotal"].where(~(r2 | df["whole"]), 0.0)
    df["tot_paid"] = df["total"].where(~(r2 | df["whole"]), 0.0)
    DF_LINES.clear(); DF_LINES.append(df)
    # ---- per PO × product effective price ----
    pp = df.groupby(["product_code", "order_ref"]).agg(date=("date", "max"), sub=("sub_paid", "sum"), tot=("tot_paid", "sum"),
                                                       paid=("paid_qty", "sum"), freeq=("free_qty", "sum"),
                                                       partner=("partner", "last"), uom=("base_uom", "last")).reset_index()
    pp = pp[(pp["paid"] > 0) & (pp["sub"] > 0)]
    pp["ex"] = pp["sub"] / pp["paid"]
    pp["incl"] = (pp["tot"].where(pp["tot"] > 0, pp["sub"] * (1 + VAT / 100))) / pp["paid"]
    pp = flag_bundles(pp, df)
    BUNDLES.clear(); BUNDLES.append(pp[pp["bundle"]].copy())
    PP_ALL.clear(); PP_ALL.append(pp.copy())
    bund = pp[pp["bundle"]]
    pp = pp[~pp["bundle"]]
    out = {}
    for code, g in pp.groupby("product_code"):
        g = g.sort_values("date")
        last_day = g["date"].max()
        L = g[g["date"] == last_day]
        ex = float(L["sub"].sum() / L["paid"].sum())
        incl = float(L["incl"].mul(L["paid"]).sum() / L["paid"].sum())
        mode = lambda ser: (lambda vc: float(vc[vc == vc.max()].index.max()))(ser.round(2).value_counts())
        # ex_* and incl_* are separate series (a PO booked without VAT has incl == ex — never scale ex by one PO's VAT ratio)
        out[code] = {"ex": round(ex, 4), "ex_avg": round(float(g["sub"].sum() / g["paid"].sum()), 4),
                     "ex_max": round(float(g["ex"].max()), 4), "ex_mode": round(mode(g["ex"]), 4),
                     "incl_avg": round(float(g["incl"].mul(g["paid"]).sum() / g["paid"].sum()), 4),
                     "incl_max": round(float(g["incl"].max()), 4), "incl_mode": round(mode(g["incl"]), 4),
                     "incl": round(incl, 4), "date": last_day.strftime("%Y-%m-%d") if pd.notna(last_day) else "",
                     "n": int(len(g)), "nfree": int((g["freeq"] > 0).sum()), "vendor": str(L["partner"].iloc[-1]),
                     "uom": str(L["uom"].iloc[-1]), "src": "odoo_po"}
        lr = L.iloc[-1]
        if pd.notna(lr["peer_med"]):            # normal price = median of the product's other POs within ±365 days
            out[code]["med"] = round(float(lr["peer_med"]), 4)
            out[code]["med_incl"] = round(float(lr["peer_med_incl"]), 4)
            out[code]["npeer"] = int(lr["npeer"])
            if abs(float(lr["dev"])) > OUTLIER_DEV:
                out[code]["warn"] = round(float(lr["dev"]), 4)   # latest PO ±% vs normal — shown in the app, listed by po_audit.py
        if GROUP_VENDOR_RX.search(str(L["partner"].iloc[-1])):
            out[code]["ic"] = 1                  # latest PO is bought from a group company (transfer price)
    for code, g in bund.groupby("product_code"):   # machine-bundle POs: not used, but shown ("PO bundle ฿2.46 — ไม่ใช้")
        b = g.sort_values("date").iloc[-1]
        rec = out.setdefault(code, {"ex": 0, "incl": 0, "src": "odoo_po", "n": 0})
        rec["bund"] = [str(b["order_ref"]), round(float(b["ex"]), 4), round(float(b["incl"]), 4), b["date"].strftime("%Y-%m-%d"),
                       round(float(b["dev"]), 4), int(len(g))]
    out = {k: v for k, v in out.items() if v.get("ex", 0) > 0 or v.get("bund")}
    # ---- PO references (owner 2026-10-01): latest 3 distinct POs per code (incl. all-free ones, so they can be opened)
    refs_used = set()
    for code, g in pp.groupby("product_code"):          # PO references = the POs the price actually comes from (paid ones)
        rs = []
        for r in g.sort_values("date", ascending=False)["order_ref"].astype(str):
            if r and r != "nan" and r not in rs:
                rs.append(r)
            if len(rs) == 3:
                break
        if code in out and rs:
            out[code]["ref"], out[code]["refs"] = rs[0], rs
            refs_used.update(rs)
    refs_used.update(v["bund"][0] for v in out.values() if v.get("bund"))
    PO_BOOK.clear()
    num = lambda v: round(float(v), 4) if pd.notna(pd.to_numeric(v, errors="coerce")) else None
    for ref, g in df[df["order_ref"].astype(str).isin(refs_used)].groupby("order_ref"):
        h = g.iloc[0]
        eff = {}
        for code, gg in g.groupby("product_code"):
            pq = float(gg["paid_qty"].sum())
            eff[code] = [round(pq, 4), round(float(gg["free_qty"].sum()), 4),
                         round(float(gg["sub_paid"].sum()) / pq, 4) if pq > 0 else None,
                         round(float(gg["tot_paid"].sum()) / pq, 4) if pq > 0 else None]
        PO_BOOK[str(ref)] = {
            "id": int(h["order_id"]) if "order_id" in g and pd.notna(pd.to_numeric(h["order_id"], errors="coerce")) else None,
            "d": str(h.get("date_order", ""))[:10], "v": str(h.get("partner", "")), "c": str(h.get("company", "")),
            "st": str(h.get("state", "")), "cur": str(h.get("currency", "")), "note": str(h.get("po_note", ""))[:200],
            "e": eff,
            "l": [[str(r.get("product_code") or ""), str(r.get("product_name") or "")[:80], num(r.get("qty")),
                   str(r.get("purchase_uom") or ""), num(r.get("price_unit")), num(r.get("subtotal")), num(r.get("total")),
                   num(r.get("free_qty")) or 0, str(r.get("why") or "")]
                  for _, r in g.iterrows()]}
    return out, "Odoo purchase.order.line (data/odoo/purchase_lines.csv) · หักของฟรี/No Payment"


def flag_bundles(pp, df):
    """per PO × product: peer_med (median ex of the product's OTHER paid POs within ±WIN_DAYS), dev = ex ÷ peer_med − 1,
    bundle = dev ≤ BUNDLE_DEV and (the PO has a PPE-* equipment line or BUNDLE_RX in its note)."""
    ppe = set(df.loc[df["product_code"].str.startswith("PPE-"), "order_ref"].astype(str))
    note = df.groupby("order_ref")["po_note"].first()
    bnote = {r for r, n in note.items() if BUNDLE_RX.search(str(n or ""))}
    pp = pp.copy()
    pp["peer_med"], pp["peer_med_incl"], pp["npeer"], pp["dev"] = float("nan"), float("nan"), 0, 0.0
    win = pd.Timedelta(days=WIN_DAYS)
    for code, g in pp.groupby("product_code"):
        if len(g) <= MIN_PEERS:
            continue
        d, ex, inc, refs = g["date"].values, g["ex"].values, g["incl"].values, g["order_ref"].values
        for k, i in enumerate(g.index):
            m = (refs != refs[k]) & (abs(d - d[k]) <= win.to_timedelta64())
            if m.sum() >= MIN_PEERS:
                med = float(pd.Series(ex[m]).median())
                pp.at[i, "peer_med"], pp.at[i, "peer_med_incl"], pp.at[i, "npeer"] = med, float(pd.Series(inc[m]).median()), int(m.sum())
                pp.at[i, "dev"] = ex[k] / med - 1 if med > 0 else 0.0
    ref = pp["order_ref"].astype(str)
    pp["bundle"] = (pp["dev"] <= BUNDLE_DEV) & (ref.isin(ppe) | ref.isin(bnote)) & ~pp["product_code"].str.startswith("PPE-")
    return pp


BUNDLES, PP_ALL = [], []
PO_BOOK = {}   # {order_ref: {id, d, v, c, st, cur, note, e:{code:[paid_qty, free_qty, ex/paid, incl/paid]},
#                 l: [[code, name, qty, uom, price_unit, subtotal, total, free_base_qty, why_free]]}}
DF_LINES = []


def from_cost_per_unit(path):
    df = pd.read_excel(path, sheet_name=0)
    df.columns = ["code", "cpu", "cls"][:len(df.columns)] + list(df.columns[3:])
    df["code"] = df["code"].astype(str).str.strip()
    df["cpu"] = pd.to_numeric(df["cpu"], errors="coerce")
    df = df[df["cpu"] > 0]
    out = {r.code: {"ex": round(float(r.cpu), 4), "ex_avg": round(float(r.cpu), 4),
                    "incl": round(float(r.cpu) * (1 + VAT / 100), 4), "date": "", "n": 0, "vendor": "",
                    "uom": "", "cls": str(getattr(r, "cls", "")), "src": "cost_per_unit"} for r in df.itertuples()}
    mt = datetime.datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d")
    return out, f"Cost per unit.xlsx ({mt}, ex-VAT; incl = ×1.07)"



# Owner-pinned unit costs (2026-10-14): Oligio X tip FM2-79-W03005-04 was bought together with the machines (the PO bundles a
# free tip with each device), so the per-line Odoo price is distorted. Owner: "ใช้ PO2511-0122 เท่านั้น: ซื้อ 10,593,000.57 บาท
# จำนวน 2,046,000 ชิ้น → ต้นทุน 5.18". Total incl. VAT / qty = 5.1774 ; untaxed 9,900,000.50 / qty = 4.8387.
PINNED = {
    "FM2-79-W03005-04": {"po": "PO2511-0122", "untaxed": 9900000.50, "total": 10593000.57, "qty": 2046000, "date": "2025-11"},
}


def apply_pins(prices):
    for code, pn in PINNED.items():
        ex = round(pn["untaxed"] / pn["qty"], 6)
        inc = round(pn["total"] / pn["qty"], 6)
        r = dict(prices.get(code) or {})
        r.update({"ex": ex, "ex_avg": ex, "ex_max": ex, "ex_mode": ex, "incl": inc, "incl_avg": inc, "incl_max": inc,
                  "incl_mode": inc, "ref": pn["po"], "refs": [pn["po"]], "n": 1, "pinned": True, "date": pn.get("date", r.get("date", ""))})
        for k in ("warn", "ic", "med", "med_incl", "npeer"):   # an owner-pinned price is the decision — no "abnormal" flags
            r.pop(k, None)
        prices[code] = r
    return prices

def main():
    cands = [os.path.join(BASE, "data", "odoo", "purchase_lines.csv"),
             os.path.join(BASE, "..", "UNIT_COST", "Cost per unit.xlsx"),
             os.path.join(BASE, "data", "Cost per unit.xlsx"),
             os.path.join(BASE, "Cost per unit.xlsx")]
    prices, src = {}, ""
    for p in cands:
        if os.path.exists(p):
            prices, src = (from_odoo(p) if p.endswith(".csv") else from_cost_per_unit(p))
            if prices:
                break
    prices = apply_pins(prices or {})
    if not prices:
        print("  purchase: no source found (run .\\RUN.bat odoo, or put 'Cost per unit.xlsx' in ..\\UNIT_COST) — skipped")
        payload = {"src": "", "asof": "", "vat_pct": VAT, "n": 0, "prices": {}}
    else:
        # keep only codes the app can use (materials drawn through JO) and drop empty fields — the file is inlined in the
        # double-click HTML, which must stay under the 20 MB device-transfer limit
        try:
            md = json.load(open(os.path.join(BASE, "public", "margin_data.json"), encoding="utf-8"))
            used = set(md.get("products", {}).keys())
            for s in md.get("services", []):
                for b in s.get("bom_detail") or []:
                    used.update(b.get("codes") or [])
            if used:
                prices = {k: v for k, v in prices.items() if k in used}
        except Exception:
            pass
        prices = {k: {a: b for a, b in v.items() if b not in ("", None, 0) or a in ("ex", "incl")} for k, v in prices.items()}
        payload = {"src": src, "asof": datetime.date.today().isoformat(), "vat_pct": VAT, "n": len(prices), "prices": prices,
                   "odoo_url": "https://odoo.slc-group.com"}
        if PO_BOOK:
            keep = {r for v in prices.values() for r in v.get("refs", [])}
            payload["po"] = {k: v for k, v in PO_BOOK.items() if k in keep}
            print(f"  purchase: {len(payload['po'])} purchase orders kept for the PO-detail view")
        print(f"  purchase: {len(prices)} product prices from {src}")
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))


if __name__ == "__main__":
    main()
