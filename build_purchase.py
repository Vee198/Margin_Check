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
  {src, asof, vat_pct, n, prices: {code: {ex, ex_avg, incl, date, n, vendor, uom, src}}}
  `ex` = latest ex-VAT price per base unit, `incl` = latest incl-VAT (from Odoo when available, else ex × 1.07).
"""
import json, os, sys, datetime
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "public", "purchase_price.json")
VAT = 7.0


def from_odoo(path):
    df = pd.read_csv(path, encoding="utf-8-sig", dtype={"product_code": str})
    df = df[df["product_code"].fillna("").str.strip() != ""]
    for c in ("base_qty", "price_ex_base", "price_incl_base", "subtotal", "total"):
        if c in df:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    df = df[(df["base_qty"] > 0) & (df["price_ex_base"] > 0)]
    if "currency" in df:                       # foreign-currency POs would mix units — THB only
        df = df[df["currency"].fillna("THB").astype(str).str.upper().isin(["THB", "", "NAN"])]
    df["date"] = pd.to_datetime(df["date_order"], errors="coerce")
    out = {}
    for code, g in df.groupby(df["product_code"].str.strip()):
        g = g.sort_values("date")
        last_day = g["date"].max()
        L = g[g["date"] == last_day]
        wq = L["base_qty"].sum()
        ex = float((L["price_ex_base"] * L["base_qty"]).sum() / wq)
        incl = float((L["price_incl_base"] * L["base_qty"]).sum() / wq) if "price_incl_base" in L else ex * (1 + VAT / 100)
        ex_avg = float((g["price_ex_base"] * g["base_qty"]).sum() / g["base_qty"].sum())
        out[code] = {"ex": round(ex, 4), "ex_avg": round(ex_avg, 4), "incl": round(incl, 4),
                     "date": last_day.strftime("%Y-%m-%d") if pd.notna(last_day) else "",
                     "n": int(len(g)), "vendor": str(L["partner"].iloc[-1]) if "partner" in L else "",
                     "uom": str(L["base_uom"].iloc[-1]) if "base_uom" in L else "",
                     "ref": str(L["order_ref"].iloc[-1]) if "order_ref" in L else "", "src": "odoo_po"}
    return out, "Odoo purchase.order.line (data/odoo/purchase_lines.csv)"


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
        payload = {"src": src, "asof": datetime.date.today().isoformat(), "vat_pct": VAT, "n": len(prices), "prices": prices}
        print(f"  purchase: {len(prices)} product prices from {src}")
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))


if __name__ == "__main__":
    main()
