# -*- coding: utf-8 -*-
"""cost_override.csv -> public/cost_override.json  (owner-decided unit cost per material / product code)

Why (owner 2026-10-06, Oligio X): some materials have a "real" unit cost that no single price in JO / Odoo shows.
Oligio-X Face Tip is ฿3.50/shot on the PO line, but PO2511-0122 bundles 10 Oligio X machines + pads + fluid + gas
with 2,046,000 tip shots, so the true cost per shot = whole PO ÷ shots = 10,593,000.57 ÷ 2,046,000 = ฿5.18 (incl VAT).

Columns: code, name, uom, po_ref, po_total_incl, po_total_ex, qty, unit_incl, unit_ex, apply (Y/N), note, added_at
 - unit_incl / unit_ex blank -> computed as po_total_incl / qty and po_total_ex / qty
 - only apply=Y rows are written
Second file service_override.csv (owner 2026-10-06, Hair Removal Buffet รักแร้ ฿16 + Therapist ฿60): a cost per SOLD
UNIT of a whole service (for services whose BOM/JO cannot give one) + default Therapist / Nurse ฿ per unit.
Columns: service_id, service_name, unit_cost, therapist, nurse, apply (Y/N), note, added_at  -> json "services".
The app (index.html applyCostOverrides) replaces that code's price in EVERY cost basis (JO latest/avg/mode/max/min,
Standard, Odoo purchase) and re-derives each affected service's cost and CM. Optional input: no file -> empty json.
"""
import csv, json, os, sys
BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "cost_override.csv")
OUT = os.path.join(BASE, "public", "cost_override.json")

def num(x):
    try:
        return float(str(x).replace(",", "").strip())
    except Exception:
        return None

rows = {}
if os.path.exists(SRC):
    with open(SRC, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            code = (r.get("code") or "").strip()
            if not code or (r.get("apply") or "Y").strip().upper() != "Y":
                continue
            qty = num(r.get("qty"))
            ti, te = num(r.get("po_total_incl")), num(r.get("po_total_ex"))
            ui = num(r.get("unit_incl")) or (ti / qty if ti and qty else None)
            ue = num(r.get("unit_ex")) or (te / qty if te and qty else (ui / 1.07 if ui else None))
            if not ui or ui <= 0:
                print(f"  skip {code}: no unit cost", file=sys.stderr)
                continue
            formula = ""
            if ti and qty:
                formula = f"{ti:,.2f} ÷ {qty:,.0f} = {ui:,.4f} (รวม VAT)"
                if te:
                    formula += f" · {te:,.2f} ÷ {qty:,.0f} = {ue:,.4f} (ก่อน VAT)"
            rows[code] = {"unit": round(ui, 6), "ex": round(ue, 6) if ue else None, "name": (r.get("name") or "").strip(),
                          "uom": (r.get("uom") or "").strip(), "ref": (r.get("po_ref") or "").strip(),
                          "total_incl": ti, "total_ex": te, "qty": qty, "formula": formula,
                          "note": (r.get("note") or "").strip(), "added_at": (r.get("added_at") or "").strip()}
services = {}
SRC2 = os.path.join(BASE, "service_override.csv")
if os.path.exists(SRC2):
    with open(SRC2, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            sid = (r.get("service_id") or "").strip()
            if not sid or (r.get("apply") or "Y").strip().upper() != "Y":
                continue
            cost = num(r.get("unit_cost"))
            th, nu = num(r.get("therapist")), num(r.get("nurse"))
            if cost is None and not th and not nu:
                continue
            services[sid] = {"cost": cost, "therapist": th or 0, "nurse": nu or 0,
                             "name": (r.get("service_name") or "").strip(), "note": (r.get("note") or "").strip(),
                             "added_at": (r.get("added_at") or "").strip()}
os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w", encoding="utf-8") as f:
    json.dump({"rows": rows, "services": services}, f, ensure_ascii=False, indent=1)
print(f"cost_override.json: {len(rows)} code(s)" + "".join(f"\n  {c}: THB {v['unit']:.4f}/{v['uom'] or 'unit'} ({v['ref']})" for c, v in rows.items())
      + f"\nservice overrides: {len(services)}" + "".join(f"\n  {k}: cost {v['cost']} + therapist {v['therapist']} + nurse {v['nurse']}" for k, v in services.items()))
