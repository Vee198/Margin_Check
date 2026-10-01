"""cost_recheck.py -> dist/Cost_Recheck_Q2_JO_Odoo.xlsx

Owner 2026-09-30: "Recheck ทุกตัวกับไฟล์ Q2 - Y2025 Peak (1) ต้นทุนควรใกล้ๆกัน check ทั้ง DF, Fee ... JO ได้ xx แต่ Odoo ได้ yy
ควรใกล้เคียง ±5%".  Three sheets, every gap a live formula so the file recalculates if a price is corrected by hand:
  1_Materials  Q2 "Unit Cost" (IN code) ↔ JO latest (FM code, via the BOM workbook's item_SLC sheet) ↔ Odoo purchase
  2_Services   material cost / sold unit: JO basis vs Odoo-purchase basis (BOM line × purchase/JO ratio), revenue-ranked
  3_DF         DF actually used by the app vs the Q2 machine DF, HR, Revones set-up and JO actual, per service
Inputs: public/margin_data.json, public/purchase_price.json (build_purchase.py), the Q2 Peak workbook and the BOM
workbook in this folder (found by name pattern). Run:  py cost_recheck.py   (RUN.bat runs it after the build).
"""
import glob, json, os, sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.abspath(__file__))
TOL = 0.05
F = "Arial"


def find(pat):
    xs = [p for p in glob.glob(os.path.join(BASE, pat)) if not os.path.basename(p).startswith("~$")]
    return sorted(xs, key=os.path.getmtime)[-1] if xs else None


def load():
    d = json.load(open(os.path.join(BASE, "public", "margin_data.json"), encoding="utf-8"))
    pp = os.path.join(BASE, "public", "purchase_price.json")
    pur = json.load(open(pp, encoding="utf-8")) if os.path.exists(pp) else {"prices": {}, "src": ""}
    return d, pur


def in_to_fm():
    bom = find("*FinalBom*.xlsx")
    if not bom:
        return {}
    try:
        it = pd.read_excel(bom, sheet_name="item_SLC")
    except Exception:
        return {}
    cols = {str(c).strip().lower(): c for c in it.columns}
    ci = next((cols[k] for k in cols if k in ("in code", "in_code", "incode")), None)
    cf = next((cols[k] for k in cols if k in ("product code", "new code", "fm code")), None)
    if ci is None or cf is None:      # the BOM copy has no headers on those two columns: detect by content
        for c in it.columns:
            v = it[c].astype(str)
            if ci is None and v.str.match(r"^IN\d{6,}").mean() > .5:
                ci = c
            elif cf is None and v.str.match(r"^F[GMC][A-Z0-9]?-").mean() > .5:
                cf = c
    if ci is None or cf is None:
        return {}
    it = it.dropna(subset=[ci, cf])
    return {str(a).strip(): str(b).strip() for a, b in zip(it[ci], it[cf])}


def q2_units():
    q2 = find("Q2*Peak*.xlsx")
    if not q2:
        return pd.DataFrame(columns=["IN", "q2"]), None
    u = pd.read_excel(q2, sheet_name="Unit Cost")
    u = u.iloc[:, :2]
    u.columns = ["IN", "q2"]
    u["IN"] = u["IN"].astype(str).str.strip()
    u["q2"] = pd.to_numeric(u["q2"], errors="coerce")
    return u, os.path.basename(q2)


def style_header(ws, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(name=F, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1B7F99")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"


def body_font(ws):
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name=F)


def flag_rule(ws, col, n):
    red = PatternFill("solid", fgColor="FDE4EA")
    ws.conditional_formatting.add(f"{col}2:{col}{n+1}",
                                  FormulaRule(formula=[f'AND(ISNUMBER({col}2),ABS({col}2)>{TOL})'], fill=red, font=Font(name=F, color="B03A5C", bold=True)))


def main():
    d, pur = load()
    P = d.get("products", {})
    PR = pur.get("prices", {})
    vat = 1 + (pur.get("vat_pct", 7) or 7) / 100
    wb = Workbook()

    # ---------------- 1_Materials ----------------
    ws = wb.active
    ws.title = "1_Materials"
    hdr = ["IN code (Q2)", "FM code", "Material", "UoM", "Q2 unit cost", "JO latest", "JO avg", "Odoo purchase ex-VAT",
           "Odoo purchase incl-VAT", "JO vs Odoo (incl)", "JO vs Q2", "Odoo vs Q2", "JO lines", "JO value (latest × qty)", "Purchase source"]
    ws.append(hdr)
    u, q2name = q2_units()
    m = in_to_fm()
    seen = set()
    rows = []
    for r in u.itertuples():
        fm = m.get(r.IN)
        rows.append((r.IN, fm, r.q2))
        if fm:
            seen.add(fm)
    for fm in P:                      # JO materials Q2 does not list
        if fm not in seen:
            rows.append(("", fm, None))
    out = []
    for IN, fm, q2 in rows:
        p = P.get(fm) or {}
        pr = PR.get(fm) or {}
        name = p.get("alias") or p.get("name") or ""
        out.append([IN, fm or "", name, p.get("uom", ""), q2, p.get("latest"), p.get("avg"), pr.get("ex"),
                    pr.get("incl") if pr.get("incl") else (pr.get("ex") * vat if pr.get("ex") else None),
                    None, None, None, p.get("n_jo"), (p.get("qty") or 0) * (p.get("latest") or 0), pr.get("src", "")])
    out.sort(key=lambda x: -(x[13] or 0))
    for i, row in enumerate(out, start=2):
        ws.append(row)
        ws[f"J{i}"] = f'=IF(AND(ISNUMBER(F{i}),ISNUMBER(I{i}),I{i}>0),F{i}/I{i}-1,"")'
        ws[f"K{i}"] = f'=IF(AND(ISNUMBER(F{i}),ISNUMBER(E{i}),E{i}>0),F{i}/E{i}-1,"")'
        ws[f"L{i}"] = f'=IF(AND(ISNUMBER(I{i}),ISNUMBER(E{i}),E{i}>0),I{i}/E{i}-1,"")'
    n1 = len(out)
    style_header(ws, len(hdr)); body_font(ws)
    for col in "EFGHI":
        for c in ws[col][1:]:
            c.number_format = "#,##0.00"
    for col in "JKL":
        for c in ws[col][1:]:
            c.number_format = "0.0%"
        flag_rule(ws, col, n1)
    for c in ws["N"][1:]:
        c.number_format = "#,##0"
    for i, w in enumerate([14, 20, 44, 8, 12, 12, 12, 14, 14, 12, 10, 10, 9, 16, 16], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---------------- 2_Services ----------------
    ws2 = wb.create_sheet("2_Services")
    hdr2 = ["Service ID", "Service", "Group", "Revenue", "Price / unit", "JO material cost / unit", "Odoo-basis material cost / unit",
            "Odoo vs JO", "Share of cost with a purchase price", "CM% (JO basis)", "Note"]
    ws2.append(hdr2)
    svc = [s for s in d["services"] if s.get("act_material_cost") and (s.get("revenue") or 0) > 0]
    svc.sort(key=lambda s: -(s.get("revenue") or 0))
    for i, s in enumerate(svc, start=2):
        tot = adj = cov = 0.0
        for b in s.get("bom_detail") or []:
            c = float(b.get("cost") or 0)
            tot += c
            rs = []
            for code in b.get("codes") or []:
                jo = (P.get(code) or {}).get("latest")
                po = (PR.get(code) or {}).get("incl")
                if jo and po:
                    rs.append(po / jo)
            if rs:
                adj += c * sum(rs) / len(rs); cov += c
            else:
                adj += c
        ratio = adj / tot if tot else 1
        ws2.append([s["service_id"], s["service_name"], s.get("group", ""), s.get("revenue"), s.get("price"),
                    s.get("act_material_cost"), round(float(s.get("act_material_cost") or 0) * ratio, 4), None,
                    (cov / tot) if tot else 0, s.get("b_cm_pct"), (s.get("unit_adj") or {}).get("reason", "")])
        ws2[f"H{i}"] = f'=IF(F{i}>0,G{i}/F{i}-1,"")'
    n2 = len(svc)
    style_header(ws2, len(hdr2)); body_font(ws2)
    for col, fmt in (("D", "#,##0"), ("E", "#,##0.00"), ("F", "#,##0.00"), ("G", "#,##0.00"), ("H", "0.0%"), ("I", "0%"), ("J", "0.0%")):
        for c in ws2[col][1:]:
            c.number_format = fmt
    flag_rule(ws2, "H", n2)
    for i, w in enumerate([14, 46, 16, 14, 12, 14, 14, 11, 12, 11, 40], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # ---------------- 3_DF ----------------
    ws3 = wb.create_sheet("3_DF")
    hdr3 = ["Service ID", "Service", "Revenue", "Price / unit", "DF % used", "DF ฿ used", "Used source", "Q2 machine DF %",
            "HR DF %", "Revones DF %", "JO actual avg DF %", "Used − Q2 (pt)", "Fee source note"]
    ws3.append(hdr3)
    svc3 = [s for s in d["services"] if (s.get("revenue") or 0) > 0]
    svc3.sort(key=lambda s: -(s.get("revenue") or 0))
    for i, s in enumerate(svc3, start=2):
        opts = {o.get("key"): o for o in (s.get("fee_df_opts") or [])}
        def pct(k):
            o = opts.get(k)
            return (o or {}).get("pct")
        rev = next((o for k, o in opts.items() if str(k).startswith("rev")), None)
        q2m = opts.get("machine")
        q2pct = None if (q2m and "default" in str(q2m.get("lbl", ""))) else (q2m or {}).get("pct")
        ws3.append([s["service_id"], s["service_name"], s.get("revenue"), s.get("price"), s.get("fee_df_pct"), s.get("fee_df_flat"),
                    s.get("fee_df_pick") or s.get("fee_level") or "", q2pct, pct("hr"), (rev or {}).get("pct"), pct("jo_avg"),
                    None, s.get("fee_source", "")])
        ws3[f"L{i}"] = f'=IF(AND(ISNUMBER(E{i}),ISNUMBER(H{i})),E{i}-H{i},"")'
    style_header(ws3, len(hdr3)); body_font(ws3)
    for col, fmt in (("C", "#,##0"), ("D", "#,##0.00"), ("F", "#,##0.00")):
        for c in ws3[col][1:]:
            c.number_format = fmt
    for i, w in enumerate([14, 46, 14, 12, 9, 10, 12, 11, 9, 11, 12, 11, 50], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    ws0 = wb.create_sheet("README", 0)
    for line in [
        "Cost recheck — Q2 Peak vs JO vs Odoo purchase (SLC Margin Studio)",
        f"Q2 file: {q2name or 'not found'} · purchase source: {pur.get('src') or 'none'} · data: {d.get('generated_at', '')}",
        "Red cells = gap beyond ±5 %. Gaps are formulas: fix a price in the sheet and the gap updates.",
        "JO = Odoo stock valuation on the issue (Unit Value). Odoo purchase = price actually paid (incl-VAT column = ex × 1.07",
        "unless the Odoo pull supplies price_total). Q2 'Unit Cost' is incl-VAT (Oligio X 13.806 = 12.90 × 1.07).",
        "2_Services: Odoo-basis cost = each BOM line × (purchase ÷ JO) of its codes; lines without a purchase price keep JO.",
        "3_DF: 'Used' is what the app charges today (highest of HR / Revones / JO / Q2 unless fee_df_choice.csv says otherwise).",
    ]:
        ws0.append([line])
    for c in ws0["A"]:
        c.font = Font(name=F)
    ws0["A1"].font = Font(name=F, bold=True, size=13)
    ws0.column_dimensions["A"].width = 120

    os.makedirs(os.path.join(BASE, "dist"), exist_ok=True)
    out = os.path.join(BASE, "dist", "Cost_Recheck_Q2_JO_Odoo.xlsx")
    wb.save(out)
    print(f"  cost recheck: {n1} materials · {n2} services · {len(svc3)} DF rows -> {out}")


if __name__ == "__main__":
    main()
