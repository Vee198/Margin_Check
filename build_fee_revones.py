# -*- coding: utf-8 -*-
"""build_fee_revones.py — what Revones says about each service's doctor fee, from two places:

1. MasterService › Service Task (the rate SET UP for the service)  data/revones/revones_task_groups.txt
   one line per identical profile  dfp|dff|co|srnp|nurse|therapist|pt|staff = code,code,…  ('/' = several rows)
   + data/revones/revones_task_dates.csv  (created date of the DF task, where known)
2. Backoffice › Service Commission Report (the DF actually APPLIED on every JO, doctors = stafftype 2)
   data/revones/revones_df_actual.csv  (built by the scrape, one row per service — see CLAUDE.md)

Output fee_revones.csv — one row per service Revones says anything about: the set-up rate(s) and the JO actuals.
It is a SOURCE, not a decision: build_margin_data.py lays it next to the HR workbook (fee_service.csv), builds
every DF option per service and, by default, uses the HIGHEST one (owner 2026-09-21: "Revones อาจไม่ update —
ใช้ตัวที่สูงที่สุด อยากดู worst case"). Owner picks live in fee_df_choice.csv / the app.

Reading rules
  DF %        "DF SKIN" / "DF ศัลยแพทย์" % rows (several values kept as "15/30" — each becomes an option).
  S'Rene (W…) "DF_SRN_n" % = the referral (matches DF_rate Srene ค่าแนะนำ 5%) → rev_ref_pct. A "DF SKIN" % on a
              wellness service is a DOCTOR FEE (owner 2026-09-21: "S'Rene เป็นค่าหมอ") — except when it equals the
              workbook's referral and there is no DF_SRN row, where it IS that referral listed under another name.
  DF ฿        "DF SKIN" [Bath] / "DF_SRN_n" [Bath]. A DF ฿ < 100 on a service selling > 50× that is flagged
              `suspect` (Hair Formula "DF SKIN 10 Bath" on a ฿5,000 shot = 10 % keyed as ฿10) and never wins max.
  Ignored     "No DF", "(CASE MK)", "(CASE STAFF)", brand/doctor-specific tasks (MERZ 18%, LUMIE 10%,
              Pico Plus ฿850, Sum of แพทย์…, DF group n_…) — they apply to particular cases, not the standard rate.
              (They DO show up in the JO actuals, which is exactly why the JO average is lower than the set-up rate.)
"""
import os, sys, csv, json
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
F = ["dfp", "dff", "co", "srnp", "nu", "th", "pt", "st"]
SCRAPED = "2026-09-21"


def load_groups(path):
    rev = {}
    for line in open(path, encoding="utf-8"):
        if line.startswith("#") or " = " not in line:
            continue
        s, codes = line.rstrip("\n").split(" = ")
        vals = s.split("|")
        for c in codes.split(","):
            rev[c.strip()] = {k: [float(x) for x in v.split("/")] if v else [] for k, v in zip(F, vals)}
    return rev


def fnum(v):
    return None if v is None or (isinstance(v, float) and pd.isna(v)) or v == "" else float(v)


def j(vals):
    return "/".join(f"{x:g}" for x in vals)


def main(bom_dir):
    rd = os.path.join(bom_dir, "data", "revones")
    rev = load_groups(os.path.join(rd, "revones_task_groups.txt"))
    dates = {}
    if os.path.exists(os.path.join(rd, "revones_task_dates.csv")):
        for r in csv.DictReader(open(os.path.join(rd, "revones_task_dates.csv"), encoding="utf-8-sig")):
            dates[r["service_id"]] = r.get("created", "")
    act = {}
    ap = os.path.join(rd, "revones_df_actual.csv")
    if os.path.exists(ap):
        for r in csv.DictReader(open(ap, encoding="utf-8-sig")):
            act[r["service_id"]] = r
    fs = pd.read_csv(os.path.join(bom_dir, "fee_service.csv"), encoding="utf-8-sig", dtype={"service_id": str})
    fs = fs.set_index("service_id")
    names, price = {}, {}
    mp = os.path.join(bom_dir, "public", "margin_data.json")
    if not os.path.exists(mp):
        mp = os.path.join(HERE, "public", "margin_data.json")
    if os.path.exists(mp):
        for s in json.load(open(mp, encoding="utf-8"))["services"]:
            names[s["service_id"]] = s.get("service_name") or ""
            price[s["service_id"]] = s.get("price")
    out = []
    for sid in sorted(set(rev) | set(act)):
        p = rev.get(sid, {k: [] for k in F})
        hr_ref = fnum(fs.at[sid, "referral_pct"]) if sid in fs.index else None
        W = sid.startswith("W")
        dfp = list(p["dfp"])
        notes = []
        if W and dfp and not p["srnp"] and hr_ref is not None and set(dfp) == {hr_ref}:
            notes.append(f"DF SKIN {j(dfp)}% = ค่าแนะนำใน HR (ไม่นับเป็น DF)")
            ref = dfp
            dfp = []
        else:
            ref = p["srnp"]
        dff = list(p["dff"])
        suspect = ""
        if dff and not W and price.get(sid):
            bad = [x for x in dff if x < 100 and price[sid] > 50 * x]
            if bad:
                suspect = j(bad)
                notes.append(f"DF ฿{suspect}/หน่วย แต่ขายหน่วยละ ~฿{price[sid]:,.0f} — หน่วยใน Revones น่าจะตั้งผิด (ไม่ใช้เป็นค่าสูงสุด)")
        if len(dfp) > 1:
            notes.append(f"Revones ตั้ง DF หลายค่า {j(dfp)}% (เลือกตามเคส)")
        if dfp and dff:
            notes.append(f"มีทั้ง DF {j(dfp)}% และ DF ฿{j(dff)} (เลือกตามเคส)")
        if not (dfp or dff or ref or p["co"] or p["nu"] or p["th"] or p["pt"] or sid in act):
            continue
        a = act.get(sid, {})
        out.append({
            "service_id": sid, "service_name": names.get(sid, a.get("service_name", ""))[:80],
            "rev_df_pct": j(dfp), "rev_df_flat": j(dff), "rev_df_flat_suspect": suspect,
            "rev_course_open_pct": j(p["co"]), "rev_ref_pct": j(ref),
            "rev_nurse": j(p["nu"]), "rev_therapist": j(p["th"]), "rev_pt": j(p["pt"]), "rev_staff_df": j(p["st"]),
            "rev_created": dates.get(sid, ""),
            "jo_lines": a.get("lines", ""), "jo_avg_pct": a.get("avg_pct", ""), "jo_rate": a.get("std_rate", ""),
            "jo_rate_date": a.get("std_rate_date", ""), "jo_rate_mix": a.get("mix", ""),
            "jo_period": a.get("period", ""),
            "note": " · ".join(notes), "source": "Revones MasterService › Service Task + Service Commission Report",
            "scraped": SCRAPED})
    cols = list(out[0].keys())
    pd.DataFrame(out, columns=cols).to_csv(os.path.join(bom_dir, "fee_revones.csv"), index=False, encoding="utf-8-sig")
    print(f"fee_revones.csv: {len(out)} services (set-up rate {sum(1 for r in out if r['rev_df_pct'] or r['rev_df_flat'])}"
          f" · JO actual {sum(1 for r in out if r['jo_avg_pct'])})")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else HERE)
