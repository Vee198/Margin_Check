"""build_surgery.py -> public/surgery.json   (🏥 tab "ศัลยกรรม / โรงพยาบาล")

Owner 2026-09-30: "มันจะมี case พิเศษ เช่นงานศัลยกรรมจมูก ผ่าตัด ซึ่งเป็นส่วนของโรงพยาบาล ไม่มี data อยู่ใน file Q2 Peak ข้อมูลทั้งหมด
อยู่ใน JO ... พวกนี้เป็น job ราคาสูง ค่า DF จะแพง หาข้อมูลใน JO อย่างละเอียด พร้อมแยกรายการว่ามีต้นทุนอะไรบ้าง".

A surgical CASE is one Job Order that bills a surgical service (group ศัลยกรรม, not the OR / anaesthesia / admit lines).
Per procedure (= the highest-revenue surgical line on the JO) this builds a case book from the JOs themselves:
  - what the customer paid: the procedure line, and the WHOLE JO (procedure + OR + anaesthesia + admit + implants …)
  - which other services were billed on the same JO (share of cases, average ฿) — these are the hospital components
  - every material drawn from stock on those JOs (JO_Inventory), per case: share of cases, qty, ฿, category
  - clean cases (only ONE surgical procedure on the JO) are flagged, so mixed JOs never double a cost
Sources: margin_data.json (catalogue, groups) · *JO_Inventory_Detail*.xlsx · the Revones export
(..\\Rental\\data\\Jo_Master_data.parquet or its .csvparts sidecar). Without Revones it falls back to the top-12
revenue JOs per service stored in margin_data.json (thinner, and no co-billed services).
"""
import glob, json, os, re, sys, datetime
import numpy as np
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
MAX_CASES = 10          # sample cases kept per procedure (largest JO revenue first)
MAX_MATS = 30
HOSP_SUB = "ค่าดมยา / OR / แอดมิท"

CATS = [  # (category, regex on product name) — first match wins
    ("รากเทียม / ซิลิโคน / Implant", r"motiva|mentor|implant|silicone|ซิลิโคน|endotine|prosthe|mesh|goretex|medpor|ซิลิโคน|breast|ergonomix"),
    ("ไหม / เย็บแผล", r"suture|vicryl|prolene|ethilon|monocryl|nylon|pds|silk|ไหม|staple"),
    ("ยาดมสลบ / ยาชา", r"propofol|sevo|isoflu|desflu|fentanyl|morphine|ketamine|midazolam|lidocaine|xylocaine|marcaine|bupivacaine|succinyl|rocuronium|atracurium|neostigmine|ondansetron|dexameth|anesth|ยาชา|ยาสลบ"),
    ("ยา / สารน้ำ", r"inj|tab|cap|syrup|saline|nss|lrs|ringer|dextrose|amoxi|cef|augmentin|reparil|tylenol|paracet|ยา|vitamin|tranexamic"),
    ("อุปกรณ์ผ่าตัด / Consumable", r"blade|electrode|pencil|cannula|needle|syringe|drape|gown|glove|gauze|pad|dressing|tube|catheter|drain|set|tip|mask|foley|bandage|tape|ถุง|ผ้า|สำลี|เข็ม"),
]


def cat_of(name):
    n = str(name or "").lower()
    for c, rx in CATS:
        if re.search(rx, n):
            return c
    return "อื่น ๆ"


def find_jo():
    xs = sorted(glob.glob(os.path.join(BASE, "*JO_Inventory_Detail*.xlsx")))
    return [x for x in xs if not os.path.basename(x).startswith("~$")]


def read_jo_all(paths):
    try:
        from jo_io import read_jo
        return read_jo(paths if len(paths) > 1 else paths[0], usecols=None)
    except Exception:
        frames = [pd.read_excel(p, sheet_name="JO_Inventory_Detail") for p in paths]
        return pd.concat(frames, ignore_index=True)


def read_revones():
    pq = os.path.normpath(os.path.join(BASE, "..", "Rental", "data", "Jo_Master_data.parquet"))
    try:
        from build_margin_data import read_parquet_safe
        r = read_parquet_safe(pq, columns=["Joborderno", "Branch", "Date", "ContractID", "ServiceID", "ServiceName",
                                            "ServedSessionConvert", "rc_amount_plan_a", "AccountCode", "Status"])
    except Exception as e:
        print(f"  surgery: Revones not readable ({e.__class__.__name__}) — falling back to margin_data top JOs")
        return None
    r["AccountCode"] = r["AccountCode"].astype(str)
    r["rev"] = pd.to_numeric(r["rc_amount_plan_a"], errors="coerce").fillna(0)
    r["sess"] = pd.to_numeric(r["ServedSessionConvert"], errors="coerce").fillna(0)
    ok = r["AccountCode"].str.startswith("4") & (~r["ContractID"].astype(str).str.startswith("CP")) & (r["Status"] != "Void")
    r = r[ok]
    return r


def case_lines(r, surg):
    jos = r.loc[r["ServiceID"].isin(surg), "Joborderno"].unique()     # only JOs that bill a surgical procedure
    r = r[r["Joborderno"].isin(jos)]
    return (r.groupby(["Joborderno", "ServiceID"]).agg(rev=("rev", "sum"), sess=("sess", "sum"),
            date=("Date", "first"), branch=("Branch", "first"), name=("ServiceName", "first")).reset_index())


def main():
    d = json.load(open(os.path.join(BASE, "public", "margin_data.json"), encoding="utf-8"))
    SV = {s["service_id"]: s for s in d["services"]}
    surg = {sid for sid, s in SV.items() if s.get("group") == "ศัลยกรรม" and s.get("subgroup") != HOSP_SUB}
    P = d.get("products", {})

    jo_paths = find_jo()
    if not jo_paths:
        print("  surgery: no JO_Inventory file — skipped"); return
    jo = read_jo_all(jo_paths)
    jo = jo.rename(columns={"Job Order No": "jo", "รหัสสินค้า": "code", "ชื่อสินค้า (Product)": "pname",
                            "Quantity": "qty", "หน่วย": "uom", "Total Value": "val", "วันที่": "date"})
    jo["qty"] = -pd.to_numeric(jo["qty"], errors="coerce").fillna(0)      # issues are negative
    jo["val"] = -pd.to_numeric(jo["val"], errors="coerce").fillna(0)
    jo["code"] = jo["code"].astype(str).str.strip()
    by_jo = {k: g for k, g in jo.groupby("jo")}

    rv = read_revones()
    if rv is not None:
        rv = case_lines(rv, surg)
    cases = []   # (jo, main_sid, date, branch, lines[(sid,name,rev,sess)], n_surg)
    if rv is not None:
        for j, g in rv.groupby("Joborderno"):
            s = g[g["ServiceID"].isin(surg)]
            if s.empty:
                continue
            main_sid = s.sort_values("rev", ascending=False)["ServiceID"].iloc[0]
            lines = [(str(r.ServiceID), str(r.name), float(r.rev), float(r.sess)) for r in g.itertuples()]
            cases.append((str(j), str(main_sid), str(g["date"].iloc[0])[:10], str(g["branch"].iloc[0]), lines, int(s["ServiceID"].nunique())))
        src = "Revones (ทุก JO ที่มีบริการศัลยกรรม)"
    else:
        for sid in surg:
            tj = (SV[sid].get("top_jos") or {}).get("jos") or []
            if any(str(x[0]) in by_jo for x in tj):      # keep the JOs we can actually cost (JO_Inventory years)
                tj = [x for x in tj if str(x[0]) in by_jo] + [x for x in tj if str(x[0]) not in by_jo][:3]
            for j, date, br, rev, sess, share in tj:
                cases.append((str(j), sid, date, br, [(sid, SV[sid]["service_name"], float(rev), float(sess))], 1))
        src = "margin_data top-12 JO ต่อบริการ (ไม่มี Revones — ไม่เห็นบริการอื่นใน JO เดียวกัน)"

    procs = []
    from collections import defaultdict
    grp = defaultdict(list)
    for c in cases:
        grp[c[1]].append(c)
    for sid, cs in grp.items():
        s = SV.get(sid, {})
        n = len(cs)
        clean = [c for c in cs if c[5] == 1]
        # materials only from cases whose JO is in JO_Inventory (2025 JOs have no issue lines when only the 2026 file
        # exists — counting them as ฿0 would halve the cost), clean single-procedure JOs first when there are ≥3
        costable = [c for c in cs if c[0] in by_jo]
        cclean = [c for c in costable if c[5] == 1]
        use = cclean if len(cclean) >= 3 else costable
        # money
        proc_rev = [sum(l[2] for l in c[4] if l[0] == sid) for c in cs]
        jo_rev = [sum(l[2] for l in c[4]) for c in cs]
        # co-billed services
        co = defaultdict(lambda: [0, 0.0, 0.0, ""])
        for c in cs:
            seen = set()
            for l in c[4]:
                if l[0] == sid:
                    continue
                e = co[l[0]]
                if l[0] not in seen:
                    e[0] += 1; seen.add(l[0])
                e[1] += l[2]; e[2] += l[3]; e[3] = l[1]
        co_list = sorted([{"sid": k, "name": v[3], "share": round(v[0] / n, 3), "avg_rev": round(v[1] / max(v[0], 1)),
                           "avg_sess": round(v[2] / max(v[0], 1), 2),
                           "hosp": (SV.get(k, {}).get("subgroup") == HOSP_SUB), "surg": k in surg}
                          for k, v in co.items() if v[0] / n >= 0.1], key=lambda x: -x["share"])[:15]
        # materials
        mats = defaultdict(lambda: [0, 0.0, 0.0, "", ""])
        mat_tot = []
        for c in use:
            g = by_jo.get(c[0])
            if g is None:
                mat_tot.append(0.0); continue
            mat_tot.append(float(g["val"].sum()))
            for code, x in g.groupby("code"):
                e = mats[code]
                e[0] += 1; e[1] += float(x["qty"].sum()); e[2] += float(x["val"].sum())
                p = P.get(code) or {}
                e[3] = p.get("alias") or p.get("name") or str(x["pname"].iloc[0]); e[4] = str(x["uom"].iloc[0])
        nu = max(len(use), 1)
        mat_list = sorted([{"code": k, "name": v[3], "uom": v[4], "cat": cat_of(v[3]), "share": round(v[0] / nu, 3),
                            "qty": round(v[1] / nu, 3), "cost": round(v[2] / nu, 2)} for k, v in mats.items()],
                          key=lambda x: -x["cost"])[:MAX_MATS]
        cat_sum = defaultdict(float)
        for m in mat_list:
            cat_sum[m["cat"]] += m["cost"]
        top = sorted(cs, key=lambda c: -sum(l[2] for l in c[4]))[:MAX_CASES]
        def q(a, p):
            return round(float(np.percentile(a, p))) if len(a) else None
        procs.append({
            "sid": sid, "name": s.get("service_name", sid), "subgroup": s.get("subgroup", ""),
            "n_cases": n, "n_clean": len(clean), "n_costed": len(use), "mat_basis": "clean" if use is cclean else "all",
            "price": {"med": q(proc_rev, 50), "p25": q(proc_rev, 25), "p75": q(proc_rev, 75)},
            "jo_total": {"med": q(jo_rev, 50), "p25": q(jo_rev, 25), "p75": q(jo_rev, 75)},
            "mat_cost": {"avg": round(float(np.mean(mat_tot)), 2) if mat_tot else 0, "med": q(mat_tot, 50) or 0},
            "cats": [{"cat": k, "cost": round(v, 2)} for k, v in sorted(cat_sum.items(), key=lambda x: -x[1])],
            "co": co_list, "mats": mat_list,
            "cases": [{"jo": c[0], "date": c[2], "branch": c[3], "rev": round(sum(l[2] for l in c[4])),
                       "mat": round(float(by_jo[c[0]]["val"].sum()) if c[0] in by_jo else 0),
                       "costed": c[0] in by_jo, "clean": c[5] == 1, "lines": [[l[0], l[1], round(l[2])] for l in c[4]][:8]} for c in top],
            "revenue": round(float(s.get("revenue") or sum(proc_rev))),
        })
    procs.sort(key=lambda p: -p["revenue"])
    procs = [p for p in procs if p["revenue"] > 0][:220]      # keep the double-click file < 20 MB: the 220 biggest procedures
    out = {"generated": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"), "src": src,
           "jo_files": [os.path.basename(x) for x in jo_paths], "n_cases": len(cases), "procedures": procs}
    with open(os.path.join(BASE, "public", "surgery.json"), "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"  surgery: {len(procs)} procedures · {len(cases)} cases · source: {src}")


if __name__ == "__main__":
    main()
