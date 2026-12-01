# -*- coding: utf-8 -*-
"""
build_margin_data.py — assemble the margin dataset for the web app.

Inputs (default: the three files in BOM_COGS + the Revones parquet):
  BOM_COGS/20260717_FinalBom.xlsx            (BOM)
  BOM_COGS/Q2 - Y2025 Peak (1).xlsx          (Unit Cost master)
  BOM_COGS/3_JO_Inventory_Detail_JO ปี 2026.xlsx (actual consumption per JO)
  <parquet>  Jo_Master_data.parquet          (Revones revenue / service mix)

Output: public/margin_data.json  (loaded by the static web app)

Cost bases produced per service (all per ONE service unit / session):
  std_material_cost  Standard : BOM x Unit-Cost master (IN)         -> planning
  act_material_cost  Actual   : BOM x JO weighted-avg cost (FM)     -> current input prices
  jo_actual_cost     Reality  : real inventory drawn per JO, allocated to services
Margin = price - inventory(cost x (1+wastage)) - DF - Others   (the Set A logic)
"""
import os, sys, json, datetime as dt
import numpy as np
import pandas as pd
from jo_io import read_jo
from cost_engine import (build_service_costs, WASTAGE_UPLIFT,
                         DEFAULT_DF_PCT, DEFAULT_OTHERS_PCT)

# --------- parquet reader that survives the corp-laptop pyarrow block ----------
def read_parquet_safe(path, columns=None):
    """1) pyarrow if allowed  2) the .csvparts gzip sidecar the Rental project keeps
    (pandas reads .csv.gz with no pyarrow)  3) the user's parquet_io helper."""
    import glob
    try:
        import pyarrow  # noqa
        return pd.read_parquet(path, columns=columns)
    except Exception:
        pass
    sidecar = path.replace(".parquet", ".csvparts")
    parts = sorted(glob.glob(os.path.join(sidecar, "part-*.csv.gz")))
    if parts:
        frames = [pd.read_csv(p, compression="gzip", usecols=columns,
                              low_memory=False) for p in parts]
        return pd.concat(frames, ignore_index=True)
    try:
        from parquet_io import read_parquet as rp   # user's Rental helper, if importable
        df = rp(path)
        return df[columns] if columns else df
    except Exception:
        return pd.read_parquet(path, columns=columns)  # last resort -> raise


def material_provenance(jo_path, max_samples=10):
    """Per material (FM code): latest / average unit cost with the arithmetic shown, the
    monthly price path, and the real JO lines it came from — so every cost number can be
    traced back to specific Job Orders."""
    jo = read_jo(jo_path, usecols=["Job Order No", "วันที่", "รหัสสินค้า", "ชื่อสินค้า (Product)",
                                "Quantity", "หน่วย", "Unit Value", "Total Value"])
    jo["q"] = pd.to_numeric(jo["Quantity"], errors="coerce").abs()
    jo["v"] = pd.to_numeric(jo["Total Value"], errors="coerce").abs()
    jo["d"] = pd.to_datetime(jo["วันที่"], errors="coerce")
    jo = jo[jo["q"] > 0]
    out = {}
    for code, g in jo.groupby("รหัสสินค้า"):
        tq, tv = g["q"].sum(), g["v"].sum()
        samp = (g.sort_values("v", ascending=False).head(max_samples)
                 [["Job Order No", "q", "v", "Unit Value", "d"]])
        gd = g[g["d"].notna()]
        ld = gd["d"].max() if len(gd) else pd.NaT
        lat = gd[gd["d"].dt.normalize() == ld.normalize()] if pd.notna(ld) else gd.iloc[0:0]
        lq, lv = lat["q"].sum(), lat["v"].sum()
        monthly = []
        if len(gd):
            for m, x in gd.groupby(gd["d"].dt.to_period("M")):
                q, v = x["q"].sum(), x["v"].sum()
                monthly.append({"m": str(m), "qty": round(float(q), 1), "value": round(float(v), 1),
                                "unit": round(float(v / q), 2) if q else None})
        recent = gd.sort_values("d", ascending=False).head(5)
        def line(r):
            return {"jo": str(r["Job Order No"]), "qty": round(float(r["q"]), 1),
                    "value": round(float(r["v"]), 1),
                    "unit": round(float(r["Unit Value"]), 3) if pd.notna(r["Unit Value"]) else None,
                    "date": r["d"].strftime("%Y-%m-%d") if pd.notna(r["d"]) else ""}
        out[str(code)] = {
            "name": str(g["ชื่อสินค้า (Product)"].dropna().iloc[0]) if g["ชื่อสินค้า (Product)"].notna().any() else "",
            "uom": str(g["หน่วย"].dropna().iloc[0]) if g["หน่วย"].notna().any() else "",
            "unit_cost": round(tv / tq, 4) if tq else None,          # whole-file weighted avg
            "latest_cost": round(lv / lq, 4) if lq else None,        # latest JO date
            "latest_date": ld.strftime("%Y-%m-%d") if pd.notna(ld) else None,
            "latest_qty": round(float(lq), 1), "latest_value": round(float(lv), 1),
            "latest_lines": int(len(lat)),
            "unit_min": round(float(g["Unit Value"].min()), 2) if g["Unit Value"].notna().any() else None,
            "unit_max": round(float(g["Unit Value"].max()), 2) if g["Unit Value"].notna().any() else None,
            "n_jo": int(g["Job Order No"].nunique()),
            "n_lines": int(len(g)),
            "total_qty": round(float(tq), 1),
            "total_value": round(float(tv), 1),
            "monthly": monthly,
            "sample_jos": [line(r) for _, r in samp.iterrows()],
            "latest_jos": [line(r) for _, r in recent.iterrows()],
        }
    return out


PCT_FEES=["commission","agency","ดูแล","referral","course_open"]   # % of price (referral/course_open come from fee_service.csv)
FLAT_FEES=["tf","nurse","pt","rev_share","tx","attm","therapist"]     # baht per service unit (tx/attm from fee_service.csv; therapist from fee_service_override.csv)


def load_fee_master(path):
    """Per-machine fee profile, built from the previous Finance model's structure
    but fully editable (fee_master.csv). Missing file -> global defaults only."""
    if not os.path.exists(path):
        print("  ! fee_master.csv not found — using global DF/Others defaults")
        return {}
    fm = pd.read_csv(path)
    out = {}
    for _, r in fm.iterrows():
        prof = {"source": r.get("source", ""), "confidence": r.get("confidence", ""),
                "verified": str(r.get("verified", "N")).upper() == "Y"}
        for k in ["df_pct", "df_flat", "others_pct"] + PCT_FEES + FLAT_FEES:
            v = r.get(k)
            prof[k] = None if (v is None or (isinstance(v, float) and np.isnan(v))) else float(v)
        # df_net = Y → DF% is charged on (revenue − inventory), not on revenue (Q2: Juvgen sheet only)
        prof["df_net"] = str(r.get("df_net", "N")).strip().upper() == "Y"
        out[str(r["machine"])] = prof
    return out


def load_fee_service(path):
    """Per-SERVICE fee profile from fee_service.csv (built by build_fee_service.py from the HR/Finance workbook
    "1SLC_ค่ามือTx DF ส่งให้โอ๊ค.xlsx", effective 2025-05-01). Missing file -> {} (machine-level fee_master only)."""
    if not os.path.exists(path):
        print("  ! fee_service.csv not found — machine-level fee_master only")
        return {}
    fs = pd.read_csv(path, encoding="utf-8-sig")
    out = {}
    for _, r in fs.iterrows():
        g = lambda k: (None if pd.isna(r.get(k)) else float(r.get(k)))
        out[str(r["service_id"]).strip()] = {
            "df_pct": g("df_pct"), "df_flat": g("df_flat"), "df_ref_price": g("df_ref_price"),
            "df_net": str(r.get("df_net", "N")).strip().upper() == "Y",
            "referral": g("referral_pct"), "course_open": g("course_open_pct"),
            "tx": g("tx"), "nurse": g("nurse"), "pt": g("pt"), "attm": g("attm"),
            "source": str(r.get("source") or ""), "note": "" if pd.isna(r.get("note")) else str(r.get("note")),
            "effective": "" if pd.isna(r.get("effective")) else str(r.get("effective"))}
    return out


# ---------------------------------------------------------------------------------------------------------------
# DF options per service: HR workbook vs Revones set-up vs Revones JO actuals — default = the HIGHEST (worst case)
# owner 2026-09-21: "Revones อาจจะไม่ update … ใช้ตัวที่สูงที่สุด อยากดู worst case (conservative) และ remark ว่าเอามา
# จากไหน และให้เลือกได้ เช่น Revones 12% HR 15% ค่าเฉลี่ยจาก JO 10.11% ก็อาจเลือก 15%"
# ---------------------------------------------------------------------------------------------------------------
def _nums(v):
    v = "" if v is None or (isinstance(v, float) and np.isnan(v)) else str(v).strip()
    out = []
    for x in v.split("/"):
        try:
            out.append(float(x))
        except ValueError:
            pass
    return out


def load_fee_revones(path):
    """fee_revones.csv (build_fee_revones.py) — Revones set-up rates + JO actuals per service. A SOURCE, not a decision."""
    if not path or not os.path.exists(path):
        return {}
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    out = {str(r["service_id"]).strip(): dict(r) for _, r in df.iterrows()}
    print(f"  fee_revones.csv: {len(out):,} services with a Revones DF set-up and/or JO actuals")
    return out


def load_fee_choice(path):
    """fee_df_choice.csv — the owner's pick among the DF options (pick = max|hr|rev|rev:<v>|revb:<v>|both|jo_rate|
    jo_avg|other; other uses df_pct/df_flat). Missing → max for every service."""
    if not path or not os.path.exists(path):
        return {}
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    out = {}
    for _, r in df.iterrows():
        sid = str(r.get("service_id", "")).strip()
        if sid and str(r.get("pick", "")).strip():
            out[sid] = {"pick": str(r["pick"]).strip(), "df_pct": _nums(r.get("df_pct")), "df_flat": _nums(r.get("df_flat")),
                        "note": str(r.get("note", "")).strip()}
    print(f"  fee_df_choice.csv: {len(out):,} services with an owner-chosen DF option")
    return out


def _df_amt(o, price):
    p = price if price and price > 0 else 10000.0          # no price → rank on a notional ฿10,000 ticket
    flat = o.get("baht") or 0
    ref = o.get("ref")
    if flat and ref and p < ref:
        flat = flat * p / ref
    return (o.get("pct") or 0) / 100 * p + flat


# ---- owner rule 2026-09-24: every SURGICAL procedure pays the surgeon DF 30 % ----------------------------------
# "ทุกหัตถการที่เป็นการผ่าตัด เราจะเสียค่า DF 30%" (e.g. ผ่าตัดไฝ SOS0101002, which had no DF source at all and fell to
# the placeholder 12 %). Scope he chose: group ศัลยกรรม, excluding ค่าดมยา / OR / แอดมิท lines, and ONLY where no master
# (HR / Revones / JO / Q2 machine) gives a real DF — a real rate always wins (ตัดหนังหน้าท้อง Revones 30 % stays as is).
# The 30 % is also offered as a selectable option on every surgical service, so the owner can pick it over a master.
SURGERY_DF_PCT = 30.0
SURGERY_GROUP = "ศัลยกรรม"
SURGERY_EXCL_SUBGROUP = "ค่าดมยา / OR / แอดมิท"
def is_surgery(group, subgroup):
    return group == SURGERY_GROUP and subgroup != SURGERY_EXCL_SUBGROUP
def surgery_option(price):
    o = {"key": "surgery", "src": "กฎผ่าตัด", "lbl": f"กฎ: หัตถการผ่าตัด DF {SURGERY_DF_PCT:g}% (เจ้าของ 2026-09-24)",
         "pct": SURGERY_DF_PCT, "baht": None, "ref": None, "max_ok": False, "note": "ใช้เมื่อไม่มี DF จาก master"}
    o["amt"] = round(_df_amt(o, price), 2)
    return o
def surgery_profile(hr, price):
    base = dict(hr) if hr else {"df_pct": None, "df_flat": None, "df_ref_price": None, "df_net": False, "referral": None,
                                "course_open": None, "tx": None, "nurse": None, "pt": None, "attm": None,
                                "source": "", "note": "", "effective": ""}
    base["keep_mflat"] = True
    base["df_pct"], base["df_flat"], base["df_ref_price"] = SURGERY_DF_PCT, None, None
    base["source"] = "DF:กฎผ่าตัด 30% (ไม่มี DF จาก HR/Revones/JO)"
    base["note"] = f"DF ใช้กฎหัตถการผ่าตัด {SURGERY_DF_PCT:g}% (เจ้าของ 2026-09-24) — ไม่มีอัตราจาก HR / Revones / JO / Q2 สำหรับบริการนี้"
    return base


def df_options(sid, price, hr, rv, mprof):
    """Every DF figure any source gives for this service → [{key, src, lbl, pct, baht, ref, amt, max_ok, note}]."""
    opts = []
    add = lambda **k: opts.append(k)
    if hr and (hr.get("df_pct") is not None or hr.get("df_flat")):
        add(key="hr", src="HR", lbl="HR workbook (1SLC_ค่ามือTx DF, มีผล " + (hr.get("effective") or "2025-05-01") + ")",
            pct=hr.get("df_pct"), baht=hr.get("df_flat") or None, ref=hr.get("df_ref_price") or None, max_ok=True, note="")
    if rv:
        rp, rb = _nums(rv.get("rev_df_pct")), _nums(rv.get("rev_df_flat"))
        sus = set(_nums(rv.get("rev_df_flat_suspect")))
        when = (" สร้าง " + rv["rev_created"]) if rv.get("rev_created") else ""
        for v in rp:
            add(key="rev" if len(rp) == 1 else f"rev:{v:g}", src="Revones",
                lbl=f"Revones Service Task DF {v:g}%{when}", pct=v, baht=None, ref=None, max_ok=True, note="")
        for v in rb:
            add(key="revb" if len(rb) == 1 else f"revb:{v:g}", src="Revones",
                lbl=f"Revones Service Task DF ฿{v:,.0f}/หน่วย{when}" + (" ⚠ หน่วยน่าจะผิด" if v in sus else ""),
                pct=0.0, baht=v, ref=None, max_ok=v not in sus, note="")
        if rp and rb:
            add(key="both", src="Revones", lbl=f"Revones ทั้งสองอย่าง DF {max(rp):g}% + ฿{max(rb):,.0f}",
                pct=max(rp), baht=max(rb), ref=None, max_ok=False, note="รวมทั้ง % และ ฿ (ปกติเลือกอย่างใดอย่างหนึ่งตามเคส)")
        per = rv.get("jo_period") or "2026"
        if rv.get("jo_rate"):
            add(key="jo_rate", src="JO", lbl=f"JO จริง: อัตรามาตรฐานล่าสุดที่ถูกใช้ {float(rv['jo_rate']):g}% ({rv.get('jo_rate_date','')})",
                pct=float(rv["jo_rate"]), baht=None, ref=None, max_ok=True, note=rv.get("jo_rate_mix", ""))
        if rv.get("jo_avg_pct"):
            add(key="jo_avg", src="JO", lbl=f"JO จริง: เฉลี่ย {float(rv['jo_avg_pct']):.2f}% ({rv.get('jo_lines','')} บรรทัด, {per})",
                pct=float(rv["jo_avg_pct"]), baht=None, ref=None, max_ok=float(rv["jo_avg_pct"]) <= 60,
                note="รวมเคส MK ครึ่งเรท / No DF / ค่าหมอเฉพาะแบรนด์ = ที่จ่ายจริงโดยเฉลี่ย")
    if opts and mprof and mprof.get("df_pct") is not None and not (hr and hr.get("df_pct") is not None):
        # what the app used BEFORE for this service (machine DF % + any HR ฿) stays a candidate, so "the highest" can
        # never quietly drop below it — except the placeholder default 12 %, which has no source behind it
        dflt = (mprof.get("source") or "default") == "default"
        hb = (hr or {}).get("df_flat") or None
        add(key="machine", src="Q2" if not dflt else "ค่าเริ่มต้น",
            lbl=(f"เดิม: ราย machine ({mprof.get('source') or 'default'}) DF {mprof['df_pct']:g}%" + (f" + HR ฿{hb:,.0f}" if hb else "")
                 + (" — ค่าเริ่มต้นระบบ ไม่มีที่มา (ไม่นับเป็นค่าสูงสุด)" if dflt else "")),
            pct=mprof["df_pct"], baht=hb, ref=(hr or {}).get("df_ref_price") or None, max_ok=not dflt, note="")
    if not opts and mprof and mprof.get("df_pct") is not None:
        add(key="machine", src="Q2", lbl=f"ราย machine ({mprof.get('source') or 'default'}) DF {mprof['df_pct']:g}%",
            pct=mprof["df_pct"], baht=mprof.get("df_flat"), ref=None, max_ok=True, note="")
    for o in opts:
        o["amt"] = round(_df_amt(o, price), 2)
    return opts


def resolve_df(sid, price, hr, rv, choice, mprof):
    """Build the service-level profile with the chosen DF option (default: highest amount at the service's price)
    + pct extras/flat fees taken as the max of HR and Revones. Returns (sprof or None, opts, pick_key, note)."""
    opts = df_options(sid, price, hr, rv, mprof)
    if not opts or (opts[0]["key"] == "machine" and not hr and not rv):
        return (hr, opts, None, "")
    cand = [o for o in opts if o["max_ok"]] or opts
    best = max(cand, key=lambda o: o["amt"])
    pick, why = best, "สูงสุด (worst case)"
    if choice:
        c = choice["pick"]
        if c == "other":
            pick = {"key": "other", "src": "เจ้าของ", "lbl": "กำหนดเอง (Other) " + (choice.get("note") or ""),
                    "pct": (choice["df_pct"] or [0])[0], "baht": (choice["df_flat"] or [None])[0], "ref": None,
                    "max_ok": False, "note": choice.get("note", "")}
            pick["amt"] = round(_df_amt(pick, price), 2)
            opts.append(pick)
            why = "เจ้าของเลือก"
        elif c != "max":
            hit = next((o for o in opts if o["key"] == c), None)
            if hit:
                pick, why = hit, "เจ้าของเลือก"
    base = dict(hr) if hr else {"df_pct": None, "df_flat": None, "df_ref_price": None, "df_net": False, "referral": None,
                                "course_open": None, "tx": None, "nurse": None, "pt": None, "attm": None,
                                "source": "", "note": "", "effective": ""}
    # the HR workbook gave NO DF % for this service → the machine-level extras (Q2 tf / rev_share / commission) were
    # always kept for it; choosing a % option here must not silently drop them (C-Glow rev_share ฿1,300 did)
    base["keep_mflat"] = not (hr and hr.get("df_pct") is not None)
    base["df_pct"], base["df_flat"], base["df_ref_price"] = pick.get("pct"), pick.get("baht"), pick.get("ref")
    if rv:
        for key, col in (("course_open", "rev_course_open_pct"), ("referral", "rev_ref_pct")):
            vals = [x for x in [base.get(key)] + _nums(rv.get(col)) if x is not None]
            base[key] = max(vals) if vals else None
        for key, col in (("nurse", "rev_nurse"), ("tx", "rev_therapist"), ("pt", "rev_pt")):
            if base.get(key):                       # Revones ฿ only where the workbook already carries that field
                base[key] = max([base[key]] + _nums(rv.get(col)))
    srcs = sorted({o["src"] for o in opts if o["key"] != "other"})
    base["source"] = "DF:" + pick["src"] + " (" + why + " จาก " + "/".join(srcs) + ")"
    def _v(o):
        parts = ([f"{o['pct']:g}%"] if o.get("pct") else []) + ([f"฿{o['baht']:,.0f}"] if o.get("baht") else [])
        return " + ".join(parts) or "0%"
    others = " · ".join(f"{o['src']} {_v(o)}" + (" ✔" if o is pick else "") for o in opts)
    base["note"] = (f"DF ใช้ {pick['lbl']} — {why} · ตัวเลือก: {others}"
                    + (" · " + rv["note"] if rv and rv.get("note") else "")
                    + (" · " + hr["note"] if hr and hr.get("note") else ""))
    return (base, opts, pick["key"], why)


def merge_fee_profile(mprof, sprof):
    """Service-level master wins where it speaks; machine-level fee_master fills the rest.
    Rules (2026-09-10): service df_pct present -> DF %, referral/course_open REPLACE the machine's pct extras
    (commission/agency/ดูแล); flat fees: service tx/nurse/pt/attm if present, else the machine's tf/nurse/pt/rev_share
    (no double count — the workbook's Tx never overlaps a machine tf). others_pct always from the machine.
    No df_pct in the service row (e.g. only Tx) -> machine DF% + machine extras + the service's flat fees."""
    if not sprof:
        return mprof
    p = dict(mprof)
    has_df = sprof.get("df_pct") is not None and not sprof.get("keep_mflat")
    if sprof.get("df_pct") is not None:
        p["df_pct"] = sprof["df_pct"]
    if has_df:
        for k in ["commission", "agency", "ดูแล"]:
            p[k] = None
    if sprof.get("df_flat") is not None:
        p["df_flat"] = sprof["df_flat"]
        p["df_ref_price"] = sprof.get("df_ref_price")
    if sprof.get("df_net"):
        p["df_net"] = True
    for k in ["referral", "course_open"]:
        p[k] = sprof.get(k) or None
    svc_flat = {k: sprof.get(k) for k in ["tx", "nurse", "pt", "attm"] if sprof.get(k)}
    if svc_flat or has_df:
        # owner 2026-09-10: when the new master covers the service, the small Q2 machine-level flat fees (tf 30–40,
        # rev_share…) are already inside Others 10% → drop them; only the master's own Tx/Nurse/PT/ATTM remain
        for k in ["tf", "nurse", "pt", "rev_share", "tx", "attm"]:
            p[k] = None
        p.update(svc_flat)
    p["source"] = sprof.get("source") or p.get("source")
    p["fee_level"] = "service" if has_df or svc_flat else "machine+service"
    dropped = [k for k in ["tf", "nurse", "pt", "rev_share"] if mprof.get(k)] if (has_df or svc_flat) else []
    p["fee_note"] = (sprof.get("note", "") + (" · " if sprof.get("note") and dropped else "")
                     + (("ตัด " + "/".join(dropped) + " จาก Q2 ราย machine ออก (อยู่ใน Others 10% แล้ว)") if dropped else ""))
    p["verified"] = True if has_df else p.get("verified", False)
    return p


# Alternative therapist-fee structures the owner can switch between in the simulator (2026-09-10: "CS Elite ต่างกัน
# เอาเป็นตัวเลือกได้ไหม แต่เลือก worst case มาโชว์ก่อน"). Baseline margin uses fee_master (Q2 ฿200/หนีบ); the app
# defaults to "worst" = the higher of the two for the package's หนีบ count.
FEE_ALT = {
    m: {"unit": "หนีบ", "default": "worst", "options": [
        {"key": "q2", "label": "Q2: TF ฿200/หนีบ", "kind": "per_unit", "value": 200},
        {"key": "tier", "label": "ค่ามือ TX ต่อเคส: 1–6 หนีบ ฿300 · 7–12 ฿500 · 13–18 ฿700 · 19+ ฿900",
         "kind": "tier_per_case", "tiers": [[6, 300], [12, 500], [18, 700], [9999, 900]]},
    ]} for m in ["Coolsculpting ELITE", "Cool Sculpting"]}


def load_fee_override(path):
    """fee_service_override.csv — the owner's OWN per-service fee decisions, the highest-precedence layer
    (owner 2026-09-15: "โปรที่ save ไว้มีปรับ DF/Fee ... เผื่อ Q2 database ที่เราอ่านมันไม่ update").
    Columns: service_id, df_pct, com_pct, df_flat, nurse, therapist, others_pct, df_net, apply, note, source,
    updated. `com_pct` is ONE number for the whole referral + course-open + commission + agency + ค่าดูแล bucket
    (owner 2026-09-16: "แยกช่องค่า com/แนะนำ 1 ช่อง, DF อีก 1 ช่อง") and REPLACES every PCT_FEES entry.
    Written by the app's "📚 เรียนรู้จากโปรที่บันทึกไว้" panel (⬇ download) — blank cells leave the master value
    alone, so a row can override only DF% and inherit everything else. apply=N rows are ignored."""
    if not path or not os.path.exists(path):
        return {}
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    out = {}
    for _, r in df.iterrows():
        sid = str(r.get("service_id", "")).strip()
        if not sid or str(r.get("apply", "Y")).strip().upper() == "N":
            continue
        o = {}
        for k in ("df_pct", "com_pct", "df_flat", "nurse", "therapist", "others_pct"):
            v = str(r.get(k, "")).strip()
            if v:
                try:
                    o[k] = float(v)
                except ValueError:
                    pass
        dn = str(r.get("df_net", "")).strip().upper()
        if dn in ("Y", "N"):
            o["df_net"] = dn == "Y"
        if o:
            o["note"] = str(r.get("note", "")).strip()
            out[sid] = o
    if out:
        print(f"  fee_service_override.csv: {len(out):,} บริการที่เจ้าของกำหนดค่าธรรมเนียมเอง (ทับ master)")
    return out


def apply_fee_override(prof, ov):
    """Overlay one owner decision on the resolved profile. Only the cells he filled in are replaced."""
    if not ov:
        return prof
    p = dict(prof)
    for k in ("df_pct", "df_flat", "others_pct", "nurse", "therapist"):
        if k in ov:                       # profile keys are flat (see load_fee_master)
            p[k] = ov[k] or None
    if "com_pct" in ov:                   # ONE referral+commission number replaces every pct extra
        for k in PCT_FEES:
            p[k] = None
        p["commission"] = ov["com_pct"] or None
    if "df_net" in ov:
        p["df_net"] = ov["df_net"]
    p["source"] = (p.get("source") or "") + " +เจ้าของกำหนดเอง"
    p["level"] = "owner"
    p["note"] = ((p.get("note") or "") + " · " + (ov.get("note") or "ตั้งค่าเองในแอป")).strip(" ·")
    return p


def apply_fees(price, cost, wastage, prof):
    """CM = price - inventory - DF - extra fees - Others, per ONE service unit."""
    if price is None or (isinstance(price, float) and np.isnan(price)) or not price:
        return None
    if cost is None or (isinstance(cost, float) and np.isnan(cost)):
        return None
    inv = cost * (1 + wastage)
    df_base = max(price - inv, 0) if prof.get("df_net") else price      # owner 2026-09-10: some entities pay DF on revenue net of inventory
    df_flat = prof.get("df_flat") or 0
    ref = prof.get("df_ref_price")
    if df_flat and ref and price < ref:        # DF fix "ถ้าขายไม่เต็มราคาตั้ง ให้ลดตามสัดส่วน"
        df_flat = df_flat * price / ref
    df_fee = (prof.get("df_pct") or 0) / 100 * df_base + df_flat
    extra = {}
    for k in PCT_FEES:
        v = (prof.get(k) or 0) / 100 * price
        if v: extra[k] = round(v, 2)
    for k in FLAT_FEES:
        v = prof.get(k) or 0
        if v: extra[k] = round(v, 2)
    others = (prof.get("others_pct") if prof.get("others_pct") is not None
              else DEFAULT_OTHERS_PCT * 100) / 100 * price
    tot_extra = sum(extra.values())
    cm = price - inv - df_fee - tot_extra - others
    return {"b_inventory": round(inv, 2), "b_df": round(df_fee, 2),
            "b_extra": round(tot_extra, 2), "b_extra_detail": extra,
            "b_others": round(others, 2), "b_cm": round(cm, 2),
            "b_cm_pct": round(cm / price, 4),
            "fee_source": prof.get("source", ""), "fee_verified": prof.get("verified", False),
            "fee_df_pct": prof.get("df_pct"), "fee_df_flat": prof.get("df_flat"), "fee_df_net": bool(prof.get("df_net")),
            "fee_df_ref_price": prof.get("df_ref_price"), "fee_level": prof.get("fee_level", "machine"), "fee_note": prof.get("fee_note", ""),
            "fee_others_pct": prof.get("others_pct"),
            "fee_extra_rates": {k: prof.get(k) for k in PCT_FEES + FLAT_FEES if prof.get(k)},
            "fee_extra_kind": {k: ("pct" if k in PCT_FEES else "flat")
                               for k in PCT_FEES + FLAT_FEES if prof.get(k)}}


def jo_line_map(jo_path, jos):
    """Full inventory lines (all products) for a given set of Job Orders —
    so the app can drill JO -> every product consumed in that JO."""
    jos = set(map(str, jos))
    jo = read_jo(jo_path, usecols=["Job Order No", "วันที่", "รหัสสินค้า",
                                "ชื่อสินค้า (Product)", "Lot", "Quantity", "หน่วย",
                                "Unit Value", "Total Value"])
    jo["JO"] = jo["Job Order No"].astype(str)
    jo = jo[jo["JO"].isin(jos)].copy()
    jo["q"] = pd.to_numeric(jo["Quantity"], errors="coerce")
    jo["v"] = pd.to_numeric(jo["Total Value"], errors="coerce")
    jo["u"] = pd.to_numeric(jo["Unit Value"], errors="coerce")
    out = {}
    for j, g in jo.groupby("JO"):
        lines = []
        for _, r in g.iterrows():
            lines.append({"c": str(r["รหัสสินค้า"]),
                          "n": ("" if pd.isna(r["ชื่อสินค้า (Product)"]) else str(r["ชื่อสินค้า (Product)"]))[:60],
                          "lot": ("" if pd.isna(r["Lot"]) else str(r["Lot"])),
                          "q": None if pd.isna(r["q"]) else round(float(r["q"]), 2),
                          "uom": ("" if pd.isna(r["หน่วย"]) else str(r["หน่วย"])),
                          "u": None if pd.isna(r["u"]) else round(float(r["u"]), 2),
                          "v": None if pd.isna(r["v"]) else round(float(r["v"]), 2)})
        out[j] = {"date": str(g["วันที่"].dropna().iloc[0])[:10] if g["วันที่"].notna().any() else "",
                  "n_lines": len(lines),
                  "total_value": round(float(g["v"].abs().sum()), 2),
                  "lines": lines}
    return out


PER_SESSION_MIN_UNITS = 10     # service sold per unit/shot when Revones books >=10 units per JO line
PER_SESSION_MAX_QTY = 3        # a material drawn <3 pcs per JO line is a per-session consumable
# NOT a rule: "units_per_line >= 100 -> scale EVERY line". Tried 2026-09-15 for the hair-transplant
# per-graft services and it destroyed ฿672M of revenue — Ulthera/Oligio/MPT sell per SHOT and their tip
# card IS drawn per shot in the JO (600 SH per tip), so the <3-pcs-per-JO test is what correctly leaves
# that line alone. Oligio X went ฿3.50 -> ฿0.0047/shot. Per-graft services stay flagged review_unit.

PS_RATIO = {}   # service_id -> (act ratio, avg ratio) applied by apply_per_session


def apply_per_session(df, prov):
    """Unit-basis repair #2 (2026-09-03): a service sold PER UNIT (Botox (U): ~158 units per
    JO line) lists per-SESSION consumables in its BOM (dressing set, cannula, needle — drawn
    ~1 pc per JO). Costing them once per unit overstates cost (Dysport 17.34 -> 34.46/unit).
    Rule: if units_per_line >= 10 and the service is not already unit_map 'divide',
    every BOM line whose material averages < 3 pcs per JO line is divided by units_per_line.
    std cost is scaled proportionally. Records the adjustment in unit_adj (mode per_session)."""
    def avg_qty(codes):
        v = [prov[c]["total_qty"] / prov[c]["n_lines"] for c in codes
             if c in prov and prov[c].get("n_lines")]
        return min(v) if v else None
    n_svc = 0
    for i, r in df.iterrows():
        upl = r.get("units_per_line")
        det = r.get("bom_detail")
        ua = r.get("unit_adj")
        if not isinstance(det, list) or not det or upl is None or pd.isna(upl) or upl < PER_SESSION_MIN_UNITS:
            continue
        if isinstance(ua, dict) and ua.get("mode") == "divide":
            continue
        old_total = sum(b["cost"] for b in det)
        k = 0
        for b in det:
            if b.get("override"):
                continue                      # override qty is already per sold unit
            aq = avg_qty(b.get("codes") or [])
            if aq is not None and aq < PER_SESSION_MAX_QTY and b["cost"] > 0:
                b["cost_per_session"] = b["cost"]
                b["cost"] = round(b["cost"] / upl, 4)
                if b.get("cost_avg") is not None:
                    b["cost_avg"] = round(b["cost_avg"] / upl, 4)
                b["per_session"] = True
                k += 1
        if not k:
            continue
        new_total = sum(b["cost"] for b in det)
        ratio = new_total / old_total if old_total else 1.0
        df.at[i, "act_material_cost"] = round(new_total, 4)
        prev_avg = r.get("avg_material_cost")
        new_avg = round(sum(b.get("cost_avg") or 0 for b in det), 4)
        df.at[i, "avg_material_cost"] = new_avg
        # remembered so the PER-YEAR costs (computed by the engine before this repair) get the same scaling
        PS_RATIO[r["service_id"]] = (ratio, (new_avg / float(prev_avg)) if prev_avg and not pd.isna(prev_avg) and float(prev_avg) else ratio)
        if r.get("std_material_cost") is not None and not pd.isna(r.get("std_material_cost")):
            df.at[i, "std_material_cost"] = round(float(r["std_material_cost"]) * ratio, 4)
        adj = {"mode": "per_session", "units_per_line": round(float(upl), 1), "n_lines_scaled": k,
               "reason": f"ขายต่อหน่วย ({upl:.0f} หน่วย/JO) — วัสดุต่อครั้ง {k} รายการ ÷ {upl:.0f}"}
        if isinstance(ua, dict):
            adj["prior"] = ua
        df.at[i, "unit_adj"] = adj
        n_svc += 1
    print(f"  per_session: {n_svc} services adjusted")
    return df


def load_odoo_master(bom_dir):
    """data/odoo/product_master.csv (from odoo_master.py) -> {default_code: {...}}. Missing -> {}.
    Prefers active + sale_ok rows when a code appears more than once (multi-company duplicates)."""
    path = os.path.join(bom_dir, "data", "odoo", "product_master.csv")
    if not os.path.exists(path):
        print("  odoo master: not found (run  .\\RUN.bat odoo  to pull) — products limited to JO codes")
        return {}
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    df["default_code"] = df["default_code"].str.strip()
    df = df[df["default_code"] != ""]
    for c in ("list_price", "standard_price", "weight", "volume"):
        if c in df:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    rank = (df.get("active", "True").astype(str).str.lower().eq("true").astype(int) * 2
            + df.get("sale_ok", "False").astype(str).str.lower().eq("true").astype(int))
    df = df.assign(_r=rank).sort_values("_r", ascending=False).drop_duplicates("default_code")
    out = {}
    for _, r in df.iterrows():
        pack = None
        if r.get("packaging"):
            try:   # "Box:12 | Case:144" -> smallest qty
                pack = min(float(x.split(":")[-1]) for x in str(r["packaging"]).split("|") if ":" in x)
            except ValueError:
                pack = None
        out[r["default_code"]] = {
            "name": r.get("name", ""), "type": r.get("type", ""), "categ": r.get("categ", ""),
            "uom": r.get("uom", ""), "list_price": None if pd.isna(r.get("list_price")) else float(r["list_price"]),
            "std_cost": None if pd.isna(r.get("standard_price")) else float(r["standard_price"]),
            "sale_ok": str(r.get("sale_ok", "")).lower() == "true", "active": str(r.get("active", "")).lower() == "true",
            "pack": pack, "company": r.get("company", ""),
        }
    print(f"  odoo master: {len(out):,} codes ({sum(1 for v in out.values() if v['type']=='service'):,} services)")
    return out


def compute_price(rev_path):
    """Baseline realized price per service from Revones (revenue / served sessions)."""
    r = read_parquet_safe(rev_path, columns=[
        "Joborderno", "Branch", "Date", "ContractID", "ServiceID", "ServiceName",
        "ServedSessionConvert", "rc_amount_plan_a", "AccountCode", "Status"])
    r["AccountCode"] = r["AccountCode"].astype(str)
    r["rev"] = pd.to_numeric(r["rc_amount_plan_a"], errors="coerce")
    r["sess"] = pd.to_numeric(r["ServedSessionConvert"], errors="coerce")
    isrev = (r["AccountCode"].str.startswith("4")
             & (~r["ContractID"].astype(str).str.startswith("CP"))
             & (r["Status"] != "Void"))
    rev = r[isrev]
    g = rev.groupby("ServiceID").agg(
        revenue=("rev", "sum"), sessions=("sess", "sum"),
        n_jo=("Joborderno", "nunique"), n_branch=("Branch", "nunique"),
        n_lines=("sess", "size"),
        rev_service_name=("ServiceName", "first")).reset_index()
    # units sold per JO line — >=10 means the service is sold per unit/shot (Botox (U), Ulthera Shot)
    g["units_per_line"] = g["sessions"] / g["n_lines"].replace(0, np.nan)
    g["price"] = g["revenue"] / g["sessions"].replace(0, np.nan)
    return g, r, rev


def top_jos_by_service(rev, top_n=12):
    """Per service: the JOs that generated its revenue (top_n by revenue, with share of the service total)
    + n_jo / concentration — feeds the app's interactive drill-down (group -> service -> JO)."""
    g = (rev.groupby(["ServiceID", "Joborderno"])
            .agg(rev=("rev", "sum"), sess=("sess", "sum"), branch=("Branch", "first"), date=("Date", "first"))
            .reset_index())
    tot = g.groupby("ServiceID")["rev"].sum()
    njo = g.groupby("ServiceID")["Joborderno"].nunique()
    g["share"] = g["rev"] / g["ServiceID"].map(tot).replace(0, np.nan)
    g = g.sort_values(["ServiceID", "rev"], ascending=[True, False])
    out = {}
    for sid, x in g.groupby("ServiceID"):
        top = x.head(top_n)
        # how many JOs make 80% of revenue (concentration)
        cs = x["rev"].cumsum() / max(float(tot.get(sid, 0)), 1e-9)
        n80 = int((cs < 0.8).sum() + 1) if len(x) else 0
        out[str(sid)] = {"n_jo": int(njo.get(sid, 0)), "n80": min(n80, int(njo.get(sid, 0))),
                         "top_share": round(float(top["rev"].sum() / tot.get(sid, 1)), 3) if tot.get(sid, 0) else None,
                         "jos": [[str(r["Joborderno"]), (str(r["date"])[:10] if pd.notna(r["date"]) else ""),
                                  str(r["branch"]) if pd.notna(r["branch"]) else "", round(float(r["rev"])),
                                  round(float(r["sess"]), 1), round(float(r["share"]), 4)] for _, r in top.iterrows()]}
    return out


OUT_IQR_K = 1.5        # Tukey fence
OUT_LO_MULT = 0.5      # ...but never tighter than [median × 0.5, median × 2.0]: a service whose list price is one
OUT_HI_MULT = 2.0      #    fixed number (IQR = 0) would otherwise flag every promo/branch price as an outlier
OUT_MIN_LINES = 5


def price_stats_by_service(rev, top_out=8, bins=10):
    """Per service: distribution of the realized unit price across Revones JO lines (rev ÷ sess per line) and
    the OUTLIER lines — outside the Tukey fence [Q1 − 1.5·IQR, Q3 + 1.5·IQR] widened to at least
    [median × 0.5, median × 2] (so a promo at −30% or a branch list price at +40% is NOT an outlier, but a package
    allocation of ฿16,128 on a ฿1,750 session or a ฿3 Ulthera shot is), plus free lines (rev ≤ 0 with units served). Returns stats + the price/revenue/sessions with outliers removed
    (`price_ex`, `rev_ex`, `sess_ex`) so the app can flip between "รวม" and "ตัด outlier" without recomputing.
    Owner 2026-09-08: "น่าจะมี outlier — ขอดูได้ และเลือกตัด/ไม่ตัด"."""
    x = rev[["ServiceID", "Joborderno", "Branch", "Date", "rev", "sess"]].copy()
    x = x[(x["sess"] > 0) | (x["rev"] != 0)]
    x["u"] = np.where(x["sess"] > 0, x["rev"] / x["sess"].replace(0, np.nan), np.nan)
    out = {}
    for sid, g in x.groupby("ServiceID"):
        pr = g["u"].dropna()
        if len(pr) < OUT_MIN_LINES:
            continue
        q1, med, q3 = pr.quantile([0.25, 0.5, 0.75])
        iqr = q3 - q1
        lo = min(q1 - OUT_IQR_K * iqr, med * OUT_LO_MULT)
        hi = max(q3 + OUT_IQR_K * iqr, med * OUT_HI_MULT)
        is_free = (g["sess"] > 0) & (g["rev"] <= 0)
        is_out = is_free | (g["u"].notna() & ((g["u"] < lo) | (g["u"] > hi)))
        o = g[is_out]
        keep = g[~is_out]
        rev_ex, sess_ex = float(keep["rev"].sum()), float(keep["sess"].sum())
        p1, p99 = pr.quantile([0.01, 0.99])
        rng_lo, rng_hi = float(min(p1, med)), float(max(p99, med))
        if rng_hi - rng_lo < max(1.0, abs(float(med)) * 0.02):     # flat distribution → fixed ±5% window
            w = max(1.0, abs(float(med)) * 0.05)
            rng_lo, rng_hi = float(med) - w, float(med) + w
        cnt, edges = np.histogram(pr.clip(rng_lo, rng_hi), bins=bins, range=(rng_lo, rng_hi))
        top = o.assign(_d=(o["u"].fillna(0) - med).abs() * o["sess"].clip(lower=1)).sort_values("_d", ascending=False).head(top_out)
        out[str(sid)] = {
            "n_lines": int(len(g)), "median": round(float(med), 2), "p10": round(float(pr.quantile(0.1)), 2),
            "p90": round(float(pr.quantile(0.9)), 2), "min": round(float(pr.min()), 2), "max": round(float(pr.max()), 2),
            "lo": round(float(lo), 2), "hi": round(float(hi), 2),
            "hist": [int(c) for c in cnt], "hist_lo": round(rng_lo, 2), "hist_hi": round(rng_hi, 2),
            "n_out": int(len(o)), "n_free": int(is_free.sum()),
            "out_rev": round(float(o["rev"].sum())), "out_sess": round(float(o["sess"].sum()), 1),
            "rev_ex": round(rev_ex), "sess_ex": round(sess_ex, 1),
            "price_ex": round(rev_ex / sess_ex, 4) if sess_ex else None,
            "out_jos": [[str(r["Joborderno"]), (str(r["Date"])[:10] if pd.notna(r["Date"]) else ""),
                         str(r["Branch"]) if pd.notna(r["Branch"]) else "", round(float(r["rev"])),
                         round(float(r["sess"]), 1), (round(float(r["u"]), 2) if pd.notna(r["u"]) else None),
                         ("free" if (r["sess"] > 0 and r["rev"] <= 0) else ("high" if pd.notna(r["u"]) and r["u"] > hi else "low"))]
                        for _, r in top.iterrows()],
        }
    return out


def branch_matrix(rev, top_n=80):
    """Per (branch × service) realized price for the top-N services by revenue —
    feeds the app's branch heatmap (which branches discount which services)."""
    top = (rev.groupby("ServiceID")["rev"].sum().sort_values(ascending=False)
              .head(top_n).index.astype(str).tolist())
    sub = rev[rev["ServiceID"].astype(str).isin(top)]
    g = sub.groupby(["ServiceID", "Branch"]).agg(rev=("rev", "sum"), sess=("sess", "sum")).reset_index()
    branches = sorted(g["Branch"].astype(str).unique().tolist())
    cells = {}
    for _, r in g.iterrows():
        if not r["sess"]: continue
        cells.setdefault(str(r["ServiceID"]), {})[str(r["Branch"])] = [round(float(r["rev"])), round(float(r["sess"]), 1)]
    return {"branches": branches, "services": top, "cells": cells}


def compute_jo_actual(jo_path, rev_all, svc_cost):
    """Real inventory value drawn per JO, allocated across the JO's services by
    (structural actual cost x sessions). Returns per-service actual cost/session."""
    jo = read_jo(jo_path, usecols=["Job Order No", "Total Value"])
    jo["tv"] = pd.to_numeric(jo["Total Value"], errors="coerce").abs()
    jo_tot = jo.groupby("Job Order No")["tv"].sum().rename("jo_value")

    # service lines for those JOs (2026), with sessions and structural weight
    lines = rev_all[rev_all["Joborderno"].isin(jo_tot.index)].copy()
    lines["sess"] = pd.to_numeric(lines["ServedSessionConvert"], errors="coerce").fillna(0)
    cost_map = svc_cost.set_index("service_id")["act_material_cost"].to_dict()
    lines["w"] = lines["ServiceID"].map(cost_map).fillna(0) * lines["sess"]
    # fallback weight = sessions where structural weight is 0 for the whole JO
    wsum = lines.groupby("Joborderno")["w"].transform("sum")
    fallback = lines.groupby("Joborderno")["sess"].transform("sum")
    lines["w2"] = np.where(wsum > 0, lines["w"], lines["sess"])
    wsum2 = lines.groupby("Joborderno")["w2"].transform("sum").replace(0, np.nan)
    lines["alloc"] = lines["Joborderno"].map(jo_tot) * lines["w2"] / wsum2
    out = lines.groupby("ServiceID").agg(
        jo_alloc_value=("alloc", "sum"), jo_sessions=("sess", "sum")).reset_index()
    out["jo_actual_cost"] = out["jo_alloc_value"] / out["jo_sessions"].replace(0, np.nan)
    return out[["ServiceID", "jo_actual_cost", "jo_sessions"]]


def _find(bom_dir, pattern):
    import glob
    hits = glob.glob(os.path.join(bom_dir, pattern))
    if not hits:
        raise FileNotFoundError(f"ไม่พบไฟล์ที่ตรง '{pattern}' ใน {bom_dir}")
    return sorted(hits)[-1]   # newest by name (date-prefixed files)


def main(bom_dir=".", parquet=None, outdir="public"):
    bom_x = _find(bom_dir, "*FinalBom*.xlsx")
    q2_x = _find(bom_dir, "Q2*Peak*.xlsx")
    import glob as _glob
    jo_x = sorted(_glob.glob(os.path.join(bom_dir, "*JO_Inventory_Detail*.xlsx")))   # ALL years found (2025, 2026, …)
    if not jo_x:
        raise FileNotFoundError(f"ไม่พบไฟล์ *JO_Inventory_Detail*.xlsx ใน {bom_dir}")
    if not parquet:
        # default: the Revones export in the sibling Rental project
        parquet = os.path.normpath(os.path.join(bom_dir, "..", "Rental", "data",
                                                 "Jo_Master_data.parquet"))
    print("  BOM   :", bom_x)
    print("  Q2    :", q2_x)
    print("  JO inv:", jo_x)
    print("  Revones:", parquet)

    umap = {}
    ump = os.path.join(bom_dir, "unit_map.csv")
    if os.path.exists(ump):
        u = pd.read_csv(ump)
        for _, r in u[u["apply"].astype(str).str.upper() == "Y"].iterrows():
            umap[str(r["service_id"])] = {"mode": r["mode"], "divisor": r.get("divisor"),
                                          "reason": str(r.get("reason", ""))}
        print(f"  unit_map: {len(umap)} services adjusted")
    from cost_engine import load_bom_overrides, load_menu_map
    ovr = load_bom_overrides(os.path.join(bom_dir, "bom_overrides.csv"))
    # standalone services that ARE one menu of an IV-drip buffet (see build_menu_map.py)
    mmap = load_menu_map(os.path.join(bom_dir, "bom_menu_map.csv"))
    print(f"  bom_overrides: {sum(len(v) for v in ovr.values())} lines on {len(ovr)} services")
    from jo_io import read_jo, jo_years
    cost_years = jo_years(jo_x)
    print(f"  JO inventory years: {cost_years}")
    print("1/4 cost engine (BOM) ..."); svc_cost, _ = build_service_costs(bom_x, q2_x, jo_x, umap, ovr, mmap)
    # per-year cost (owner 2026-09-08: "ต้นทุนปี 25 กับ 26 ต่างกัน — ขอ filter 25+26 / 25 / 26"): same engine on the
    # JO lines of ONE year at a time; a year is only offered when a JO_Inventory file for it exists (≥2,000 lines —
    # jo_io.MIN_YEAR_LINES — so the 11 stray Dec-2025 lines inside the 2026 file do not become a "2025 cost").
    cost_by_year = {}
    if len(cost_years) == 1:      # one JO file → that year's cost IS the all-years cost
        cost_by_year[str(cost_years[0])] = svc_cost.set_index("service_id")[["act_material_cost", "avg_material_cost"]].to_dict("index")
    elif len(cost_years) > 1:
        jo_all = read_jo(jo_x)
        for y in cost_years:
            print(f"    cost engine for {y} ...")
            cy, _ = build_service_costs(bom_x, q2_x, jo_all[jo_all["year"] == y], umap, ovr, mmap)
            cost_by_year[str(y)] = cy.set_index("service_id")[["act_material_cost", "avg_material_cost"]].to_dict("index")
    print("2/4 price (Revones) ...");   price, rev_all, rev_ok = compute_price(parquet)
    print("3/4 actual (JO alloc) ...");  jo_act = compute_jo_actual(jo_x, rev_all, svc_cost)

    print("4/4 merge & margin ...")
    price = price.rename(columns={"ServiceID": "service_id"})
    jo_act = jo_act.rename(columns={"ServiceID": "service_id"})
    df = svc_cost.merge(price, on="service_id", how="outer")
    df = df.merge(jo_act, on="service_id", how="left")
    # names: BOM name preferred, else Revones name
    df["service_name"] = df["service_name"].where(df["service_name"].astype(bool),
                                                   df["rev_service_name"])
    df["service_name"] = df["service_name"].fillna(df["rev_service_name"]).fillna("(ไม่ทราบชื่อ)")
    df["category"] = df["category"].fillna("(ไม่มี BOM)")
    df["machine"] = df["machine"].fillna("(ไม่มี BOM)")
    if "bom_source" not in df.columns:
        df["bom_source"] = None
    df["has_bom"] = df["std_material_cost"].notna()
    df["has_price"] = df["price"].notna() & (df["price"] > 0)

    print("  + material provenance ...")
    prov_all = material_provenance(jo_x)
    df = apply_per_session(df, prov_all)
    # BUG FIX 2026-09-25 (owner: "ทำไมต้นทุน Botox Hutox วิ่งไป 30.13 ทั้งที่ sum ได้ 13.31"): cost_by_year was taken from
    # the engine BEFORE apply_per_session, so picking a year in the app swapped the per-session repair back out
    # (Hutox 13.31 → 30.13: the Dressing Set ฿17.12 per JO charged per UNIT again; 42 services, all per_session).
    # Scale every year's cost by the same ratio the repair applied to the headline cost.
    n_fix = 0
    for y, m in cost_by_year.items():
        for sid, (ra, rv) in PS_RATIO.items():
            c = m.get(sid)
            if not c:
                continue
            if c.get("act_material_cost") is not None and not pd.isna(c["act_material_cost"]):
                c["act_material_cost"] = float(c["act_material_cost"]) * ra
            if c.get("avg_material_cost") is not None and not pd.isna(c["avg_material_cost"]):
                c["avg_material_cost"] = float(c["avg_material_cost"]) * rv
            n_fix += 1
    print(f"  per-year cost: per_session repair applied to {n_fix} service-years")

    # cost coverage tier
    def tier(row):
        if not row["has_bom"]:
            return "no_bom"                      # service sold but no BOM defined
        if not row["n_materials_total"]:
            return "no_consumable"               # BOM exists, no material (cost known = 0)
        cov = row["cost_coverage"]
        if cov is None or (isinstance(cov, float) and np.isnan(cov)):
            return "no_consumable"
        return "full" if cov >= 0.999 else "partial"
    df["cost_tier"] = df.apply(tier, axis=1)

    # baseline margin using ACTUAL material cost + per-machine fee master
    FEES = load_fee_master(os.path.join(bom_dir, "fee_master.csv"))
    FEES_SVC = load_fee_service(os.path.join(bom_dir, "fee_service.csv"))
    print(f"  fee_service.csv: {len(FEES_SVC)} services with service-level DF/referral/Tx")
    FEES_REV = load_fee_revones(os.path.join(bom_dir, "fee_revones.csv"))
    FEES_CHOICE = load_fee_choice(os.path.join(bom_dir, "fee_df_choice.csv"))
    FEES_OVR = load_fee_override(os.path.join(bom_dir, "fee_service_override.csv"))
    try:
        _fs = pd.read_csv(os.path.join(bom_dir, "fee_service.csv"), encoding="utf-8-sig", dtype={"service_id": str})
        FEES_SVC_ROWS = json.loads(_fs.where(pd.notnull(_fs), None).to_json(orient="records", force_ascii=False))
    except Exception as e:
        print("  ! fee_service rows for the app:", e)
        FEES_SVC_ROWS = []
    _have = {r["service_id"] for r in FEES_SVC_ROWS}
    for sid, rv in FEES_REV.items():            # the fee tab lists Revones-only services too
        if sid not in _have:
            FEES_SVC_ROWS.append({"service_id": sid, "service_name": rv.get("service_name"), "source": "Revones"})
    try:
        _fm = pd.read_csv(os.path.join(bom_dir, "fee_master.csv"), encoding="utf-8-sig")
        FEES_ROWS = json.loads(_fm.where(pd.notnull(_fm), None).to_json(orient="records", force_ascii=False))
    except Exception:
        FEES_ROWS = []
    DEF = {"df_pct": DEFAULT_DF_PCT * 100, "others_pct": DEFAULT_OTHERS_PCT * 100,
           "source": "default", "confidence": "none", "verified": False}
    fee_cols = ["b_inventory", "b_df", "b_extra", "b_extra_detail", "b_others",
                "b_cm", "b_cm_pct", "fee_source", "fee_verified",
                "fee_df_pct", "fee_df_flat", "fee_df_net", "fee_df_ref_price", "fee_level", "fee_note", "fee_others_pct",
                "fee_extra_rates", "fee_extra_kind"]
    # group/subgroup are needed HERE (surgery DF rule), not only for the app taxonomy later → classify a light copy now
    from category_map import apply_category_map as _acm
    _cmp = os.path.join(bom_dir, "category_map.csv")
    _light = [{"service_id": str(r["service_id"]), "service_name": r["service_name"], "category": r.get("category"), "machine": r["machine"]}
              for _, r in df.iterrows()]
    _acm(_light, _cmp if os.path.exists(_cmp) else None)
    GRP = {x["service_id"]: (x["group"], x["subgroup"]) for x in _light}
    n_surg_rule = 0
    recs, dfo = [], []
    for _, r in df.iterrows():
        sid = str(r["service_id"])
        mprof = FEES.get(str(r["machine"]), DEF)
        pr = r["price"] if (r["price"] is not None and not (isinstance(r["price"], float) and np.isnan(r["price"]))) else None
        sprof, opts, pick, why = resolve_df(sid, pr, FEES_SVC.get(sid), FEES_REV.get(sid), FEES_CHOICE.get(sid), mprof)
        g, sg = GRP.get(sid, (None, None))
        if is_surgery(g, sg):
            opts = list(opts) + [surgery_option(pr)]
            # "no DF from any master" = resolve_df fell back to the machine profile AND that profile is the placeholder default
            no_master = (sprof is None or sprof.get("df_pct") is None) and (mprof.get("source") or "default") == "default" \
                        and not (FEES_CHOICE.get(sid) and FEES_CHOICE[sid]["pick"] == "other")
            if no_master:
                sprof, pick, why = surgery_profile(FEES_SVC.get(sid), pr), "surgery", "กฎผ่าตัด 30%"
                n_surg_rule += 1
        prof = merge_fee_profile(mprof, sprof)
        if pick == "surgery":
            prof["fee_level"] = "rule"
        prof = apply_fee_override(prof, FEES_OVR.get(sid))
        res = apply_fees(r["price"], r["act_material_cost"], WASTAGE_UPLIFT, prof)
        recs.append(res or {c: None for c in fee_cols})
        dfo.append({"fee_df_opts": [{k: o.get(k) for k in ("key", "src", "lbl", "pct", "baht", "ref", "amt", "max_ok", "note")}
                                    for o in opts] if len(opts) else None,
                    "fee_df_pick": pick, "fee_df_why": why or None})
    print(f"  surgery DF rule: {n_surg_rule} services in ศัลยกรรม had no master DF -> {SURGERY_DF_PCT:g}%")
    _dfo = pd.DataFrame(dfo, index=df.index)
    for c in ("fee_df_opts", "fee_df_pick", "fee_df_why"):
        df[c] = _dfo[c]
    fdf = pd.DataFrame(recs, index=df.index)
    for c in fee_cols:
        df[c] = fdf[c] if c in fdf else None

    # data-quality flag: material cost implausibly high vs price -> the BOM costing
    # unit (e.g. a whole vial) likely differs from the Revones pricing unit (per unit).
    def dflag(r):
        if not r["has_price"] or r["b_cm"] is None or (isinstance(r["b_cm"], float) and np.isnan(r["b_cm"])):
            return "no_margin"
        ratio = (r["b_inventory"] or 0) / r["price"] if r["price"] else None
        if ratio is not None and ratio > 0.7:
            return "review_unit"
        return "ok"
    df["cost_ratio"] = df.apply(lambda r: round((r["b_inventory"] or 0) / r["price"], 3)
                                if r["price"] else None, axis=1)
    df["data_flag"] = df.apply(dflag, axis=1)

    # tidy records
    keep = ["service_id", "service_name", "category", "machine", "cost_tier",
            "has_bom", "has_price",
            "std_material_cost", "act_material_cost", "avg_material_cost", "jo_actual_cost",
            "cost_coverage", "n_materials_costed", "n_materials_total",
            "price", "revenue", "sessions", "n_jo", "n_branch",
            "b_inventory", "b_df", "b_extra", "b_extra_detail", "b_others",
            "b_cm", "b_cm_pct", "fee_source", "fee_verified",
            "fee_df_pct", "fee_df_flat", "fee_df_net", "fee_df_ref_price", "fee_level", "fee_note", "fee_others_pct",
            "fee_extra_rates", "fee_extra_kind", "fee_df_opts", "fee_df_pick", "fee_df_why",
            "cost_ratio", "data_flag", "bom_detail", "unit_adj", "bom_source",
            "bom_sheet", "bom_menu", "bom_menu_src", "bom_is_buffet"]
    rec = df[keep].copy()
    for c in rec.select_dtypes(include=[float]).columns:
        rec[c] = rec[c].replace({np.nan: None})
    rec = rec.where(pd.notnull(rec), None)
    records = json.loads(rec.to_json(orient="records", force_ascii=False))

    print("  + category map (group / subgroup) ...")
    from category_map import apply_category_map, write_category_map, GROUPS
    cmp_path = os.path.join(bom_dir, "category_map.csv")
    apply_category_map(records, cmp_path if os.path.exists(cmp_path) else None)
    if not os.path.exists(cmp_path):
        write_category_map(records, cmp_path); print(f"    wrote {cmp_path} (edit to re-file machines)")
    print("  + observed BOM from single-service JOs ...")
    from bom_gap import observed_bom, flag_gaps, write_gap_xlsx
    observed = observed_bom(jo_x, rev_ok)
    gap_missing, gap_unused = flag_gaps(observed, records)
    print(f"    services with observed BOM: {len(observed):,} · missing-in-BOM rows: {len(gap_missing):,} · in-BOM-not-drawn: {len(gap_unused):,}")
    try:
        os.makedirs(os.path.join(bom_dir, "dist"), exist_ok=True)
        write_gap_xlsx(os.path.join(bom_dir, "dist", "BOM_Gap.xlsx"), gap_missing, gap_unused, observed, records)
    except Exception as e:
        print(f"    ! BOM_Gap.xlsx not written: {e}")
    ovr_rows = [{"service_id": sid, "service_name": o.get("service_name", ""), "material_code": o["code"],
                 "material_name": o.get("name", ""), "qty": o["qty"], "mode": o["mode"], "note": o.get("note", "")}
                for sid, lst in ovr.items() for o in lst]

    # compact catalogue of EVERY JO product code (885) — the simulator's "สินค้าพ่วง" add-on picker
    fee_prod = {}
    fpp = os.path.join(bom_dir, "fee_product.csv")
    if os.path.exists(fpp):
        _fp = pd.read_csv(fpp, encoding="utf-8-sig")
        fee_prod = {str(r["product_code"]).strip(): float(r["df_pct"]) for _, r in _fp.iterrows() if pd.notna(r.get("df_pct"))}
        print(f"  fee_product.csv: {len(fee_prod)} products with Doctor fee %")
    products = {k: {"name": v["name"], "uom": v.get("uom", ""), "latest": v["latest_cost"],
                    "latest_date": v["latest_date"], "avg": v["unit_cost"], "n_jo": v["n_jo"],
                    "qty": v["total_qty"], "min": v["unit_min"], "max": v["unit_max"],
                    "monthly": [[m["m"], m["unit"]] for m in v.get("monthly", [])],
                    "latest_jos": [[j["jo"], j["date"], j["qty"], j["unit"]] for j in v.get("latest_jos", [])[:3]],
                    "df_pct": fee_prod.get(k)}
                for k, v in prov_all.items()}
    # + Odoo product master (optional): list price / std cost / category for JO codes, and sellable
    #   products that have never been drawn through a JO (cost falls back to Odoo standard_price)
    odoo = load_odoo_master(bom_dir)
    n_new = 0
    for code, o in odoo.items():
        if code in products:
            p = products[code]
            p.update({"list_price": o["list_price"], "std_cost": o["std_cost"], "categ": o["categ"],
                      "type": o["type"], "pack_hint": o["pack"], "odoo_name": o["name"] if o["name"] != p["name"] else None})
        elif o["active"] and o["sale_ok"] and o["type"] != "service":
            products[code] = {"name": o["name"], "uom": o["uom"], "latest": None, "latest_date": None, "avg": None,
                              "n_jo": 0, "qty": 0, "min": None, "max": None, "monthly": [], "latest_jos": [],
                              "list_price": o["list_price"], "std_cost": o["std_cost"], "categ": o["categ"],
                              "type": o["type"], "pack_hint": o["pack"], "src": "odoo"}
            n_new += 1
    # + brand names for codes whose JO name is only the Odoo variant suffix "(Volume: …, Strength: …)" —
    #   owner 2026-09-11: "หา Mounjaro ที่เป็นปากกา ไม่เจอ มันต้องใช้รหัสเท่านั้น" (see product_names.py)
    import product_names
    _named, _missing = product_names.enrich(products, bom_x, bom_dir)
    product_names.write_alias_todo(bom_dir, products, _missing)
    if odoo:
        print(f"  products catalogue: {len(products):,} codes (+{n_new:,} Odoo-only sellable)")
        # services: Odoo list price for service-type products whose code == ServiceID (fallback price)
        svc_lp = {c: o["list_price"] for c, o in odoo.items() if o["type"] == "service" and o["list_price"]}
        hit = 0
        for s in records:
            lp = svc_lp.get(s["service_id"])
            s["odoo_list_price"] = lp
            if lp: hit += 1
        print(f"  services with Odoo list price: {hit:,}")
    prov = prov_all
    # keep only materials actually referenced by a BOM detail (smaller payload)
    used = set()
    for s in records:
        for b in (s.get("bom_detail") or []):
            used.update(b.get("codes") or [])
    prov = {k: v for k, v in prov.items() if k in used}

    print("  + branch × service matrix ...")
    bmat = branch_matrix(rev_ok, top_n=80)
    print("  + top JOs per service (drill-down) ...")
    tj = top_jos_by_service(rev_ok, top_n=12)
    for s in records:
        s["top_jos"] = tj.get(s["service_id"])
    print("  + per-year revenue / price / cost ...")
    rev_ok = rev_ok.assign(year=pd.to_datetime(rev_ok["Date"], errors="coerce").dt.year)
    rev_years = sorted(int(y) for y in rev_ok["year"].dropna().unique())
    by_year = {}
    for y in rev_years:
        ry = rev_ok[rev_ok["year"] == y]
        g = ry.groupby("ServiceID").agg(revenue=("rev", "sum"), sessions=("sess", "sum"), n_jo=("Joborderno", "nunique"))
        g["price"] = g["revenue"] / g["sessions"].replace(0, np.nan)
        psy = price_stats_by_service(ry)
        by_year[str(y)] = (g, psy)
    for s in records:
        yrs = {}
        for y, (g, psy) in by_year.items():
            sid = s["service_id"]
            row = g.loc[sid] if sid in g.index else None
            cy = cost_by_year.get(y, {}).get(sid)
            e = {"revenue": round(float(row["revenue"])) if row is not None else 0,
                 "sessions": round(float(row["sessions"]), 1) if row is not None else 0,
                 "n_jo": int(row["n_jo"]) if row is not None else 0,
                 "price": (round(float(row["price"]), 4) if row is not None and pd.notna(row["price"]) else None),
                 "act_material_cost": (None if cy is None or pd.isna(cy["act_material_cost"]) else round(float(cy["act_material_cost"]), 2)),
                 "avg_material_cost": (None if cy is None or pd.isna(cy["avg_material_cost"]) else round(float(cy["avg_material_cost"]), 2)),
                 "price_stats": psy.get(sid)}
            yrs[y] = e
        s["years"] = yrs
    print(f"    revenue years: {rev_years} · cost years: {cost_years}")
    print("  + customer volume & visit density (traffic) ...")
    from traffic import build_traffic
    svc_meta = {s["service_id"]: {"machine": s.get("machine"), "group": s.get("group"), "name": s.get("service_name")}
                for s in records}
    traffic, svc_vol = build_traffic(read_parquet_safe, parquet, svc_meta)
    for s in records:
        v = svc_vol.get(s["service_id"])
        s["n_visits"] = v["jo"] if v else 0
        s["n_cust"] = v["cust"] if v else 0
    print(f"    visits: {traffic['totals']['jo']:,} · customers: {traffic['totals']['cust']:,} · days: {traffic['totals']['days']}")
    print("  + unit-price distribution / outliers per service ...")
    ps = price_stats_by_service(rev_ok)
    n_out_svc = 0
    for s in records:
        s["price_stats"] = ps.get(s["service_id"])
        if s["price_stats"] and s["price_stats"]["n_out"]:
            n_out_svc += 1
    print(f"    services with outlier lines: {n_out_svc}")
    print("  + JO line drill-down ...")
    sample_jos = set()
    for m in prov.values():
        for j in (m.get("sample_jos") or []) + (m.get("latest_jos") or []):
            sample_jos.add(j["jo"])
    # + top-3 revenue JOs of the 250 biggest services, so the revenue drill can open the JO's product lines too
    for s in sorted(records, key=lambda x: -(x.get("revenue") or 0))[:250]:
        for j in ((s.get("top_jos") or {}).get("jos") or [])[:3]:
            sample_jos.add(j[0])
    jolines = jo_line_map(jo_x, sample_jos)

    os.makedirs(outdir, exist_ok=True)
    payload = {
        "years": {"revenue": [str(y) for y in rev_years], "cost": [str(y) for y in cost_years]},
        "traffic": traffic,
        "generated_at": dt.datetime.now().isoformat(timespec="seconds"),
        "defaults": {"wastage": WASTAGE_UPLIFT, "df_pct": DEFAULT_DF_PCT,
                     "others_pct": DEFAULT_OTHERS_PCT},
        "n_services": len(records),
        "services": records,
        "materials": prov,
        "products": products,
        "jo_lines": jolines,
        "branch": bmat,
        "overrides": ovr_rows,
        "gap_share": 0.5,
        "groups": {k: {"color": v[0], "desc": v[1]} for k, v in GROUPS.items()},
        "fee_master": FEES_ROWS,
        "fee_service": FEES_SVC_ROWS,
        "fee_df_choice": [{"service_id": k, "pick": v["pick"], "df_pct": (v["df_pct"] or [None])[0],
                           "df_flat": (v["df_flat"] or [None])[0], "note": v["note"]} for k, v in FEES_CHOICE.items()],
        "fee_alt": FEE_ALT,
    }
    with open(f"{outdir}/margin_data.json", "w", encoding="utf-8") as f:
        # 2026-12-01: NaN/Infinity are not valid JSON (browser fetch().json() fails on Cloudflare) → write null
        import math
        def _clean(o):
            if isinstance(o, float): return None if (math.isnan(o) or math.isinf(o)) else o
            if isinstance(o, dict): return {k: _clean(v) for k, v in o.items()}
            if isinstance(o, (list, tuple)): return [_clean(v) for v in o]
            try:
                import numpy as _np
                if isinstance(o, _np.floating): return None if not _np.isfinite(o) else float(o)
            except Exception: pass
            return o
        json.dump(_clean(payload), f, ensure_ascii=False, allow_nan=False)
    # console summary
    priced = rec[rec["b_cm_pct"].notna()]
    print(f"\nservices: {len(rec)} | with BOM: {rec['has_bom'].sum()} | "
          f"with price: {rec['has_price'].sum()} | fully margined: {len(priced)}")
    print(f"median CM%%: {priced['b_cm_pct'].median()*100:.1f}%")
    return payload


if __name__ == "__main__":
    bom_dir = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
    parquet = sys.argv[2] if len(sys.argv) > 2 else None
    outdir = sys.argv[3] if len(sys.argv) > 3 else os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "public")
    main(bom_dir, parquet, outdir)
