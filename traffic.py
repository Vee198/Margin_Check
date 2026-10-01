# -*- coding: utf-8 -*-
"""traffic.py — customer volume & visit density from the Revones JO master (owner 2026-09-08:
"วิเคราะห์ปริมาณลูกค้าว่าใช้บริการไหนเยอะ (heatmap by branch) + density ว่าในเดือนนั้นลูกค้าเข้าวันไหนเยอะ เพื่อ track โปร").

Units: a VISIT = one Job Order (Joborderno: one customer at one branch on one date); a CUSTOMER = CustomerID;
a NEW customer = first JO in the whole export (data starts 2025-01, so Jan-2025 "new" is really "first seen").
Lines counted: Status != Void and ServedSessionConvert > 0 (a service actually served), de-duplicated per JO×ServiceID
(Revones repeats a service line per accounting entry). Revenue rules are NOT applied here — free / contract sessions
are traffic too.

Output (DATA.traffic): dates[], branches[], machines[], groups[], matrices [date][col] of ints —
by_branch {jo, cust, new, sess}, by_machine {jo, cust} (top-60 machines by JO + 'อื่นๆ'), by_group {jo, cust} —
monthly [[YYYY-MM, jo, cust, new]], svc_top [{sid, name, machine, group, jo, cust, sess, by_branch{b:[jo,cust]}}]
(top-80 services by JO). Each service record also gets n_visits / n_cust."""
import numpy as np
import pandas as pd

TOP_MACHINES = 60
TOP_SERVICES = 80


def _matrix(df, row_key, col_key, rows, cols, agg_series):
    """agg_series: Series indexed by (row_key, col_key) -> int. Returns list of lists [row][col]."""
    ri = {r: i for i, r in enumerate(rows)}
    ci = {c: i for i, c in enumerate(cols)}
    m = np.zeros((len(rows), len(cols)), dtype=np.int64)
    for (rk, ck), v in agg_series.items():
        i, j = ri.get(rk), ci.get(ck)
        if i is not None and j is not None:
            m[i, j] = int(v)
    return m.tolist()


def build_traffic(read_parquet_safe, parquet, svc_meta):
    r = read_parquet_safe(parquet, columns=["Joborderno", "Branch", "Date", "CustomerID", "ServiceID",
                                            "ServedSessionConvert", "Status"])
    r["sess"] = pd.to_numeric(r["ServedSessionConvert"], errors="coerce").fillna(0)
    r = r[(r["Status"] != "Void") & (r["sess"] > 0)].copy()
    r["d"] = pd.to_datetime(r["Date"], errors="coerce").dt.strftime("%Y-%m-%d")
    r = r[r["d"].notna()]
    r["Branch"] = r["Branch"].astype(str)
    r["cid"] = r["CustomerID"].astype(str)

    # ---- visits (JO level) ----
    jo = r.groupby("Joborderno").agg(d=("d", "min"), b=("Branch", "first"), c=("cid", "first"),
                                     sess=("sess", "sum")).reset_index()
    first = jo.groupby("c")["d"].min()
    jo["new"] = jo["d"] == jo["c"].map(first)
    dates = sorted(jo["d"].unique())
    # fill the full calendar so the app can draw months without holes
    full = pd.date_range(dates[0], dates[-1], freq="D").strftime("%Y-%m-%d").tolist()
    branches = sorted(jo["b"].unique())

    g = jo.groupby(["d", "b"])
    by_branch = {
        "jo": _matrix(jo, "d", "b", full, branches, g["Joborderno"].nunique()),
        "cust": _matrix(jo, "d", "b", full, branches, g["c"].nunique()),
        "new": _matrix(jo, "d", "b", full, branches, jo[jo["new"]].groupby(["d", "b"])["c"].nunique()),
        "sess": _matrix(jo, "d", "b", full, branches, g["sess"].sum().round()),
    }

    # ---- service lines (JO × service) ----
    ln = r.drop_duplicates(["Joborderno", "ServiceID"]).copy()
    ln["machine"] = ln["ServiceID"].map(lambda s: (svc_meta.get(s) or {}).get("machine") or "(ไม่มี BOM)")
    ln["group"] = ln["ServiceID"].map(lambda s: (svc_meta.get(s) or {}).get("group") or "อื่นๆ")
    top_m = ln.groupby("machine")["Joborderno"].nunique().sort_values(ascending=False)
    keep = [m for m in top_m.index[:TOP_MACHINES] if m != "(ไม่มี BOM)"]
    ln["m2"] = ln["machine"].where(ln["machine"].isin(keep), "อื่นๆ")
    machines = keep + ["อื่นๆ"]
    gm = ln.groupby(["d", "m2"])
    by_machine = {"jo": _matrix(ln, "d", "m2", full, machines, gm["Joborderno"].nunique()),
                  "cust": _matrix(ln, "d", "m2", full, machines, gm["cid"].nunique())}
    groups = sorted(ln["group"].unique())
    gg = ln.groupby(["d", "group"])
    by_group = {"jo": _matrix(ln, "d", "group", full, groups, gg["Joborderno"].nunique()),
                "cust": _matrix(ln, "d", "group", full, groups, gg["cid"].nunique())}

    # ---- monthly totals ----
    jo["m"] = jo["d"].str.slice(0, 7)
    mon = jo.groupby("m").agg(jo=("Joborderno", "nunique"), cust=("c", "nunique"),
                              new=("new", "sum")).reset_index()
    monthly = [[row["m"], int(row["jo"]), int(row["cust"]), int(row["new"])] for _, row in mon.iterrows()]

    # ---- service volume ----
    sv = ln.groupby("ServiceID").agg(jo=("Joborderno", "nunique"), cust=("cid", "nunique"),
                                     sess=("sess", "sum")).reset_index()
    sv = sv.sort_values("jo", ascending=False)
    svc_vol = {str(x["ServiceID"]): {"jo": int(x["jo"]), "cust": int(x["cust"]), "sess": round(float(x["sess"]), 1)}
               for _, x in sv.iterrows()}
    top_s = sv.head(TOP_SERVICES)["ServiceID"].tolist()
    lb = ln[ln["ServiceID"].isin(top_s)].groupby(["ServiceID", "Branch"]).agg(
        jo=("Joborderno", "nunique"), cust=("cid", "nunique"))
    svc_top = []
    for sid in top_s:
        meta = svc_meta.get(sid) or {}
        bb = {}
        if sid in lb.index.get_level_values(0):
            for (s_, b_), row in lb.loc[[sid]].iterrows():
                bb[str(b_)] = [int(row["jo"]), int(row["cust"])]
        v = svc_vol[str(sid)]
        svc_top.append({"sid": str(sid), "name": meta.get("name") or str(sid), "machine": meta.get("machine") or "",
                        "group": meta.get("group") or "", "jo": v["jo"], "cust": v["cust"], "sess": v["sess"],
                        "by_branch": bb})

    # ---- per-service extras for the campaign planner (owner 2026-09-08): weekday pattern, monthly JOs, co-purchase ----
    MIN_JO_EXTRA = 10
    ln["dow"] = pd.to_datetime(ln["d"]).dt.dayofweek          # 0 = Monday
    ln["m"] = ln["d"].str.slice(0, 7)
    svc_extra = {}
    big = sv[sv["jo"] >= MIN_JO_EXTRA]["ServiceID"].tolist()
    lnb = ln[ln["ServiceID"].isin(big)]
    dow = lnb.groupby(["ServiceID", "dow"])["Joborderno"].nunique().unstack(fill_value=0).reindex(columns=range(7), fill_value=0)
    monthly_s = lnb.groupby(["ServiceID", "m"])["Joborderno"].nunique()
    # co-purchase: other services on the SAME JO (share of this service's JOs)
    jo_svcs = ln.groupby("Joborderno")["ServiceID"].apply(set)
    jo_of = lnb.groupby("ServiceID")["Joborderno"].apply(list)
    name_of = {k: (v.get("name") or k) for k, v in svc_meta.items()}
    for sid in big:
        jos = jo_of.get(sid, [])
        n = len(jos)
        cnt = {}
        for j in jos:
            for o in jo_svcs.get(j, ()):
                if o != sid:
                    cnt[o] = cnt.get(o, 0) + 1
        co = sorted(cnt.items(), key=lambda kv: -kv[1])[:6]
        svc_extra[str(sid)] = {
            "dow": [int(x) for x in dow.loc[sid].tolist()] if sid in dow.index else [0] * 7,
            "monthly": [[m, int(v)] for (s_, m), v in monthly_s.loc[[sid]].items()] if sid in monthly_s.index.get_level_values(0) else [],
            "co": [[str(o), round(c / n, 3), int(c)] for o, c in co if c / n >= 0.03],
        }

    return {"dates": full, "branches": branches, "machines": machines, "groups": groups, "svc_extra": svc_extra,
            "by_branch": by_branch, "by_machine": by_machine, "by_group": by_group,
            "monthly": monthly, "svc_top": svc_top,
            "totals": {"jo": int(jo["Joborderno"].nunique()), "cust": int(jo["c"].nunique()),
                       "days": len(full), "first": full[0], "last": full[-1]}}, svc_vol
