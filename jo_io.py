# -*- coding: utf-8 -*-
"""jo_io.py — one loader for the JO_Inventory_Detail workbook(s).

`read_jo(src, usecols=None)` accepts a path, a LIST of paths (every `*JO_Inventory_Detail*.xlsx` in the folder —
e.g. "…JO ปี 2025.xlsx" + "…JO ปี 2026.xlsx" are concatenated) or an already-loaded DataFrame (used for the
per-year cost run: main() filters the combined frame by year and hands it to the same functions). Each workbook is
read from disk once and cached, so the 5 places that used to call pd.read_excel on the same 12 MB file stop
re-reading it. A `year` column (from วันที่) is always present."""
import pandas as pd

_CACHE = {}
SHEET = "JO_Inventory_Detail"


def _load_one(path):
    if path not in _CACHE:
        df = pd.read_excel(path, sheet_name=SHEET)
        df["year"] = pd.to_datetime(df["วันที่"], errors="coerce").dt.year
        df["_src"] = str(path)
        _CACHE[path] = df
    return _CACHE[path]


def read_jo(src, usecols=None):
    if isinstance(src, pd.DataFrame):
        df = src
    elif isinstance(src, (list, tuple)):
        df = pd.concat([_load_one(p) for p in src], ignore_index=True) if len(src) > 1 else _load_one(src[0])
    else:
        df = _load_one(src)
    if usecols:
        cols = [c for c in usecols if c in df.columns]
        return df[cols].copy()
    return df.copy()


MIN_YEAR_LINES = 2000   # a "cost year" needs real coverage — the 2026 file carries 11 stray lines dated 28–31 Dec 2025


def jo_years(src, min_lines=MIN_YEAR_LINES):
    df = read_jo(src, ["year"])
    vc = df["year"].dropna().astype(int).value_counts()
    return sorted(int(y) for y, n in vc.items() if n >= min_lines)
