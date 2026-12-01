# -*- coding: utf-8 -*-
"""Bundle the app + data into (1) a double-click standalone HTML and
(2) a content-only page for publishing as an Artifact."""
import json, re, io, sys, os

BASE = os.path.dirname(os.path.abspath(__file__))
html = open(f"{BASE}/public/index.html", encoding="utf-8").read()
# 2026-12-01: PIN login users (public/pins.js) — inlined so the double-click file and the artifact page work without the separate file
_pins = f"{BASE}/public/pins.js"
if os.path.exists(_pins):
    html = html.replace('<script src="pins.js"></script>', "<script>" + open(_pins, encoding="utf-8").read() + "</script>")
data = open(f"{BASE}/public/margin_data.json", encoding="utf-8").read()
# re-serialise compactly (the pipeline writes ", " / ": " separators) — keeps the double-click file under ~20 MB
def _compact(s):
    try:
        return json.dumps(json.loads(s), ensure_ascii=False, separators=(",", ":"))
    except Exception:
        return s
data = _compact(data)
# competitor price reference (build_market.py) — optional; the app falls back to fetch() when served
_mk = f"{BASE}/public/market_prices.json"
market = open(_mk, encoding="utf-8").read() if os.path.exists(_mk) else "null"
# Lumie catalogue + packages (build_lumie.py) — optional; the app works without it
_lm = f"{BASE}/public/lumie.json"
lumie = open(_lm, encoding="utf-8").read() if os.path.exists(_lm) else "null"
# purchase prices (build_purchase.py: Odoo purchase.order.line or Cost per unit.xlsx) — optional second cost source
_pp = f"{BASE}/public/purchase_price.json"
purchase = open(_pp, encoding="utf-8").read() if os.path.exists(_pp) else "null"
# JO price statistics per material (build_jo_stats.py: min/max/mode/median/avg excl. free) — optional
_js = f"{BASE}/public/jo_price_stats.json"
jostat = open(_js, encoding="utf-8").read() if os.path.exists(_js) else "null"
# surgery / hospital case book (build_surgery.py) — optional
_sg = f"{BASE}/public/surgery.json"
surgery = open(_sg, encoding="utf-8").read() if os.path.exists(_sg) else "null"
# Revones Master Package (build_master_package.py) — optional
_mp = f"{BASE}/public/master_package.json"
masterpkg = open(_mp, encoding="utf-8").read() if os.path.exists(_mp) else "null"
# owner-decided unit costs (build_cost_override.py: cost_override.csv, e.g. Oligio X ฿5.18 from PO2511-0122) — optional
_co = f"{BASE}/public/cost_override.json"
costovr = open(_co, encoding="utf-8").read() if os.path.exists(_co) else "null"
# latest JO per service + INV cost of the newest JO in the JO Inventory file (build_jo_latest.py) — optional
_jl = f"{BASE}/public/jo_latest.json"
jolatest = open(_jl, encoding="utf-8").read() if os.path.exists(_jl) else "null"
# Master Package ↔ most-similar JO (+ its INV cost) per package (build_pkg_jo.py) — optional
_pj = f"{BASE}/public/pkg_jo.json"
pkgjo = open(_pj, encoding="utf-8").read() if os.path.exists(_pj) else "null"

# JO Inventory Cost tab (build_jo_cost.py → public/jo_cost.bin, gzip) — inlined as base64, un-gzipped in the browser — optional
import base64
_jc = f"{BASE}/public/jo_cost.bin"
jocost_b64 = base64.b64encode(open(_jc, "rb").read()).decode("ascii") if os.path.exists(_jc) else ""

# vendored PDF libraries (html2canvas + jsPDF) inlined so the double-click file works offline
libs = ""
for fn in ("html2canvas.min.js", "jspdf.umd.min.js"):
    fp = f"{BASE}/public/vendor/{fn}"
    if os.path.exists(fp):
        libs += "<script>" + open(fp, encoding="utf-8").read().replace("</script>", "<\\/script>") + "</script>\n"
inject = libs + "<script>window.MARGIN_DATA=" + data + ";window.MARKET_DATA=" + market + ";window.LUMIE_DATA=" + lumie + ";window.PURCHASE_DATA=" + purchase + ";window.SURGERY_DATA=" + surgery + ";window.JOSTAT_DATA=" + jostat + ";window.COSTOVR_DATA=" + costovr + ";window.MASTERPKG_DATA=" + masterpkg + ";window.JOLATEST_DATA=" + jolatest + ";window.PKGJO_DATA=" + pkgjo + ";window.JOCOST_B64=\"" + jocost_b64 + "\";</script>\n<script>"
standalone = html.replace("<script>", inject, 1)  # before the FIRST (main) script
with open(f"{BASE}/dist/SLC_Margin_Studio.html", "w", encoding="utf-8") as f:
    f.write(standalone)

# content-only for Artifact: strip doctype/html/head/body wrappers, keep <title>+<style>
title = re.search(r"<title>(.*?)</title>", html, re.S).group(1)
style = re.search(r"<style>.*?</style>", html, re.S).group(0)
body = re.search(r"<body>(.*?)</body>", html, re.S).group(1)
content = (f"<title>{title}</title>\n{style}\n"
           f"<script>window.MARGIN_DATA={data};window.MARKET_DATA={market};window.LUMIE_DATA={lumie};window.PURCHASE_DATA={purchase};window.SURGERY_DATA={surgery};window.JOSTAT_DATA={jostat};window.COSTOVR_DATA={costovr};window.MASTERPKG_DATA={masterpkg};window.JOLATEST_DATA={jolatest};window.PKGJO_DATA={pkgjo};window.JOCOST_B64='{jocost_b64}';</script>\n{body}")
with open(f"{BASE}/dist/artifact_page.html", "w", encoding="utf-8") as f:
    f.write(content)

print("standalone:", len(standalone)//1024, "KB | artifact:", len(content)//1024, "KB")
