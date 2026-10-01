# -*- coding: utf-8 -*-
"""
odoo_master.py — ดึง Product / Service master จาก Odoo 16 (odoo.slc-group.com) มาไว้ใน data\\odoo\\

วิธีใช้ (PowerShell ในโฟลเดอร์ BOM_COGS):
    .\\RUN.bat odoo          # ดึง master จาก Odoo แล้วรัน pipeline ต่อ
    py odoo_master.py        # ดึงอย่างเดียว
    py odoo_master.py --discover   # สำรวจว่ามี model ไหนเกี่ยวกับ package/service/bom (เขียน data\\odoo\\_discovery.txt)

หลักการ (เหมือนโปรเจกต์ GL_Analytics_Odoo / Auto_Approve_Odoo):
  - XML-RPC ปิดอยู่ → เปิด Chrome ที่ติดตั้งในเครื่องด้วย Playwright (persistent profile) แล้วยิง JSON-RPC
    /web/dataset/call_kw จากใน tab ที่ login แล้ว — login ครั้งแรกครั้งเดียว ครั้งต่อไป session ยังอยู่
  - ไม่เก็บรหัสผ่านที่ไหนทั้งนั้น
  - ถ้ามี ..\\GL_Analytics_Odoo\\profile อยู่แล้วจะใช้ profile นั้น (login ค้างอยู่แล้ว) ไม่งั้นสร้าง profile\\ ของตัวเอง

ผลลัพธ์ (CSV UTF-8 ใน data\\odoo\\):
  product_master.csv    ทุก product variant (product.product): default_code, name, type, categ, uom, list_price,
                        standard_price, sale_ok, purchase_ok, active, barcode, company, packaging
  service_master.csv    เฉพาะ type = service (บริการ/แพ็กเกจที่ตั้งเป็นสินค้าบริการใน Odoo)
  product_category.csv  หมวดสินค้า
  product_packaging.csv ขนาดบรรจุ (product.packaging) — ใช้เดา "แพ็ก" ให้สินค้าพ่วง
  mrp_bom.csv / mrp_bom_line.csv   ถ้าติดตั้งโมดูล Manufacturing (แพ็กเกจแบบ kit)
  _meta.json            เวลาดึง จำนวนแถว
build_margin_data.py จะอ่าน product_master.csv อัตโนมัติถ้ามี (ไม่มีก็ทำงานเหมือนเดิม)
"""
from __future__ import annotations

import csv
import json
import os
import sys
import time
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
OUT = HERE / "data" / "odoo"
CFG = {
    "url": "https://odoo.slc-group.com",
    # 1 Aesthetic Answer · 2 Claire · 3 Aesthetic Solution · 4 SLC Inter Lab · 9 Lumie House
    "company_ids": [1, 2, 3, 4, 9],
    "browser": "chrome",            # chrome → msedge → chromium
    "login_wait_minutes": 10,
    "batch": 2000,
}

try:
    from playwright.sync_api import sync_playwright
except ImportError:  # pragma: no cover
    print("ต้องติดตั้ง playwright ก่อน:  py -m pip install playwright   (ไม่ต้อง playwright install — ใช้ Chrome ในเครื่อง)")
    sys.exit(1)

CHANNELS = {"chrome": ["chrome", "msedge", "chromium"], "msedge": ["msedge", "chrome", "chromium"],
            "auto": ["chrome", "msedge", "chromium"], "chromium": ["chromium"]}

JS_SESSION = """
async () => {
  const r = await fetch('/web/session/get_session_info', {method:'POST',
    headers:{'Content-Type':'application/json'},
    body: JSON.stringify({jsonrpc:'2.0', method:'call', params:{}})});
  if (!r.ok) return null;
  const j = await r.json(); const s = j.result || {};
  if (!s.uid) return null;
  const ac = (s.user_companies && s.user_companies.allowed_companies) || {};
  return {uid: s.uid, name: s.name, login: s.username,
          companies: Object.values(ac).map(c => [c.id, c.name])};
}
"""
JS_CALL = """
async ({model, method, args, kwargs}) => {
  const r = await fetch('/web/dataset/call_kw', {method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({jsonrpc: '2.0', method: 'call', id: Date.now(), params: {model, method, args, kwargs}})});
  const text = await r.text(); let j;
  try { j = JSON.parse(text); } catch (e) { return {__html: text.slice(0, 200), __status: r.status}; }
  if (j.error) return {__error: j.error};
  return {result: j.result};
}
"""


def log(msg):
    print(datetime.now().strftime("%H:%M:%S"), msg, flush=True)


# ----------------------------------------------------------------------------- browser session
class OdooSession:
    def __init__(self, base_url, profile_dir, browser="chrome", headless=False):
        self.base_url = base_url.rstrip("/"); self.profile_dir = Path(profile_dir)
        self.browser = browser; self.headless = headless
        self._pw = None; self.context = None; self.page = None; self.user = None

    def __enter__(self):
        self.profile_dir.mkdir(parents=True, exist_ok=True)
        self._pw = sync_playwright().start()
        last = None
        for ch in CHANNELS.get(self.browser, CHANNELS["auto"]):
            try:
                kw = dict(user_data_dir=str(self.profile_dir), headless=self.headless,
                          viewport={"width": 1280, "height": 800},
                          args=["--disable-blink-features=AutomationControlled"])
                if ch != "chromium":
                    kw["channel"] = ch
                self.context = self._pw.chromium.launch_persistent_context(**kw)
                log(f"เปิดเบราว์เซอร์: {ch}")
                break
            except Exception as e:
                last = e; log(f"  เปิด {ch} ไม่ได้: {str(e).splitlines()[0][:100]}")
        if self.context is None:
            raise RuntimeError(f"เปิดเบราว์เซอร์ไม่ได้เลย: {last}")
        self.page = self.context.pages[0] if self.context.pages else self.context.new_page()
        self.page.set_default_timeout(60_000)
        return self

    def __exit__(self, *exc):
        try:
            if self.context: self.context.close()
        finally:
            if self._pw: self._pw.stop()

    def session_info(self):
        try:
            return self.page.evaluate(JS_SESSION)
        except Exception:
            return None

    def ensure_login(self, wait_minutes=10):
        self.page.goto(f"{self.base_url}/web", wait_until="domcontentloaded")
        info = self.session_info()
        if not info:
            log(f"กรุณา login Odoo ในหน้าต่างเบราว์เซอร์ที่เปิดขึ้น (รอได้ {wait_minutes} นาที)")
            deadline = time.time() + wait_minutes * 60
            while time.time() < deadline and not info:
                time.sleep(3); info = self.session_info()
            if not info:
                raise TimeoutError("ยังไม่ login ภายในเวลาที่กำหนด")
        self.user = info
        log(f"login เป็น {info.get('name')} (uid {info.get('uid')}) · บริษัท: " +
            ", ".join(f"{cid}:{n}" for cid, n in info.get("companies", [])))
        return info


class RPCError(Exception):
    pass


class OdooRPC:
    def __init__(self, page, company_ids, retries=3):
        self.page = page; self.company_ids = list(company_ids); self.retries = retries

    def call(self, model, method, args=None, **kwargs):
        kwargs = dict(kwargs)
        ctx = {"allowed_company_ids": self.company_ids, "lang": "th_TH", "tz": "Asia/Bangkok", "active_test": False}
        ctx.update(kwargs.pop("context", None) or {})
        kwargs["context"] = ctx
        payload = {"model": model, "method": method, "args": args or [], "kwargs": kwargs}
        last = None
        for attempt in range(1, self.retries + 1):
            try:
                res = self.page.evaluate(JS_CALL, payload)
            except Exception as e:
                last = RPCError(f"evaluate failed: {e}"); time.sleep(2 * attempt); continue
            if "__html" in res:
                raise RPCError(f"HTTP {res.get('__status')} — Odoo ตอบ HTML แทน JSON (session หมดอายุ?)")
            if "__error" in res:
                err = res["__error"]
                msg = (err.get("data") or {}).get("message") or err.get("message") or json.dumps(err)[:300]
                if attempt < self.retries and any(k in msg for k in ("could not serialize", "timeout", "deadlock", "Gateway")):
                    time.sleep(3 * attempt); last = RPCError(msg); continue
                raise RPCError(f"{model}.{method}: {msg}")
            return res.get("result")
        raise last or RPCError("rpc failed")

    def search_read_all(self, model, domain, fields, order="id asc", batch=2000):
        out, offset = [], 0
        while True:
            rows = self.call(model, "search_read", [domain], fields=fields, offset=offset, limit=batch, order=order)
            out.extend(rows)
            if len(rows) < batch:
                return out
            offset += batch
            log(f"  {model}: {len(out):,} แถว …")

    def fields_get(self, model):
        return self.call(model, "fields_get", [], attributes=["type", "string", "store", "relation"])

    def model_exists(self, model):
        try:
            self.call(model, "search_count", [[]])
            return True
        except RPCError:
            return False


# ----------------------------------------------------------------------------- helpers
def m2o_id(v):
    return int(v[0]) if isinstance(v, (list, tuple)) and v else None


def m2o_name(v):
    return (v[1] or "") if isinstance(v, (list, tuple)) and len(v) == 2 else ""


def write_csv(path, rows, cols):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow({c: ("" if r.get(c) is None else r.get(c)) for c in cols})
    log(f"  → {path.name}: {len(rows):,} แถว")


def pick_fields(available, wanted):
    """คืนเฉพาะฟิลด์ที่มีจริงใน Odoo instance นี้ (Odoo 16 บางตัวไม่มี detailed_type/แล้วแต่โมดูล)"""
    return [f for f in wanted if f in available]


# ----------------------------------------------------------------------------- pull
def pull(rpc):
    OUT.mkdir(parents=True, exist_ok=True)
    meta = {"pulled_at": datetime.now().isoformat(timespec="seconds"), "rows": {}}

    # 1) categories
    rows = rpc.search_read_all("product.category", [], ["id", "name", "complete_name", "parent_id"])
    cats = [{"categ_id": r["id"], "categ": r.get("complete_name") or r.get("name") or "",
             "parent_id": m2o_id(r.get("parent_id"))} for r in rows]
    write_csv(OUT / "product_category.csv", cats, ["categ_id", "categ", "parent_id"])
    meta["rows"]["product_category"] = len(cats)

    # 2) packaging (ขนาดบรรจุ) — ถ้ามี
    packs_by_prod = {}
    if rpc.model_exists("product.packaging"):
        rows = rpc.search_read_all("product.packaging", [], ["id", "name", "product_id", "qty", "barcode"])
        packs = [{"packaging_id": r["id"], "packaging": r.get("name") or "", "product_id": m2o_id(r.get("product_id")),
                  "qty": r.get("qty"), "barcode": r.get("barcode") or ""} for r in rows]
        write_csv(OUT / "product_packaging.csv", packs, ["packaging_id", "packaging", "product_id", "qty", "barcode"])
        for p in packs:
            packs_by_prod.setdefault(p["product_id"], []).append(f"{p['packaging']}:{p['qty']}")
        meta["rows"]["product_packaging"] = len(packs)

    # 3) product variants (product.product) — รหัส FM/FGC อยู่ที่ default_code ระดับ variant
    avail = rpc.fields_get("product.product")
    wanted = ["id", "product_tmpl_id", "default_code", "name", "display_name", "barcode",
              "type", "detailed_type", "categ_id", "uom_id", "uom_po_id",
              "list_price", "lst_price", "standard_price", "sale_ok", "purchase_ok", "active",
              "company_id", "weight", "volume", "description_sale", "product_template_attribute_value_ids",
              "write_date"]
    fields = pick_fields(avail, wanted)
    log(f"product.product fields: {', '.join(fields)}")
    rows = rpc.search_read_all("product.product", [("active", "in", [True, False])], fields)
    prods = []
    for r in rows:
        prods.append({
            "product_id": r["id"], "tmpl_id": m2o_id(r.get("product_tmpl_id")),
            "default_code": (r.get("default_code") or "").strip(),
            "name": r.get("name") or "", "display_name": r.get("display_name") or "",
            "barcode": r.get("barcode") or "",
            "type": r.get("detailed_type") or r.get("type") or "",
            "categ_id": m2o_id(r.get("categ_id")), "categ": m2o_name(r.get("categ_id")),
            "uom": m2o_name(r.get("uom_id")), "uom_po": m2o_name(r.get("uom_po_id")),
            "list_price": r.get("lst_price", r.get("list_price")), "standard_price": r.get("standard_price"),
            "sale_ok": bool(r.get("sale_ok")), "purchase_ok": bool(r.get("purchase_ok")), "active": bool(r.get("active")),
            "company_id": m2o_id(r.get("company_id")), "company": m2o_name(r.get("company_id")),
            "weight": r.get("weight"), "volume": r.get("volume"),
            "packaging": " | ".join(packs_by_prod.get(r["id"], [])),
            "description_sale": (r.get("description_sale") or "").replace("\n", " ")[:200],
            "write_date": r.get("write_date") or "",
        })
    cols = ["product_id", "tmpl_id", "default_code", "name", "display_name", "barcode", "type", "categ_id", "categ",
            "uom", "uom_po", "list_price", "standard_price", "sale_ok", "purchase_ok", "active", "company_id", "company",
            "weight", "volume", "packaging", "description_sale", "write_date"]
    write_csv(OUT / "product_master.csv", prods, cols)
    meta["rows"]["product_master"] = len(prods)
    svcs = [p for p in prods if p["type"] == "service"]
    write_csv(OUT / "service_master.csv", svcs, cols)
    meta["rows"]["service_master"] = len(svcs)

    # 4) mrp.bom (แพ็กเกจแบบ kit) — ถ้าติดตั้ง
    if rpc.model_exists("mrp.bom"):
        rows = rpc.search_read_all("mrp.bom", [("active", "in", [True, False])],
                                   ["id", "code", "product_tmpl_id", "product_id", "product_qty", "product_uom_id", "type", "active", "company_id"])
        boms = [{"bom_id": r["id"], "code": r.get("code") or "", "tmpl_id": m2o_id(r.get("product_tmpl_id")),
                 "tmpl": m2o_name(r.get("product_tmpl_id")), "product_id": m2o_id(r.get("product_id")),
                 "qty": r.get("product_qty"), "uom": m2o_name(r.get("product_uom_id")), "type": r.get("type") or "",
                 "active": bool(r.get("active")), "company_id": m2o_id(r.get("company_id"))} for r in rows]
        write_csv(OUT / "mrp_bom.csv", boms, ["bom_id", "code", "tmpl_id", "tmpl", "product_id", "qty", "uom", "type", "active", "company_id"])
        rows = rpc.search_read_all("mrp.bom.line", [], ["id", "bom_id", "product_id", "product_qty", "product_uom_id"])
        lines = [{"line_id": r["id"], "bom_id": m2o_id(r.get("bom_id")), "product_id": m2o_id(r.get("product_id")),
                  "product": m2o_name(r.get("product_id")), "qty": r.get("product_qty"), "uom": m2o_name(r.get("product_uom_id"))} for r in rows]
        write_csv(OUT / "mrp_bom_line.csv", lines, ["line_id", "bom_id", "product_id", "product", "qty", "uom"])
        meta["rows"]["mrp_bom"] = len(boms); meta["rows"]["mrp_bom_line"] = len(lines)
    else:
        log("  ไม่มีโมดูล mrp (ข้าม BOM/kit)")

    (OUT / "_meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=1), encoding="utf-8")
    log(f"เสร็จ — ไฟล์อยู่ที่ {OUT}")
    return meta


def discover(rpc):
    """สำรวจ model ที่ชื่อเกี่ยวกับ package / service / bom / job order ให้เจ้าของดูว่ามีอะไรน่าดึงเพิ่ม"""
    OUT.mkdir(parents=True, exist_ok=True)
    lines = [f"discovery {datetime.now():%Y-%m-%d %H:%M}", ""]
    rows = rpc.call("ir.model", "search_read",
                    [["|", "|", "|", "|", ("model", "ilike", "package"), ("model", "ilike", "service"),
                      ("model", "ilike", "bom"), ("model", "ilike", "job"), ("model", "ilike", "treatment")]],
                    fields=["model", "name", "transient"], limit=200)
    for r in rows:
        if r.get("transient"):
            continue
        try:
            n = rpc.call(r["model"], "search_count", [[]])
        except RPCError as e:
            n = f"ERR {str(e)[:60]}"
        lines.append(f"{r['model']:45} {r.get('name','')[:40]:40} rows={n}")
    lines.append(""); lines.append("product.product fields (stored):")
    for k, v in sorted(rpc.fields_get("product.product").items()):
        if v.get("store"):
            lines.append(f"  {k:40} {v.get('type'):12} {v.get('string','')}")
    (OUT / "_discovery.txt").write_text("\n".join(lines), encoding="utf-8")
    print("\n".join(lines[:60]))
    log(f"เขียน {OUT / '_discovery.txt'}")


def main():
    gl_profile = HERE.parent / "GL_Analytics_Odoo" / "profile"
    profile = gl_profile if gl_profile.exists() else HERE / "profile"
    log(f"profile: {profile}")
    with OdooSession(CFG["url"], profile, CFG["browser"]) as s:
        s.ensure_login(CFG["login_wait_minutes"])
        rpc = OdooRPC(s.page, CFG["company_ids"])
        if "--discover" in sys.argv:
            discover(rpc)
        else:
            pull(rpc)


if __name__ == "__main__":
    main()
