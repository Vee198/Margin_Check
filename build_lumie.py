# -*- coding: utf-8 -*-
"""Lumie catalogue + packages → public/lumie.json  (owner 2026-09-23: "เอารายการ package ทั้งหมดในไฟล์ 2 ไฟล์นี้ใส่ในโปรแกรม
แยกตามประเภทที่เคยแยก" · costs = SLC JO price for the same material, Lumie's own figure only where SLC has none)

Inputs (both owner-editable CSVs, seeded once by lumie_seed.py):
  lumie_catalog.csv   one row per Lumie service: code, name, group/subgroup/machine, unit, list price, DF %, DF ฿, nurse ฿/case,
                      therapist tiers ("maxqty:fee;…;inf:fee" per case, "s:fee" per session), slc_ref (S:<service id> or
                      P:<JO product code>, optional " xN" / " /N"), file_cost (Lumie's own P&L figure), cost_override, notes
  lumie_packages.csv  one row per package/promo: pkg_id, cat (ประเภทตามชีต), name, price, components "code*qty[+free] | …",
                      channel clinic|tiktok, othp %, note, source, apply Y/N
  public/margin_data.json   for the SLC JO costs behind slc_ref
Output: public/lumie.json = {services:[app-shaped records, company:'Lumie'], promos:[ready snapshots, id LUM-nnn]}.
The app merges the services into the simulator catalogue (dropdown 🏢 Lumie) and imports the promos into the history
tab once per browser (ids never seen before). Costs follow the app's CM formula exactly (see pure_cm) so the history
figure equals what the simulator shows when the promo is opened."""
import csv, json, os, re, sys, datetime

BASE = os.path.dirname(os.path.abspath(__file__))
OUT  = os.path.join(BASE, 'public', 'lumie.json')

# TikTok Shop fee rows (same keys/values as TT_DEF in index.html) + Interlab's cut — worst case, as in the "Worst" sheets
TT_ROWS = [
 dict(k='ship',  label='Shipping (Packaging)',           kind='baht', val=10,   qty=1, on=True,  note='ค่ากล่อง/แพ็กเกจจิ้ง ฿ ต่อออเดอร์ (ไฟล์ Lumie: worst 10 · base 4.18 · best 3)'),
 dict(k='mall',  label='Marketplace Commission (Mall)',  kind='pct',  val=13.9, on=True,  note='ค่าคอมมิชชั่นร้าน Mall (Non-Mall 10.7%)'),
 dict(k='aff',   label='Affiliate Commission',           kind='pct',  val=5.0,  on=True,  note='ส่วนแบ่ง affiliate — ติ๊กออกถ้าออเดอร์ไม่ได้มาจาก affiliate'),
 dict(k='otf',   label='Order Transaction Fee',          kind='pct',  val=3.2,  on=True,  note='ค่าธุรกรรมต่อออเดอร์'),
 dict(k='cgf',   label='Commerce Growth Fee',            kind='pct',  val=8.0,  cap=199, on=True, note='เพดาน ฿199 ต่อออเดอร์'),
 dict(k='lsp',   label='LIVE Specials (LSP)',            kind='pct',  val=4.3,  on=True,  note='เข้าร่วมดีลไลฟ์'),
 dict(k='flash', label='Brand Crazy Deals / Flash Sale', kind='pct',  val=3.2,  on=True,  note='แคมเปญ Flash Sale'),
 dict(k='payday',label='Payday / Double Digits',         kind='pct',  val=1.0,  on=True,  note='แคมเปญวันเงินเดือนออก'),
 dict(k='itl',   label='Interlab margin (ITL)',          kind='pct',  val=3.0,  on=True,  note='Lumie ขายผ่าน Interlab บน TikTok — ITL เก็บ margin 3% ของราคาขาย (ไฟล์ Tiktok Lumie 2.xlsx)'),
]

def num(v, d=None):
    try:
        v = str(v).strip().replace(',', '')
        return float(v) if v not in ('', 'None') else d
    except Exception: return d

def tiers_fee(spec, qty):
    """therapist ฿ per CASE for `qty` units: 'maxqty:fee;…;inf:fee' or 's:fee' (per session) or ''"""
    spec = (spec or '').strip()
    if not spec: return 0.0
    if spec.startswith('s:'): return num(spec[2:], 0)
    for part in spec.split(';'):
        mx, fee = part.split(':'); mx = mx.strip()
        if mx == 'inf' or qty <= num(mx, 1e18): return num(fee, 0)
    return 0.0

def resolve_cost(row, D):
    """cost per unit + where it came from"""
    ov = num(row.get('cost_override'))
    if ov is not None: return ov, 'override', 'กำหนดเอง (cost_override)', None
    ref = (row.get('slc_ref') or '').strip()
    fc  = num(row.get('file_cost'))
    if ref:
        m = re.match(r'^([SP]):(\S+)(?:\s+([x/])\s*([\d.]+))?$', ref)
        if not m: sys.exit(f'slc_ref ผิดรูปแบบ: {ref} ({row["code"]})')
        kind, key, op, k = m.groups(); base = None; nm = key
        if kind == 'S':
            s = next((x for x in D['services'] if x['service_id'] == key), None)
            if s and s.get('act_material_cost') is not None: base = s['act_material_cost']; nm = s['service_name']
        else:
            p = (D.get('products') or {}).get(key)
            if p and p.get('latest') is not None: base = p['latest']; nm = p.get('alias') or p.get('name') or key
        if base is not None:
            v = base * num(k, 1) if op == 'x' else (base / num(k, 1) if op == '/' else base)
            return round(v, 4), 'slc_jo', f'JO SLC: {nm} ({key}) ฿{base:,.2f}' + (f' {op}{k}' if op else ''), base
        note = f'slc_ref {key} ไม่มีต้นทุนใน margin_data.json → ใช้ไฟล์ Lumie'
        if fc is not None: return fc, 'lumie_file', note, None
        return 0.0, 'none', note + ' (ไม่มีตัวเลขในไฟล์ด้วย)', None
    if fc is not None: return fc, 'lumie_file', 'ไฟล์ Lumie P&L', None
    return 0.0, 'none', 'ไม่มีต้นทุน — ต้องกรอก', None

def load_csv(fn):
    with open(os.path.join(BASE, fn), encoding='utf-8-sig', newline='') as f: return list(csv.DictReader(f))

def build_services(cat, D):
    out = {}
    for r in cat:
        code = r['code'].strip()
        if not code: continue
        cost, src, srcnote, slc_cost = resolve_cost(r, D)
        price = num(r.get('price'), 0) or 0
        df = num(r.get('df_pct'), 0) or 0; dff = num(r.get('df_flat'), 0) or 0; nurse = num(r.get('nurse'), 0) or 0
        refp = num(r.get('ref_pct'), 0) or 0   # 2026-11-24: ค่าแนะนำ % (IV = DF ฿150 + ค่าแนะนำ 5 %) → the app's "ค่าแนะนำ+Comm %" bucket
        oth = 10.0
        dfb = df / 100 * price + dff
        ex = {}; exk = {}
        if nurse: ex['nurse'] = nurse; exk['nurse'] = 'flat'
        if refp: ex['ค่าแนะนำ'] = refp; exk['ค่าแนะนำ'] = 'pct'
        ex_amt = sum(v for k, v in ex.items() if exk[k] == 'flat') + sum(v / 100 * price for k, v in ex.items() if exk[k] == 'pct')
        cm = price - cost - dfb - ex_amt - oth / 100 * price
        fc = num(r.get('file_cost'))
        rec = dict(
            service_id=code, service_name=r['name'].strip(), category=r.get('group') or 'อื่นๆ', machine=r.get('machine') or 'Lumie',
            company='Lumie', lumie=dict(unit=r.get('unit') or '', slc_ref=r.get('slc_ref') or '', cost_src=src, cost_src_note=srcnote,
                                       slc_cost=slc_cost, file_cost=fc, cost_note=r.get('cost_note') or '', tx_tiers=r.get('therapist_tiers') or '',
                                       nurse_case=nurse, ref_pct=refp, provisional=(r.get('provisional') or 'N').upper() == 'Y', source=r.get('source') or ''),
            cost_tier='lumie' if cost > 0 else 'no_consumable', has_bom=cost > 0, has_price=price > 0,
            std_material_cost=cost, act_material_cost=cost, avg_material_cost=cost, jo_actual_cost=None, cost_coverage=1.0 if cost > 0 else 0.0,
            n_materials_costed=1 if cost > 0 else 0, n_materials_total=1,
            price=price, revenue=0, sessions=0, n_jo=0, n_branch=0, n_visits=0, n_cust=0,
            b_inventory=cost, b_df=round(dfb, 2), b_extra=round(ex_amt, 2), b_extra_detail=ex, b_others=round(oth / 100 * price, 2),
            b_cm=round(cm, 2), b_cm_pct=(cm / price if price else None),
            fee_source='Lumie:TX sheet', fee_verified=False, fee_df_pct=df, fee_df_flat=(dff or None), fee_df_net=False, fee_df_ref_price=None,
            fee_level='lumie', fee_note='DF ' + f'{df:g}%' + (f' + ฿{dff:g}/หน่วย' if dff else '') + (f' · ค่าแนะนำ {refp:g}%' if refp else '') + (f' · พยาบาล ฿{nurse:g}/เคส' if nurse else '')
                     + (' · ค่ามือ therapist ' + r['therapist_tiers'] + ' (ตัวจำลองคิดให้อัตโนมัติ)' if r.get('therapist_tiers') else '') + ' — ชีต TX ไฟล์ Lumie',
            fee_others_pct=oth, fee_extra_rates=ex, fee_extra_kind=exk, fee_df_opts=[], fee_df_pick=None, fee_df_why=None,
            cost_ratio=(cost / price if price else None), data_flag='ok',
            bom_detail=[dict(type='fixed', cost=cost, cost_avg=cost, desc=r['name'].strip(), qty=1.0, cond='lumie', codes=[])] if cost > 0 else [],
            unit_adj=None, bom_source='lumie_catalog.csv', bom_sheet='Lumie', bom_menu=None, bom_menu_src=None, bom_is_buffet=False,
            group=r.get('group') or 'อื่นๆ', subgroup=r.get('subgroup') or 'อื่นๆ', top_jos=None, years={}, price_stats=None, observed=None)
        out[code] = rec
    return out

def tt_fee(price):
    fee = 0.0; lines = []
    for r in TT_ROWS:
        if not r.get('on'): continue
        if r['kind'] == 'pct':
            raw = r['val'] / 100 * price; cap = r.get('cap')
            a = min(raw, cap) if cap is not None else raw
        else: a = r['val'] * r.get('qty', 1)
        fee += a; lines.append((r['label'], a))
    return fee, lines

def parse_components(spec):
    comps = []
    for part in spec.split('|'):
        part = part.strip()
        if not part: continue
        m = re.match(r'^([^\s*]+)\*([\d.]+)(?:\+([\d.]+))?$', part)
        if not m: sys.exit(f'components ผิดรูปแบบ: {part}')
        comps.append((m.group(1), num(m.group(2), 0), num(m.group(3), 0) or 0))
    return comps

def pure_cm(items, price, othp, tiktok):
    """same maths as renderSim(): allocation by PAID units × list price, DF on allocated revenue, flat fees × qty"""
    w = [(it['price'] if it['price'] > 0 else (it['uc'] if it['uc'] > 0 else 1)) * (it['qty'] - it['free']) for it in items]
    wt = sum(w) or 1
    mat = df = 0.0
    for it, wi in zip(items, w):
        alloc = price * wi / wt
        line = it['uc'] * it['qty']
        ldf = (it['feePct'] + it.get('comPct', 0)) / 100 * alloc + (it['feeBaht'] + it['nurse'] + it['therapist']) * it['qty']
        mat += line; df += ldf
    others = othp * price
    tfee, tlines = tt_fee(price) if tiktok else (0.0, [])
    cm = price - mat - df - others - tfee
    return dict(cost=round(mat, 2), df=round(df, 2), others=round(others, 2), ttFee=round(tfee, 2), cm=round(cm, 2), cmp=(cm / price if price else 0), ttLines=tlines)

def build_promos(pkgs, svc, when):
    out = []; problems = []
    for r in pkgs:
        if (r.get('apply') or 'Y').strip().upper() != 'Y': continue
        pid = r['pkg_id'].strip(); price = num(r.get('price'), 0) or 0; othp = (num(r.get('othp'), 10) or 0) / 100
        tiktok = (r.get('channel') or 'clinic').strip().lower() == 'tiktok'
        items = []
        for code, qty_paid, free in parse_components(r['components']):
            s = svc.get(code)
            if not s: problems.append(f'{pid}: ไม่พบรหัส {code} ในแคตตาล็อก'); continue
            qty = qty_paid + free; L = s['lumie']
            tx_case = tiers_fee(L['tx_tiers'], qty)
            items.append(dict(id=code, name=s['service_name'], qty=qty, free=free, visits=qty, uc=s['act_material_cost'], premium=0,
                              feePct=s['fee_df_pct'] or 0, comPct=L.get('ref_pct') or 0, feeBaht=s['fee_df_flat'] or 0,
                              nurse=round(L['nurse_case'] / qty, 4) if L['nurse_case'] else 0,
                              therapist=round(tx_case / qty, 4) if tx_case else 0,
                              dfNet=False, tfOpt=None, tfPick=None, dfPick=None, price=s['price']))
        if not items: problems.append(f'{pid}: ไม่มีรายการ'); continue
        c = pure_cm(items, price, othp, tiktok)
        target = 0.4
        rec = dict(id=pid, name=r['name'].strip(), company='Lumie', cat=r.get('cat') or '', price=price, cost=c['cost'], df=c['df'], others=c['others'],
                   ttFee=c['ttFee'], tt=dict(on=tiktok, pct=sum(x['val'] for x in TT_ROWS if x['kind'] == 'pct') / 100 if tiktok else 0,
                                             baht=sum(x['val'] * x.get('qty', 1) for x in TT_ROWS if x['kind'] == 'baht') if tiktok else 0,
                                             rows=[dict(x) for x in TT_ROWS] if tiktok else []),
                   cm=c['cm'], cmp=c['cmp'], othp=othp, basis='act', target=target, **{'pass': c['cmp'] >= target},
                   finPrice=None, finManual=False, items=items, prods=[], status='ร่าง', ver=1, created=when, updated=when,
                   note=(r.get('note') or ''), src='lumie_packages.csv', source=r.get('source') or '')
        out.append(rec)
    return out, problems

def main():
    D = json.load(open(os.path.join(BASE, 'public', 'margin_data.json'), encoding='utf-8'))
    cat = load_csv('lumie_catalog.csv'); pkgs = load_csv('lumie_packages.csv')
    svc = build_services(cat, D)
    when = datetime.datetime.now().isoformat(timespec='seconds')
    promos, problems = build_promos(pkgs, svc, when)
    for p in problems: print('⚠', p)
    cats = {}
    for p in promos: cats[p['cat']] = cats.get(p['cat'], 0) + 1
    out = dict(generated_at=when, company='Lumie', n_services=len(svc), n_promos=len(promos), cats=cats,
               services=list(svc.values()), promos=promos, tt_rows=TT_ROWS,
               notes=['ต้นทุน/หน่วย: JO SLC สำหรับวัสดุเดียวกัน (cost_src=slc_jo) · ไฟล์ Lumie เมื่อ SLC ไม่มี (lumie_file) · กำหนดเอง (override)',
                      'DF % / ค่ามือ therapist / พยาบาล จากชีต TX ของ Lumie · Others 10% (คลินิก) · 5% หรือตามไฟล์ (TikTok)',
                      'TikTok: ค่าธรรมเนียม worst case ตาม Fee Matrix + Interlab margin 3%'])
    json.dump(out, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    src = {}
    for s in svc.values(): src[s['lumie']['cost_src']] = src.get(s['lumie']['cost_src'], 0) + 1
    wcm = sum(p['cm'] for p in promos) / max(sum(p['price'] for p in promos), 1)
    print(f'lumie.json: {len(svc)} services (cost src {src}) · {len(promos)} promos · cats {cats} · CM ถ่วงน้ำหนัก {wcm*100:.1f}% · {os.path.getsize(OUT)//1024} KB')

if __name__ == '__main__': main()
