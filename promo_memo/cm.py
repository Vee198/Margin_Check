# -*- coding: utf-8 -*-
"""Contribution Margin per promo package — SLC-SAL-142/2569."""
import json, re, sys, csv
sys.path.insert(0,'/tmp/claude-0/-home-claude/173a10b7-027e-53be-bde5-613c2405fa7d/scratchpad/pk')
import engine as E
from match import norm, norm_sp, QRE, fam_of

D=E.D; BY=E.BY; PROD=D['products']

# ---------- curated corrections (each one checked against the catalogue by hand) ----------
# key = (section, no)  ->  list of (service_id|product_code, units, is_free)   or 'ASK'
FIX={
 ('SLC',20): [('NST170201',500,False),('NS008030101',1,True)],
 ('SLC',21): [('NST170201',300,False),('NRJ120401',1,True)],
 ('SLC',27): [('NS001010401',2,False),('NS004010601',5,True)],
 ('SLC',34): [('NS001010132',300,False),('NRJ120401',1,True)],
 ('SLC',37): 'ASK', ('SLC',68):'ASK', ('SLC',69):'ASK', ('SLC',70):'ASK', ('SLC',71):'ASK',
 ('SLC',72): 'ASK', ('SLC',73):'ASK',
 ('SLC',50): [('NS004010605',1,False)],
 ('SLC',51): [('NS004010601',20,False),('NS004010601',10,True)],
 ('SLC',52): [('NS004010601',10,False),('NS004010601',4,True)],
 ('SLC',76): [('NIJ230101',2,False),('NS001011101',400,True)],
 ('SLC',78): [('NRJ120401',1,False)],
 ('SLC',94): [('NST200102',3,False)],
 ('SLC',102):[('NST200102',1,False)],
 ('SLC',107):[('NBR040101',10,False),('NS004010601',4,False)],
 ('SLC',117):[('NS008030101',1,False)],
 ('SLC',120):[('NST120301',4,False)],
 ('SLC',32): [('NIJ240101',2,False),('NIJ020118',1,False)],
 ('SLC',33): [('NIJ120103',2,False),('NIJ030103',1,True)],
 ('SLC',35): [('NS001010101',280,False),('NIJ011601',100,False)],
 ('SLC',99): [('NST120101',4,False),('NST120105',4,False)],
 ('SLC',108):'ASK', ('SLC',109):'ASK',
 ('SLC',115):[('NS001010904',1,False)],
 ('SLC',123):[('NS005010104',250,False)],
 ('SLC',124):[('NS005010105',500,False)],
 ('SLC',130):[('NIJ030103',1,False)],
 ("S'RENE",8):'ASK', ("S'RENE",21):'ASK', ("S'RENE",25):'ASK',
 ("S'RENE",9): [('WWM0402003',1,False),('MEF0110002',1,True)],
 ("S'RENE",10):[('WWM0402002',1,False),('MEF0110002',1,True)],
 ("S'RENE",11):[('WWM0402001',1,False),('MEF0110002',1,True)],
 ("S'RENE",12):[('WWM0402004',1,False),('MEF0110002',1,True)],
 ("S'RENE",26):[('WLW0504001',5,False),('WLW0504001',1,True)],
 ("S'RENE",27):[('WLW0504001',1,False)],
}
for n in range(81,91):
    FIX[('SLC',n)]=[('NRJ120401',1,False)]
FREEPROD={81:'FGC-00-S01085-00',82:None,83:None,84:'FGC-00-S01004-00',85:'FGC-00-S01086-00',
          86:'FGC-00-S01078-00',87:'FGC-00-S01005-00',88:'FGC-00-S01002-01',
          89:'FGC-00-S01082-00',90:'FGC-00-B05003-00'}
for n,code in FREEPROD.items():
    if code: FIX[('SLC',n)].append((code,2,True))

def fee_of(sid):
    s=BY.get(sid)
    return E.fees(s) if s else dict(df=12.0,com=0,flat=0,oth=10.0,dfnet=False,src='default',lvl='')

def cost_of(key, units):
    if key in BY:
        s=BY[key]; c=s.get('act_material_cost')
        return (float(c or 0)*units, c is not None and c>0, s.get('service_name') or '', s)
    p=PROD.get(key)
    if p: return (float(p.get('latest') or p.get('avg') or 0)*units, True, p.get('name') or key, None)
    return (0.0, False, key, None)

def price_of(key):
    if key in BY: return float(BY[key].get('price') or 0)
    p=PROD.get(key)
    return float(p.get('latest') or 0)*1.15 if p else 0.0

def compute(rows_in):
    out=[]
    for r in rows_in:
        k=(r['sect'],r['no']); P=float(r['price'])
        fix=FIX.get(k)
        comps=[]; why=[]; conf='ok'
        if fix=='ASK':
            out.append(dict(r, status='ASK', comps=[], note='แพ็กเกจรวมหลายบริการ (Set/Program) — ไม่มีรายการองค์ประกอบในบันทึก'))
            continue
        if fix:
            for key,u,free in fix: comps.append(dict(key=key,u=float(u),free=free,src='ยืนยันด้วยมือ'))
            why.append('จับคู่ด้วยมือจาก catalogue')
        else:
            cs=E.comp_split(r['name']); npaid=max(1,sum(1 for _,f in cs if not f))
            for txt,free in cs:
                # price hint: a free add-on is worth a fraction of the ticket, a second PAID component
                # roughly its share of it — the hint only steers the unit choice, never the maths.
                b=E.pick(txt, P*(0.3 if free else 1.0/npaid))
                if not b:
                    comps.append(dict(key=None,u=1.0,free=free,src='ไม่พบ',txt=txt)); continue
                comps.append(dict(key=b[1]['sid'],u=float(b[2]),free=free,src='auto',
                                  namescore=b[3],pricescore=b[4],why=b[5],pwhy=b[6],cov=b[7]))
        # --- allocation weights: PAID units at realized price (the app's rule) ---
        wts=[]
        for c in comps:
            w=0.0 if (c['free'] or not c['key']) else c['u']*price_of(c['key'])
            wts.append(w)
        tw=sum(wts)
        if tw<=0:
            wts=[(0.0 if c['free'] else 1.0) for c in comps]; tw=sum(wts) or 1.0
        mat=0.0; dfc=0.0; comc=0.0; lines=[]; anycost=False; allcost=True
        for c,w in zip(comps,wts):
            alloc=P*w/tw
            m,hasc,nm,s=cost_of(c['key'],c['u']) if c['key'] else (0.0,False,c.get('txt',''),None)
            anycost|=hasc; allcost&=hasc
            f=fee_of(c['key']) if c['key'] in BY else dict(df=0,com=0,flat=0,oth=10.0,dfnet=False,src='product',lvl='')
            if c['key'] in PROD and c['key'] not in BY:
                f=dict(df=0,com=0,flat=0,oth=10.0,dfnet=False,src='ของแถม (ไม่มี DF)',lvl='')
            base=max(alloc-m,0) if f['dfnet'] else alloc
            d=f['df']/100*base + f['flat']*c['u']
            cm_=f['com']/100*alloc
            mat+=m; dfc+=d; comc+=cm_
            lines.append(dict(key=c['key'],name=nm,units=c['u'],free=c['free'],alloc=alloc,mat=m,
                              df=d,com=cm_,df_pct=f['df'],com_pct=f['com'],flat=f['flat'],
                              oth_pct=f['oth'],src=f['src'],hascost=hasc,how=c.get('why') or c.get('src'),
                              pwhy=c.get('pwhy',''),cov=c.get('cov')))
        core=next((l for l in lines if not l['free'] and l['key']),lines[0] if lines else None)
        oth_pct=core['oth_pct'] if core else 10.0
        oth=oth_pct/100*P
        cm=P-mat-dfc-comc-oth
        # A ฿-per-unit fee that the Q2 model almost certainly meant PER CASE (Hutox tx ฿80 × 50 units =
        # ฿4,000 on a ฿3,500 package; same shape as the ฉีดสิว จุดละ TF ฿40 the owner already caught).
        flatload=sum(l['flat']*l['units'] for l in lines)
        flat_once=sum(l['flat'] for l in lines)
        flatrisk = flatload>0.15*P and flatload>flat_once*1.5
        cm_alt = cm + (flatload-flat_once) if flatrisk else None
        # ---- confidence ----
        corecost = bool(core and core['hascost'])
        if not any(l['key'] for l in lines): conf='ASK'
        elif not corecost: conf='no_cost'
        elif fix: conf='verified'
        else:
            ns=min([c.get('namescore',1) for c in comps if c['key']] or [0])
            ps=min([c.get('pricescore',1) for c in comps if not c['free'] and c['key']] or [0])
            conf='high' if (ns>=0.8 and ps>=0.99) else ('med' if (ns>=0.6 and ps>=0.6) else 'low')
            if not allcost: conf='partial_cost' if conf in ('high','med') else conf
        out.append(dict(r, status=conf, lines=lines, mat=mat, df=dfc, com=comc, oth=oth, oth_pct=oth_pct,
                        cm=cm, cm_pct=(cm/P if P else 0), flatrisk=flatrisk,
                        cm_alt=cm_alt, cm_alt_pct=(cm_alt/P if (cm_alt is not None and P) else None), note=''))
    return out

if __name__=='__main__':
    R=json.load(open('/tmp/claude-0/-home-claude/173a10b7-027e-53be-bde5-613c2405fa7d/scratchpad/pk/pkg2.json'))
    res=compute(R)
    json.dump(res,open('/tmp/claude-0/-home-claude/173a10b7-027e-53be-bde5-613c2405fa7d/scratchpad/pk/cm.json','w'),ensure_ascii=False)
    from collections import Counter
    print(Counter(x['status'] for x in res))
