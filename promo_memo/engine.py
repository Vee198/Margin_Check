# -*- coding: utf-8 -*-
"""SLC-SAL-142/2569 → Contribution Margin per promo package.

The memo gives ONLY package code + description + price. PKHQ/PKWN/PKCN codes exist in no file we hold
(0/174 against Revones ContractID / ownerContractID, 0 against the BOM 'Bom Package' sheet), so the link
to a costed service has to be rebuilt from the DESCRIPTION. Two things must be recovered:
  1. WHICH service   — brand//procedure tokens, Thai marks dropped (the PDF re-orders them: 'ครงั้')
  2. HOW MANY UNITS  — a package is 'base service × N', and N is in the text ('3,000 shots', '4 ขวด').
     The service's OWN name also carries a quantity, and that quantity is sometimes the sale unit
     (Volnewmer '1 Shot ละ' = per shot) and sometimes a whole session ('Thermage FLX Facial 900 shot'
     = one tip, ฿51,759). Name alone cannot tell them apart, so every candidate is PRICE-CHECKED:
     implied price per unit (pkg price ÷ units) must land in a sane band around the service's own
     realized price. That is what separates 3,000 × ฿8.19 from 3.33 × ฿18,985.
Every figure written out carries the service id, the unit arithmetic and the confidence reason.
"""
import json, re, sys, unicodedata

BASE='/tmp/claude-0/-home-claude/173a10b7-027e-53be-bde5-613c2405fa7d/scratchpad/pk'
sys.path.insert(0,BASE)
from match import norm, norm_sp, parse_qty, QRE, fam_of, PREFIX, SUFFIX, SPLIT, PERUNIT

D=json.load(open('/home/claude/bom_cogs_app/public/margin_data.json',encoding='utf-8'))
SVC=D['services']
BY={s['service_id']:s for s in SVC}

# ---------- tokenisation ----------
UNITWORDS=set('shot shots ครง ครั้ง time times session sessions ขวด bottle bottles vial vials cc ml unit units '
              'dose doses หว หัว tip tips block blocks บรเวณ จด หนบ กลอง box pcs pc ชน แผน mins min mg เขม '
              'ดาม pen pens โดส ยนต'.split())
NOISE=set('''โปร โปรลบ pro promotion promo special price ราคาพเศษ set program new free ฟร แถม รบฟร และ and
            the of for with x และรบฟร content ตงแต ขนไป ละ ตอ กบ ทาน โปรโมชน'''.split())
TOKRE=re.compile(r'[a-z]+[0-9]+|[a-z]+|[0-9][0-9,\.]*|[\u0e00-\u0e7f]+')
ALNUM=re.compile(r'^([a-z]+)([0-9]+)$')
THAI=re.compile(r'[\u0e00-\u0e7f]')
def _join_thai(s):
    """The PDF breaks Thai words apart around their combining marks ('ผวิ ซปุ ตาร' = ผิวซุปตาร์),
    so a space between two Thai characters carries no information here — glue them back."""
    return re.sub(r'(?<=[\u0e00-\u0e7f])\s+(?=[\u0e00-\u0e7f])','',s)

def toks(s):
    s=norm_sp(s).lower().replace('®','').replace("'",'')
    s=_join_thai(s)
    out=[]
    for t in TOKRE.findall(s):
        t=t.strip('.,')
        if not t or t[0].isdigit(): continue
        t=norm(t)
        if not t or t in UNITWORDS or t in NOISE: continue
        out.append(t)
        m=ALNUM.match(t)      # 'ultracol200' -> also 'ultracol', so the brand still matches
        if m and m.group(1) not in UNITWORDS and m.group(1) not in NOISE: out.append(m.group(1))
    return out

def sig(tokens):
    """significant tokens = the ones that identify the procedure"""
    return [t for t in tokens if len(t)>=2]

# ---------- service index ----------
def svc_qtys(name):
    """every (qty, family) token in a service name"""
    n=norm_sp(name)
    return [(float(m.group(1).replace(',','')), fam_of(m.group(2))) for m in QRE.finditer(n)]

SIDX=[]
for s in SVC:
    nm=s.get('service_name') or ''
    halves=[h for h in re.split(r'\s+/\s+',nm) if h.strip()] or [nm]
    # the two halves are Thai / English of the SAME thing — one token bag
    tk=set()
    for h in halves: tk|=set(sig(toks(h)))
    SIDX.append(dict(sid=s['service_id'], s=s, name=nm, tk=tk,
                     q=svc_qtys(halves[0]) or svc_qtys(nm),
                     rev=float(s.get('revenue') or 0),
                     cost=s.get('act_material_cost'),
                     price=float(s.get('price') or 0)))

# ---------- fee resolution (mirror of apply_fees / feeDefaults) ----------
def fees(s):
    df=float(s.get('fee_df_pct') or 0)
    flat=float(s.get('fee_df_flat') or 0)
    R=s.get('fee_extra_rates') or {}; K=s.get('fee_extra_kind') or {}
    com=sum(v for k,v in R.items() if K.get(k)=='pct')
    xflat=sum(v for k,v in R.items() if K.get(k)!='pct')
    oth=float(s.get('fee_others_pct') if s.get('fee_others_pct') is not None else 10.0)
    src=s.get('fee_source') or 'default'
    if not s.get('fee_df_pct') and not com and src in (None,'','default'):
        df=12.0; src='default 12%'
    return dict(df=df, com=com, flat=flat+xflat, oth=oth, dfnet=bool(s.get('fee_df_net')), src=src,
                lvl=s.get('fee_level') or '')

# ---------- token rarity (a brand word is worth far more than 'facial') ----------
from collections import Counter
DF_=Counter()
for r in SIDX: DF_.update(r['tk'])
N=len(SIDX)
import math
def idf(t): return math.log(1+N/(1+DF_.get(t,0)))

ALIAS=[(re.compile(r'\bup\s*shot\s+ulthera\s*(?:prime)?',re.I),'ultera prime'),
       (re.compile(r'\bulthera(?:py)?\s*prime\b',re.I),'ultera prime'),
       (re.compile(r'\bulthera\s*spt\b',re.I),'ulthera shot'),
       (re.compile(r'\bultherapy\b',re.I),'ulthera shot'),
       (re.compile(r'(?<![a-z])spt(?![a-z])',re.I),'ulthera shot'),
       (re.compile(r'\bpp\s+laser\b',re.I),'pico plus laser'),
       (re.compile(r'\bmorpheus\s*8\b',re.I),'morpheus 8'),
       (re.compile(r'\bvenus\s*slc\b',re.I),'venus'),
       (re.compile(r'™|\u2122',0),' '),
       ]
LEADIN=re.compile(r'^[^:]{0,45}:\s*')
def clean(text):
    t=norm_sp(text)
    for rx,rep in ALIAS: t=rx.sub(rep,t)
    t2=LEADIN.sub('',t)                       # 'SLC x Allergan : HArmonyCa 2 Doses'
    if sig(toks(t2)): t=t2
    return t.strip()

def candidates(text, topn=12):
    text=clean(text)
    P=sig(toks(text))
    if not P: return []
    Ps=set(P); wP=sum(idf(t) for t in Ps) or 1
    top=max((idf(t) for t in Ps), default=0)
    out=[]
    for r in SIDX:
        inter=Ps & r['tk']
        if not inter: continue
        wI=sum(idf(t) for t in inter)
        cov=wI/wP                                   # how much of the package text is explained
        wT=sum(idf(t) for t in r['tk']) or 1
        prec=wI/wT                                  # how much of the service name is explained
        # a match must share at least one DISTINCTIVE word (a brand), never just 'facial'/'ทั่วหน้า'
        anchor=max(idf(t) for t in inter)
        if anchor < min(top*0.55, 4.2): continue
        if cov<0.30: continue
        out.append((cov*0.72+prec*0.28, cov, prec, r))
    out.sort(key=lambda x:(-x[0], -x[3]['rev']))
    return out[:topn]

def unit_options(pq, sq):
    """pq / sq = [(qty,family)] of package component and service. -> [(units, why)]"""
    opts=[]
    for q,f in pq:
        hit=[qs for qs,fs in sq if fs==f and qs]
        if hit:
            qs=hit[0]
            opts.append((q/qs, '%g %s ÷ %g %s ในชื่อบริการ'%(q,f,qs,f)))
        else:
            opts.append((q, '%g %s (ชื่อบริการไม่ระบุหน่วยนี้ → 1 หน่วย = 1 %s)'%(q,f,f)))
    opts.append((1.0,'1 หน่วย'))
    opts=[(u,w,i<len(pq)) for i,(u,w) in enumerate(opts)]   # flag: came from a real qty token
    seen={}
    for u,w,fromtok in opts:
        if u<=0: continue
        k=round(u,6)
        if k not in seen: seen[k]=(w,fromtok)
    return [(k,v[0],v[1]) for k,v in seen.items()]

def price_score(implied, svc_price):
    """a promo sells at a DISCOUNT to the realized price; implied/realized should sit near 0.5–1.1."""
    if not svc_price or svc_price<=0: return 0.35,'ไม่มีราคาขายจริงให้เทียบ'
    r=implied/svc_price
    if   0.55<=r<=1.25: sc=1.0
    elif 0.35<=r<0.55 or 1.25<r<=1.8: sc=0.7
    elif 0.15<=r<0.35 or 1.8<r<=3.0:  sc=0.35
    else: sc=0.0
    return sc, 'ราคาต่อหน่วย ฿%s เทียบราคาขายจริง ฿%s = %.2f เท่า'%(f'{implied:,.2f}',f'{svc_price:,.2f}',r)

from match import FREEDELIM
def comp_split(pkg_name):
    s=norm_sp(pkg_name); s=SUFFIX.sub('',s); s=PREFIX.sub('',s).strip(); s=SUFFIX.sub('',s).strip()
    toksplit=SPLIT.split(s)                       # [text, delim, text, delim, text ...]
    out=[]; free=False
    for i,piece in enumerate(toksplit):
        if i%2==1:
            free = norm(piece) in {norm(x) for x in FREEDELIM}
            continue
        piece=piece.strip()
        if piece: out.append((piece, free if i else False))
    if not out: out=[(s,False)]
    # 'Thermiva 4 times free 1 time' — a free tail with no name of its own repeats the core
    fixed=[]
    for i,(t,fr) in enumerate(out):
        if fr and not sig(toks(t)):
            t=re.sub(QRE,'',out[0][0]).strip()+' '+t
        fixed.append((t,fr))
    return fixed

def pick(text, price_hint):
    """-> best (service, units, score, why) for one component"""
    cands=candidates(text)
    if not cands: return None
    pq=[(float(m.group(1).replace(',','')), fam_of(m.group(2))) for m in QRE.finditer(norm_sp(text))]
    if PERUNIT.search(norm_sp(text)): pq=[(1.0,'shot' if 'shot' in norm_sp(text).lower() else (pq[0][1] if pq else 'time'))]
    best=None
    for nsc,cov,prec,r in cands:
        for u,why,fromtok in unit_options(pq, r['q']):
            implied=(price_hint/u) if (price_hint and u) else 0
            psc,pwhy=price_score(implied, r['price'])
            # a live service (real 2026 revenue) beats a dead legacy code with the same name
            live=1.0 if r['rev']>0 else 0.55
            has=1.0 if (r['cost'] or 0)>0 else 0.45
            # 'Thermage FLX Facial 300 shots' must land on the 300-shot code, not the 900-shot one:
            # an EXACT (qty, unit) match between package and service name is strong evidence.
            exact=0.75 if any(abs(q-qs)<1e-9 and f==fs for q,f in pq for qs,fs in r['q']) else 0.0
            # '2 Doses' in the text beats a price-implied '1 Dose': the number the memo WROTE is evidence,
            # the price is only a tie-breaker (a promo is discounted by an unknown amount).
            qb=0.55 if fromtok else 0.0
            tot=nsc*2.0 + psc*1.6 + live*0.7 + has*0.5 + exact + qb
            if best is None or tot>best[0]:
                best=(tot,r,u,nsc,psc,why,pwhy,cov)
    return best
