# -*- coding: utf-8 -*-
"""Quantity-aware matcher: promo package (code + name + price) -> Revones service(s) + qty."""
import json, re, unicodedata

MARKS=set('ัิีึืฺุู็่้๊๋์ํ๎')
def norm(s):
    """PDF renders Thai with re-ordered / spaced combining marks ('ครงั้'), so drop every mark."""
    s=unicodedata.normalize('NFC',str(s or '')).lower()
    s=s.replace('®','').replace('’',"'").replace('​','')
    s=''.join(ch for ch in s if ch not in MARKS)
    return re.sub(r'[^0-9a-z฀-๿]+','',s)

# ---- quantity units, grouped into families that mean the same thing ----
UNITS=[('shot',r'shots?'),('shot',r'ช็อต'),
       ('bottle',r'ขวด'),('bottle',r'bottles?'),('bottle',r'vials?'),
       ('cc',r'c\.?c\.?'),('cc',r'ml'),
       ('unit',r'units?'),('unit',r'ยูนิต'),
       ('dose',r'doses?'),('dose',r'โดส'),
       ('time',r'times?'),('time',r'ครง'),('time',r'ครั้ง'),('time',r'session'),
       ('tip',r'หว'),('tip',r'หัว'),('tip',r'tips?'),
       ('block',r'blocks?'),('block',r'บลอค'),
       ('area',r'บรเวณ'),('area',r'จด'),
       ('clip',r'หนบ'),
       ('box',r'กลอง'),('box',r'boxes?'),
       ('pen',r'ดาม'),('pen',r'pens?'),
       ('mg',r'mg'),
       ('pcs',r'pcs?'),('pcs',r'ชน'),
       ('sheet',r'แผน'),
       ('graft',r'grafts?'),('graft',r'กราฟ'),
       ('shot',r'lines?'),            # Revones spells Ulthera Prime shots as 'line'
       ('time',r'เขม'),('time',r'เข็ม'),   # 'Vitamin D3 จำนวน 6 เข็ม'
       ('unit',r'u'),                 # 'เหมา 250u'
       ('mode',r'modes?'),
       ('area',r'areas?'),
       ('clip',r'cycles?'),
       ('block',r'บลอก'),
       ]
QRE=re.compile(r'(\d[\d,]*(?:\.\d+)?)\s*('+'|'.join(p for _,p in UNITS)+r')(?![a-z฀-๿])',re.I)
FAM={}
for fam,pat in UNITS: FAM[pat]=fam
_PATS=[(re.compile(r'^'+p+r'$',re.I),f) for f,p in UNITS]
def fam_of(u):
    u=u.strip().lower()
    for rx,f in _PATS:
        if rx.match(u): return f
    return u

def parse_qty(name):
    """Return (qty, family, name_without_that_token) for the LAST quantity token in the name."""
    n=norm_sp(name)
    ms=list(QRE.finditer(n))
    if not ms: return None,None,n
    m=ms[-1]
    q=float(m.group(1).replace(',',''))
    return q, fam_of(m.group(2)), (n[:m.start()]+' '+n[m.end():])

def norm_sp(s):
    """light normalise that KEEPS spaces/digits so the qty regex can work"""
    s=unicodedata.normalize('NFC',str(s or ''))
    s=s.replace('®','').replace('’',"'")
    s=''.join(ch for ch in s if ch not in MARKS)
    return re.sub(r'\s+',' ',s).strip()

# ---- promo wrappers to strip from a package name ----
PREFIX=re.compile(r'^\s*(โปรลบ|โปรโมชน|โปร|pro\s*content\s*:|pro\s*:|pro\b|program\s+[^:]{0,40}:|set\s*:|promotion\s*:)\s*[:：]?\s*',re.I)
SUFFIX=re.compile(r'\s*\((promotion price|promotion|special price|promo|ราคาพเศษ|new)\)\s*$',re.I)
# a "free / plus" tail introduces a SECOND service
# a delimiter both SPLITS the description and says whether what follows is PAID (+ / และ) or FREE
# NOT 'และ' on its own: the PDF's broken marks turn 'หน้าและคอ' into 'หนา้ และคอ', which would
# split one service name in two (Sylfirm 'หน้าและคอ' matched Morpheus8 'คอ').
SPLIT=re.compile(r'\s*(\+|และรบฟร|รบฟร|แถม|free|ฟร)\s*',re.I)
FREEDELIM=set('และรบฟร รบฟร แถม free ฟร'.split())

PERUNIT=re.compile(r'(shot|ครง|ครั้ง|cc|unit|ขวด|time)\s*ละ|ตอ\s*(shot|ครง|cc|unit)',re.I)

def components(pkg_name):
    """Split a package description into its component services.
    Returns [(text, is_free)]  — the first is the paid core, the rest are 'ฟรี/แถม/+' add-ons."""
    s=norm_sp(pkg_name)
    s=SUFFIX.sub('',s)
    s=PREFIX.sub('',s).strip()
    s=SUFFIX.sub('',s).strip()
    parts=[p.strip() for p in SPLIT.split(s) if p and p.strip()]
    if not parts: return [(s,False)]
    return [(parts[0],False)]+[(p,True) for p in parts[1:]]

def pkg_units(pkg_name):
    """-> [{'text','free','qty','fam','base'}]"""
    out=[]
    for txt,free in components(pkg_name):
        q,f,base=parse_qty(txt)
        if PERUNIT.search(txt):          # "ตั้งแต่ 1,000 Shot ขึ้นไป Shot ละ 45" = price PER shot
            q,base=1.0,QRE.sub(' ',txt)
        if q is None: q,f=1.0,None
        base=re.sub(r'\((promotion price|promotion|special price|promo)\)','',base,flags=re.I)
        base=re.sub(r'[\(\)]',' ',base)
        out.append(dict(text=txt,free=free,qty=q,fam=f,base=norm(base),base_raw=norm_sp(base)))
    return out

def svc_index(services):
    """service -> its own unit qty + base name (both halves of 'thai / english')."""
    idx={}
    for s in services:
        nm=s.get('service_name') or ''
        halves=[h for h in re.split(r'\s+/\s+',nm) if h.strip()] or [nm]
        keys=[]
        for h in halves:
            q,f,base=parse_qty(h)
            base=re.sub(r'[\(\)]',' ',base)
            keys.append((norm(base), q if q else 1.0, f))
        idx[s['service_id']]=dict(svc=s,keys=keys,name=nm)
    return idx
