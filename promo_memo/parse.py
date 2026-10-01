# -*- coding: utf-8 -*-
"""Re-parse SLC-SAL-142/2569.
Two layout quirks: (1) a wrapped description sits on the line BEFORE its numbered line;
(2) row 16 on p.6 broke as  'PKxxxx (Promotion Price)' / '16 6 90.00'  (number, then the price
with a space inside it) — handled by PENDING below. 174 rows = what the owner counted."""
import json, re
import pdfplumber

P='/root/.claude/uploads/173a10b7-027e-53be-bde5-613c2405fa7d/b9b2b64a-SLC-SAL-142_2568______________________________________________________Q4_2.pdf'
ROW  = re.compile(r'^\s*(\d{1,3})\s+(PK[A-Z0-9]{2}\w{8,})\s+(.*)$')
BARE = re.compile(r'^\s*(PK[A-Z0-9]{2}\w{8,})\s+(.*)$')
NOPR = re.compile(r'^\s*(\d{1,3})\s+([\d,]+(?:\s[\d,]+)*\.\d{2})\s*$')
PRICE= re.compile(r'^(.*?)\s*([\d,]+\.\d{2})\s*$')
SKIP = re.compile(r'^(ล าดับ|ราคา|รหสั|\(บาท\)|หนา้|Page)')

rows=[]; pdf=pdfplumber.open(P); sect='SLC'
for pi,pg in enumerate(pdf.pages,1):
    buf=[]; pending=None
    for ln in (pg.extract_text() or '').split('\n'):
        ln=ln.rstrip()
        if 'ขยายอาย' in ln and 'S’RENE' in ln: sect="S'RENE"
        if pending:
            m2=NOPR.match(ln)
            if m2:
                rows.append(dict(page=pi,sect=sect,no=int(m2.group(1)),code=pending[0],
                                 name=pending[1],price=float(m2.group(2).replace(',','').replace(' ','')),
                                 wrapped=True))
                pending=None; buf=[]; continue
            pending=None
        m=ROW.match(ln)
        if not m:
            b=BARE.match(ln)
            if b:
                pending=(b.group(1),(' '.join(buf)+' '+b.group(2)).strip())
                continue
            t=ln.strip()
            if t and not SKIP.match(t): buf.append(t)
            else: buf=[]
            continue
        no,code,rest=int(m.group(1)),m.group(2),m.group(3).strip()
        pm=PRICE.match(rest)
        price=float(pm.group(2).replace(',','')) if pm else None
        tail=(pm.group(1) if pm else rest).strip()
        name=(' '.join(buf)+' '+tail).strip() if buf else tail
        rows.append(dict(page=pi,sect=sect,no=no,code=code,name=name,price=price,wrapped=bool(buf)))
        buf=[]

print('rows',len(rows),'| no price',[r['no'] for r in rows if r['price'] is None])
from collections import Counter
print(Counter(r['sect'] for r in rows))
print(Counter(r['code'] for r in rows).most_common(2))
json.dump(rows,open('pkg2.json','w'),ensure_ascii=False,indent=0)
