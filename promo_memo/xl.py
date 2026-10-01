# -*- coding: utf-8 -*-
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE='/tmp/claude-0/-home-claude/173a10b7-027e-53be-bde5-613c2405fa7d/scratchpad/pk'
res=json.load(open(os.path.join(BASE,'cm.json'),encoding='utf-8'))
D=json.load(open('/home/claude/bom_cogs_app/public/margin_data.json',encoding='utf-8'))
BY={s['service_id']:s for s in D['services']}

TEAL='FF28A8C8'; HDR=PatternFill('solid',fgColor=TEAL); ZEB=PatternFill('solid',fgColor='FFF3FAFC')
WARN=PatternFill('solid',fgColor='FFFFF3CD'); BAD=PatternFill('solid',fgColor='FFFCE8E8')
GOOD=PatternFill('solid',fgColor='FFEAF7EF')
F='Arial'
hf=Font(name=F,bold=True,color='FFFFFFFF',size=10)
nf=Font(name=F,size=10); bf=Font(name=F,bold=True,size=10)
thin=Side(style='thin',color='FFD9E6EA'); BRD=Border(bottom=thin)
M='#,##0;(#,##0);-'; P='0.0%;(0.0%);-'

LABEL={'verified':'ยืนยันด้วยมือ','high':'มั่นใจสูง','med':'มั่นใจปานกลาง','low':'ต้องตรวจ',
       'partial_cost':'ต้นทุนบางส่วน','no_cost':'บริการนี้ไม่มีต้นทุนวัสดุ','ASK':'ต้องขอข้อมูลเพิ่ม'}
ORDER={'verified':0,'high':1,'med':2,'partial_cost':3,'low':4,'no_cost':5,'ASK':6}

wb=Workbook(); wb.remove(wb.active)

def head(ws,cols,widths,row=1):
    for i,(c,w) in enumerate(zip(cols,widths),1):
        cell=ws.cell(row=row,column=i,value=c); cell.font=hf; cell.fill=HDR
        cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes=ws.cell(row=row+1,column=1)
    ws.row_dimensions[row].height=30

# ================= sheet 2 : the table =================
ws=wb.create_sheet('CM รายแพ็กเกจ')
cols=['ลำดับ','กลุ่ม','รหัสแพ็กเกจ','รายละเอียด (ตามบันทึก)','ราคาขาย ฿','บริการที่จับคู่ได้',
      'จำนวนหน่วย','ต้นทุนวัสดุ ฿','DF ฿','ค่าแนะนำ/Comm ฿','Others ฿','CM ฿','CM %','ความมั่นใจ','หมายเหตุ / ที่มา']
head(ws,cols,[7,8,20,46,12,34,11,13,11,13,11,13,9,19,52])
r=2
res_sorted=sorted(res,key=lambda x:(0 if x['sect']=='SLC' else 1,x['no']))
for x in res_sorted:
    svc=' + '.join(('ฟรี: ' if l['free'] else '')+(l['key'] or '?')+' '+(l['name'] or '')[:30] for l in x.get('lines',[])) or '—'
    units=' + '.join('%g'%l['units'] for l in x.get('lines',[])) or ''
    note=''
    if x['status']=='ASK':
        note=x.get('note') or 'ไม่มีรายการองค์ประกอบในบันทึก'
    else:
        note=' · '.join(filter(None,[(l.get('how') or '') for l in x['lines']]))[:200]
        if x.get('flatrisk'):
            note+=' ⚠ ค่ามือ/TF คิดเป็น ฿ต่อหน่วย ถ้าคิดครั้งเดียวต่อเคส CM = %.1f%%'%(x['cm_alt_pct']*100)
        if x['status']=='no_cost': note+=' ⚠ บริการนี้ยังไม่มีต้นทุนวัสดุในระบบ (เครื่องที่ไม่มี consumable/ยังไม่มี BOM) — CM สูงเกินจริง'
    vals=[x['no'],x['sect'],x['code'],x['name'],x['price'],svc,units,
          x.get('mat'),x.get('df'),x.get('com'),x.get('oth'),None,None,LABEL[x['status']],note]
    for i,v in enumerate(vals,1):
        c=ws.cell(row=r,column=i,value=v); c.font=nf; c.border=BRD
        if i in (8,9,10,11,12,5): c.number_format=M
        if i==13: c.number_format=P
        if i in (4,6,15): c.alignment=Alignment(wrap_text=True,vertical='top')
    if x['status']!='ASK':
        ws.cell(row=r,column=12).value='=E%d-H%d-I%d-J%d-K%d'%(r,r,r,r,r)
        ws.cell(row=r,column=13).value='=IF(E%d=0,"",L%d/E%d)'%(r,r,r)
        ws.cell(row=r,column=12).font=bf; ws.cell(row=r,column=13).font=bf
        ws.cell(row=r,column=12).number_format=M; ws.cell(row=r,column=13).number_format=P
    fill={'ASK':BAD,'no_cost':WARN,'low':WARN,'verified':GOOD,'high':GOOD}.get(x['status'])
    if fill: ws.cell(row=r,column=14).fill=fill
    ws.cell(row=r,column=14).font=nf
    r+=1
last=r-1
ws.auto_filter.ref='A1:O%d'%last
ws.cell(row=r+1,column=4,value='รวมทั้งหมด (เฉพาะรายการที่คำนวณได้)').font=bf
for col,f in ((5,'E'),(8,'H'),(9,'I'),(10,'J'),(11,'K'),(12,'L')):
    c=ws.cell(row=r+1,column=col,value='=SUM(%s2:%s%d)'%(f,f,last)); c.font=bf; c.number_format=M
c=ws.cell(row=r+1,column=13,value='=IF(E%d=0,"",L%d/E%d)'%(r+1,r+1,r+1)); c.font=bf; c.number_format=P

# ================= sheet 3 : components =================
ws3=wb.create_sheet('องค์ประกอบ (ที่มาทุกบรรทัด)')
c3=['ลำดับ','กลุ่ม','รหัสแพ็กเกจ','แพ็กเกจ','บรรทัด','รหัสบริการ/สินค้า','ชื่อในระบบ Revones','จำนวนหน่วย',
    'ต้นทุน/หน่วย ฿','ต้นทุนรวม ฿','รายได้ปันส่วน ฿','DF %','DF ฿','แนะนำ/Comm %','แนะนำ/Comm ฿',
    'ที่มาของ DF','วิธีคิดจำนวนหน่วย','ตรวจราคา']
head(ws3,c3,[7,8,20,40,9,16,40,11,13,13,14,8,11,12,13,26,40,44])
r=2
for x in res_sorted:
    for l in x.get('lines',[]):
        s=BY.get(l['key'] or '')
        unitc=(s.get('act_material_cost') if s else None)
        vals=[x['no'],x['sect'],x['code'],x['name'],'ฟรี' if l['free'] else 'ขาย',l['key'],l['name'],l['units'],
              unitc if unitc is not None else (l['mat']/l['units'] if l['units'] else 0),
              l['mat'],l['alloc'],(l['df_pct'] or 0)/100,l['df'],(l['com_pct'] or 0)/100,l['com'],
              l['src'],l.get('how') or '',l.get('pwhy') or '']
        for i,v in enumerate(vals,1):
            c=ws3.cell(row=r,column=i,value=v); c.font=nf; c.border=BRD
            if i in (9,10,11,13,15): c.number_format=M
            if i in (12,14): c.number_format=P
            if i in (4,7,17,18): c.alignment=Alignment(wrap_text=True,vertical='top')
        r+=1
ws3.auto_filter.ref='A1:R%d'%(r-1)

# ================= sheet 1 : summary =================
ws1=wb.create_sheet('สรุป',0)
ws1.column_dimensions['A'].width=4
for i,w in zip('BCDEF',[40,16,16,16,58]): ws1.column_dimensions[i].width=w
def put(row,col,v,font=None,fmt=None,fill=None):
    c=ws1.cell(row=row,column=col,value=v); c.font=font or nf
    if fmt: c.number_format=fmt
    if fill: c.fill=fill
    return c
put(2,2,'Contribution Margin — โปรโมชั่นแพ็คเกจใหม่ / ขยายอายุรหัสขาย Q4',Font(name=F,bold=True,size=14,color=TEAL))
put(3,2,'บันทึกภายใน SLC-SAL-142/2569 · 15 กันยายน 2569 · จาก นางสาวเพชรรัตน์ กองศักดิ์ (Sales) · 174 รายการ',Font(name=F,size=10,color='FF667788'))
put(5,2,'สูตร: CM = ราคาขาย − ต้นทุนวัสดุ (BOM × JO ล่าสุด) − DF − ค่าแนะนำ/Comm − Others 10%',bf)
put(6,2,'ราคาแพ็กเกจปันส่วนไปแต่ละบริการตามน้ำหนักราคาขายจริง × จำนวนหน่วย (ของแถมน้ำหนัก 0) — ตรงกับตัวจำลองในแอป',Font(name=F,size=9,color='FF667788'))

rows=[x for x in res if x['status']!='ASK']
r=8
put(r,2,'สถานะการจับคู่',hf,fill=HDR); put(r,3,'จำนวน',hf,fill=HDR); put(r,4,'มูลค่าราคาขาย ฿',hf,fill=HDR); put(r,5,'CM % ถ่วงน้ำหนัก',hf,fill=HDR); put(r,6,'ความหมาย',hf,fill=HDR)
MEAN={'verified':'ตรวจกับ catalogue ด้วยมือแล้ว ใช้ได้เลย',
      'high':'ชื่อและจำนวนตรง + ราคาต่อหน่วยสมเหตุผลเทียบราคาขายจริง',
      'med':'ชื่อตรง แต่จำนวนหน่วยหรือราคาต่อหน่วยยังห่างจากที่ขายจริง',
      'partial_cost':'บางองค์ประกอบยังไม่มีต้นทุน',
      'low':'จับคู่ได้แต่ไม่ชัด — ควรยืนยันรหัสบริการ',
      'no_cost':'บริการนี้ไม่มีต้นทุนวัสดุในระบบ (เครื่องไม่มี consumable / ยังไม่มี BOM) → CM สูงเกินจริง',
      'ASK':'บันทึกไม่ได้ระบุว่าแพ็กเกจประกอบด้วยบริการอะไรบ้าง'}
r+=1
from collections import defaultdict
grp=defaultdict(list)
for x in res: grp[x['status']].append(x)
for st in sorted(grp,key=lambda s:ORDER[s]):
    g=grp[st]; rev=sum(x['price'] for x in g)
    cm=sum(x.get('cm') or 0 for x in g)
    put(r,2,LABEL[st]); put(r,3,len(g),nf,M); put(r,4,rev,nf,M)
    put(r,5,(cm/rev if (rev and st!='ASK') else None),nf,P)
    put(r,6,MEAN[st],Font(name=F,size=9))
    ws1.cell(row=r,column=6).alignment=Alignment(wrap_text=True,vertical='top')
    if st in ('ASK','low','no_cost'): 
        for cc in range(2,7): ws1.cell(row=r,column=cc).fill=WARN if st!='ASK' else BAD
    r+=1
tot=[x for x in res if x['status'] not in ('ASK',)]
put(r,2,'รวมที่คำนวณได้',bf); put(r,3,len(tot),bf,M); put(r,4,sum(x['price'] for x in tot),bf,M)
put(r,5,sum(x['cm'] for x in tot)/sum(x['price'] for x in tot),bf,P)
r+=3
ok=[x for x in res if x['status'] in ('verified','high','med','partial_cost')]
put(r,2,'ช่วง CM% (เฉพาะรายการที่ต้นทุนเชื่อถือได้ '+str(len(ok))+' รายการ)',hf,fill=HDR)
put(r,3,'จำนวน',hf,fill=HDR); put(r,4,'มูลค่าราคาขาย ฿',hf,fill=HDR); put(r,6,'ตัวอย่าง',hf,fill=HDR); r+=1
bands=[('ขาดทุน (<0%)',-9,0),('0–20%',0,.2),('20–35%',.2,.35),('35–50%',.35,.5),('50–65%',.5,.65),('65% ขึ้นไป',.65,9)]
for lbl,lo,hi in bands:
    g=[x for x in ok if lo<=x['cm_pct']<hi]
    put(r,2,lbl); put(r,3,len(g),nf,M); put(r,4,sum(x['price'] for x in g),nf,M)
    ex=', '.join(x['name'][:26] for x in sorted(g,key=lambda y:-y['price'])[:2])
    put(r,6,ex,Font(name=F,size=9))
    if lo<0 or hi<=.2:
        for cc in range(2,7): ws1.cell(row=r,column=cc).fill=BAD if lo<0 else WARN
    r+=1
r+=2
put(r,2,'⚠ ข้อควรระวัง',bf); r+=1
for t in ['ราคาในบันทึกคือราคาขายทั้งแพ็กเกจ ต้นทุนมาจาก BOM × ราคา JO ล่าสุด (2026) และ DF มาจาก fee master ราย service',
          'รหัส PKHQ/PKWN/PKCN ไม่มีอยู่ในไฟล์ใดที่เรามี (Revones / BOM / Q2) — จึงต้องจับคู่จาก "ชื่อ + จำนวน" ในบันทึก',
          '47 รายการอยู่บนบริการที่ระบบยังไม่มีต้นทุนวัสดุ (Pico / Venus / Hair Removal / Ulthera Prime บางรหัส) → CM ที่เห็นสูงเกินจริง',
          '12 รายการเป็น Set/Program ที่บันทึกไม่ได้ระบุองค์ประกอบ — ต้องขอรายการจากฝ่ายขาย',
          'Hutox / C-Glow: master คิดค่ามือ (tx) เป็น ฿ ต่อ "หน่วย" ทำให้ 50 units โดนค่ามือ ฿4,000 — คอลัมน์หมายเหตุแสดง CM ถ้าคิดครั้งเดียวต่อเคส']:
    put(r,2,'• '+t,Font(name=F,size=9)); ws1.merge_cells(start_row=r,start_column=2,end_row=r,end_column=6)
    ws1.cell(row=r,column=2).alignment=Alignment(wrap_text=True,vertical='top'); ws1.row_dimensions[r].height=26; r+=1

# ================= sheet 4 : need confirmation =================
ws4=wb.create_sheet('ต้องยืนยัน')
head(ws4,['ลำดับ','กลุ่ม','รหัสแพ็กเกจ','รายละเอียด','ราคาขาย ฿','ปัญหา','สิ่งที่ต้องการจากฝ่ายขาย/คุณ',
          'รหัสบริการที่ถูกต้อง (กรอกตรงนี้)','จำนวนหน่วย (กรอก)'],[7,8,20,46,12,28,44,26,16])
r=2
need=[x for x in res if x['status'] in ('ASK','low','no_cost')]
for x in sorted(need,key=lambda y:(ORDER[y['status']],-y['price'])):
    if x['status']=='ASK': prob,ask='ไม่รู้ว่ารวมบริการอะไรบ้าง','ขอรายการบริการ + จำนวนครั้ง/หน่วยในแพ็กเกจนี้'
    elif x['status']=='no_cost': prob,ask='บริการที่จับคู่ได้ยังไม่มีต้นทุนวัสดุ','ยืนยันว่าบริการนี้ไม่มี consumable จริง หรือควรมี BOM'
    else: prob,ask='จับคู่ชื่อได้ไม่ชัด','ยืนยันรหัสบริการ + จำนวนหน่วย'
    svc=' + '.join((l['key'] or '?') for l in x.get('lines',[])) or '—'
    for i,v in enumerate([x['no'],x['sect'],x['code'],x['name'],x['price'],prob,ask,svc,''],1):
        c=ws4.cell(row=r,column=i,value=v); c.font=nf; c.border=BRD
        if i==5: c.number_format=M
        if i in (4,6,7): c.alignment=Alignment(wrap_text=True,vertical='top')
    ws4.cell(row=r,column=8).font=Font(name=F,size=10,color='FF0000FF')
    ws4.cell(row=r,column=9).font=Font(name=F,size=10,color='FF0000FF')
    for cc in (8,9): ws4.cell(row=r,column=cc).fill=PatternFill('solid',fgColor='FFFFFF00')
    r+=1
ws4.auto_filter.ref='A1:I%d'%(r-1)

out='/home/claude/bom_cogs_app/dist/CM_SLC-SAL-142_2569.xlsx'
os.makedirs(os.path.dirname(out),exist_ok=True)
wb.save(out); print(out)
