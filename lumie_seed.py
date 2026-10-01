# -*- coding: utf-8 -*-
"""ONE-OFF seed (2026-09-23): write lumie_catalog.csv + lumie_packages.csv from the two Lumie workbooks
   - "Lumie Service Package 10 Jun  P_L3.xlsx"  (Lumie's own P&L per package + TX = service master)
   - "Tiktok Lumie 2.xlsx"                       (TikTok vouchers via Interlab)
The workbooks are free-form P&L blocks, so the PACKAGE list is transcribed here by hand (sheet reference kept
in `source`). After this seed the two CSVs are the masters — edit THEM, not this file. `py build_lumie.py`
turns them into public/lumie.json. Re-running the seed OVERWRITES the CSVs (asks first unless --force)."""
import csv, glob, os, sys, re
import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
def find(pat):
    hits = glob.glob(os.path.join(BASE, 'data', 'lumie', pat)) + glob.glob(os.path.join(BASE, pat))
    if not hits: sys.exit(f'ไม่พบไฟล์ {pat} ใน data/lumie/')
    return hits[0]

# ---------------------------------------------------------------- catalogue ----------------------------------------
# lumie code -> (slc_ref, file_cost, cost_override, note)
#   slc_ref   : SLC service id (S:) or JO product code (P:) whose JO-latest cost is used (owner 2026-09-23: same material
#               -> SLC JO price; only when SLC has nothing the Lumie file figure is used). `xN` / `/N` scales it.
#   file_cost : the unit cost Lumie's own P&L used (kept for comparison in the app)
COST = {
 'NPLHST000101001': ('S:NST170201',            36.38, None, 'Ultera Prime 1 line (SLC)'),
 'NPLHST000201001': (None,                      0,    0,    'Titanium: ไม่มีวัสดุสิ้นเปลือง (ไฟล์ Lumie = 0)'),
 'NPLHST000202001': (None,                      0,    0,    'Titanium: ไม่มีวัสดุสิ้นเปลือง'),
 'NPLHST000301001': ('S:NST040101',             4.482,None, 'MPT 4D Lift 1 shot (SLC ช็อตละ)'),
 'NPLHST000401001': ('S:NST140106',             8.882,None, 'Volnewmer facial 1 shot (SLC)'),
 'NPLHIJ000101001': (None,                    2000,   None, 'Yvoire: SLC ไม่มี — ใช้ไฟล์ Lumie (ตาราง Filler ระบุ 1,800 แต่ P&L ใช้ 2,000)'),
 'NPLHIJ000102001': (None,                    2000,   None, 'Yvoire Contour: ใช้ไฟล์ Lumie'),
 'NPLHIJ000103001': (None,                    2000,   None, 'Yvoire Classic Plus: ใช้ไฟล์ Lumie'),
 'NPLHIJ000104001': (None,                    4764.675,None,'Juvederm Volift: SLC ไม่มี — ไฟล์ Lumie'),
 'NPLHIJ000105001': ('S:NIJ020118',           3735.155,None,'Juvederm Skinvive (SLC Filler Skinvive)'),
 'NPLHIJ000106001': (None,                    3400,   None, 'Juvederm Ultra Plus: SLC ไม่มี — ไฟล์ Lumie'),
 'NPLHIJ000107001': ('S:NIJ020208',           5450.19, None,'Juvederm Voluma (SLC)'),
 'NPLHIJ000201001': ('S:NIJ010901 x100',      3235.29, None,'Nabota 100U = SLC ต่อยูนิต ×100'),
 'NPLHIJ000202001': ('S:NIJ011407',           5000,   None, 'Allergan 50U 1 ขวด (SLC)'),
 'NPLHIJ000202002': ('S:NS005010501 x100',    9000,   None, 'Allergan 100U = SLC ต่อยูนิต (88.26) ×100 — SLC เองไม่มี BOM ขวด 100U'),
 'NPLHIJ000203001': ('S:NIJ011701',            13.0,  None, 'Hutox 1 unit (SLC)'),
 'NPLHIJ000301001': ('S:NIJ120103',           8110,   None, 'Sculptra 1 ขวด (SLC)'),
 'NPLHIJ000401001': ('S:NIJ210103',           8000,   None, 'Radiesse Plus 1 syringe (SLC 6,516 vs ไฟล์ 8,000 — เช็ก)'),
 'NPLHIJ000501001': ('S:NIJ240101',           8100,   None, 'HArmonyCa (SLC)'),
 'NPLHIJ000601001': ('S:NIJ230101',           6667,   None, 'Profhilo 1 กล่อง (SLC)'),
 'NPLHIJ000701001': ('S:NIJ340201',           4500,   None, 'Rejuran Classic กล่องดำ (SLC)'),
 'NPLHIJ000702001': ('S:NIJ340101',           4000,   None, 'Rejuran HB Plus กล่องแดง (SLC)'),
 'NPLHIJ000801001': ('S:NIJ350101 /2',        985.5,  None, 'PN ครึ่ง syringe = SLC PN Dewy 1 syringe ÷ 2'),
 'NPLHIJ000801002': ('S:NIJ350101',           1971,   None, 'PN 1 syringe 2 ml (SLC PN Dewy) — ไฟล์ Lumie ใช้ทั้ง 1,971 และ 3,942 ต่อ syringe'),
 'NPLHIJ000901001': (None,                     321,   None, 'V-Fat 1 ขวด 10 ml: SLC บันทึกหน่วยผิด (฿1.53) — ใช้ไฟล์ Lumie 321'),
 'NPLHIJ001001001': ('S:NIJ040201',            107,   None, 'Glow Code 1 ml (SLC ต่อ cc รวมของใช้) — ไฟล์ Lumie 107 = เซรั่มอย่างเดียว'),
 'NPLHIJ001101001': ('S:NS008060101',           64.2, None, 'White Complex 1 ml (SLC)'),
 'NPLHIJ001201001': ('S:NS008020103',          None,  1941.12,'Skin Bright = Reju Shot 1 ขวด (SLC 941.12) + ทิป Bubble Shot ~฿1,000 (กล่อง 10 ทิป ฿10,000 ตามโน้ตในไฟล์)'),
 'NPLHIJ001301001': ('S:WLW0502001',            46,   None, 'Quick Blink (SLC S\'Rene สูตรเดียวกัน 93.23) — ไฟล์ Lumie 46'),
 'NPLHRJ000101001': (None,                    2600.1, None, 'Potenza: needle tip 2,407.5 + pad 192.6 (ไฟล์ Lumie; ชีต Grand Opening ใช้ 3,000)'),
 'NPLHRJ000201001': (None, 0, 0, 'Titanium Rejuvenate: ไม่มีวัสดุ'),
 'NPLHRJ000202001': (None, 0, 0, 'Titanium Rejuvenate: ไม่มีวัสดุ'),
 'NPLHRJ000301001': (None, 0, 0, 'Titanium Brightening: ไม่มีวัสดุ'),
 'NPLHRJ000302001': (None, 0, 0, 'Titanium Brightening: ไม่มีวัสดุ'),
 'NPLHTM000101001': (None, None, 0, 'Claire Skin Mask: ไม่มีต้นทุนในไฟล์ — ต้องกรอก'),
 'NPLHWN000101001': ('S:WLW0326001',           624.88, None,'IV Super Bright (SLC S\'Rene)'),
 'NPLHWN000201001': ('S:WLW0320001',           127.33, None,'IV Detox Blink (SLC S\'Rene)'),
 'NPLHWN000301001': ('S:WLW0304001',          1024,    None,'IV Brain Booster (SLC S\'Rene)'),
 'NPLHWN000401001': (None,                     599.2,  None,'IV Immune Booster: SLC ไม่มีชื่อนี้ — ไฟล์ Lumie'),
 'NPLHCB000101001': (None, 0, 0, 'Titanium All Mode: ไม่มีวัสดุ'),
}
# services Lumie sells that are NOT in its TX master (codes are PROVISIONAL — replace when Lumie issues real ones)
EXTRA = [
 # code, name, group, subgroup, machine, unit, price, df_pct, df_flat, nurse, tx_tiers, slc_ref, file_cost, override, note
 ('LUM-MJ-PEN-2.5',  'Mounjaro 2.5 mg 1 pen (4 shots)',  'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','pen',15900,5,0,0,'', 'S:WWM0402001', 8131,  None,'Mounjaro pen (SLC Mounja Hunger Reset)'),
 ('LUM-MJ-PEN-5',    'Mounjaro 5 mg 1 pen',              'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','pen',17500,5,0,0,'', 'S:WWM0402002', 9630,  None,''),
 ('LUM-MJ-PEN-7.5',  'Mounjaro 7.5 mg 1 pen',            'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','pen',21500,5,0,0,'', 'S:WWM0402003', 12305, None,''),
 ('LUM-MJ-PEN-10',   'Mounjaro 10 mg 1 pen',             'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','pen',25900,5,0,0,'', 'S:WWM0402004', 14766, None,''),
 ('LUM-MJ-SHOT-2.5', 'Mounjaro 2.5 mg 1 shot',           'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','shot',4900,5,50,0,'', 'P:FGP-81-M45003-00', 763.68, None,'Tirzepatide shot 2.5 mg (JO) · DFปัก ฿50/shot ตามไฟล์'),
 ('LUM-WG-PEN-1',    'Wegovy 1 mg 1 pen (+inbody/dexa)', 'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','pen',12640,5,50,0,'', 'P:FGP-81-W04001-03', 7725, None,'Wegovy pen 1 mg (JO) · DFปัก ฿50'),
 ('LUM-WG-PEN-2.4',  'Wegovy 2.4 mg 1 pen (+inbody/dexa)','Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','pen',35900,5,50,0,'', 'P:FGP-81-W04001-05', 14420, None,''),
 ('LUM-WG-SHOT-0.25','Wegovy 0.25 mg 1 shot',            'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','shot',790,5,50,0,'', 'P:FGP-81-W04001-01 /15.93', 470.21, None,'ไฟล์ Lumie: pen 7,490 ÷ ~16 shot = 470.21 → ใช้สัดส่วนเดียวกันกับราคา JO ของ pen'),
 ('LUM-WG-SHOT-1',   'Wegovy 1 mg 1 shot',               'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','shot',632,5,50,0,'', 'P:FGP-81-W04001-03 /16', 482.81, None,'pen 1 mg = 16 shots (ไฟล์ Lumie)'),
 ('LUM-WG-SHOT-2.4', 'Wegovy 2.4 mg 1 shot',             'Wellness / Longevity','ควบคุมน้ำหนัก (GLP-1 / Balloon)','Lumie GLP-1','shot',790,5,50,0,'', 'P:FGP-81-W04001-05 /30', 480.67, None,'pen 2.4 mg = 30 shots (ไฟล์ Lumie)'),
 ('LUM-EMYOUNG',     'M-Young (Emyoung) 1 piece — Therapist',  'ทรีตเมนต์ผิว','มาส์ก / บำรุง','Lumie M-Young','pc',1999,0,0,0,'s:200', None, 496, None,'ไฟล์ TikTok: inventory 496, DF 0, TF ฿200 ต่อเคส'),
 ('LUM-FUSION-GLOW', 'Fusion Glow (Fusion Meso) 1 cc',   'ทรีตเมนต์ผิว','ผลัดเซลล์ / Meso','Lumie Meso','cc',1500,8,0,0,'', None, 467, None,'Fusion Meso Acurhyal — ไม่มีใน JO SLC'),
 ('LUM-AQUALYX',     'I-Fat: Aqualyx Fat Dissolving 1 vial (8 ml)','ยาฉีด','Fat dissolving (สลายไขมัน)','Lumie Fat dissolving','vial',5999,8,0,0,'', None, 1915.3, None,'ไฟล์ Grand Opening S'),
 ('LUM-THERAFILL',   'Therafill 1 syringe',              'ยาฉีด','HA Filler','Lumie Filler','syringe',28000,8,0,0,'10:60;20:100;inf:120', 'S:NIJ310102', 4473.68, None,'SLC (CD) Therafill 1 Syringe · ราคาขาย SLC ~28,100 (Lumie ไม่ได้ตั้งราคาเดี่ยว)'),
 ('LUM-IV-FATBURN',  'Lumie Fat Burn IV Set 1 time',     'Wellness / Longevity','IV / วิตามิน / บูสเตอร์','Lumie IV','time',3999,8,0,200,'', 'S:WLW0323001', 765.09, None,'SLC S\'Rene Fat Burn 598 vs ไฟล์ Lumie 765 (สูตรอาจต่างกัน)'),
]
# therapist / nurse from the TX sheet, per CASE (qty tiers "maxqty:fee;…;inf:fee", "s:fee" = per session, "" = none)
TX = {
 'NPLHST000101001':'100:20;500:80;800:100;inf:120', 'NPLHST000201001':'s:40', 'NPLHST000202001':'s:40',
 'NPLHST000301001':'1000:80;2000:150;inf:200', 'NPLHST000401001':'449:60;599:80;899:100;1200:120;inf:240',
 'NPLHIJ000201001':'s:60','NPLHIJ000202001':'s:30','NPLHIJ000202002':'s:60',
 'NPLHIJ000203001':'100:30;250:60;inf:80','NPLHIJ000301001':'5:60;10:100;inf:120',
 'NPLHIJ000801001':'s:30','NPLHIJ000801002':'s:30','NPLHIJ001001001':'s:10','NPLHIJ001101001':'s:10',
 'NPLHIJ001201001':'s:100','NPLHIJ001301001':'s:30','NPLHRJ000101001':'s:60',
 'NPLHRJ000201001':'s:40','NPLHRJ000202001':'s:40','NPLHRJ000301001':'s:40','NPLHRJ000302001':'s:40',
 'NPLHTM000101001':'s:20','NPLHCB000101001':'s:40',
}
FILLER_TIER='10:60;20:100;inf:120'
for c in ['NPLHIJ000101001','NPLHIJ000102001','NPLHIJ000103001','NPLHIJ000104001','NPLHIJ000105001','NPLHIJ000106001','NPLHIJ000107001',
          'NPLHIJ000401001','NPLHIJ000501001','NPLHIJ000601001','NPLHIJ000701001','NPLHIJ000702001']: TX[c]=FILLER_TIER
NURSE = {'NPLHWN000101001':200,'NPLHWN000201001':200,'NPLHWN000301001':200,'NPLHWN000401001':200}   # IV: nurse ฿ per case (Lumie P&L)

def group_of(code, name):
    p = code[4:6] if code.startswith('NPLH') else ''
    n = name.lower()
    if p=='IJ':
        if 'botox' in n or 'hutox' in n: return 'ยาฉีด','Neurotoxin (Botox)'
        if 'filler' in n or 'yvoire' in n or 'juved' in n: return 'ยาฉีด','HA Filler'
        if any(k in n for k in ['sculptra','radiesse','harmonyca','profhilo','rejunran','rejuran','pn integration']): return 'ยาฉีด','Biostimulator (กระตุ้นคอลลาเจน)'
        if 'v-fat' in n: return 'ยาฉีด','Fat dissolving (สลายไขมัน)'
        return 'ยาฉีด','Skin booster (ฟื้นฟูผิว)'
    if p=='ST': return 'เครื่องมือพลังงาน',('HIFU (Ulthera)' if ('ulthera' in n or 'ultraformer' in n) else 'RF / Microneedle RF')
    if p in ('RJ','CB'): return 'เครื่องมือพลังงาน','RF / Microneedle RF'
    if p=='HR': return 'เครื่องมือพลังงาน','กำจัดขน / เหงื่อ'
    if p=='TM': return 'ทรีตเมนต์ผิว','มาส์ก / บำรุง'
    if p=='WN': return 'Wellness / Longevity','IV / วิตามิน / บูสเตอร์'
    return 'อื่นๆ','อื่นๆ'
def machine_of(name):
    for k,m in [('Ulthera','Ulthera Prime'),('Titanium','Titanium Lift'),('Ultraformer','Ultraformer MPT'),('Volnewmer','Volnewmer'),('Filler','Filler'),
                ('Botox','Botox'),('Sculptra','Sculptra'),('RADIESSE','Radiesse'),('HArmonyCa','HArmonyCa'),('PROFHILO','Profhilo'),('Rejunran','Rejuran'),
                ('PN ','PN'),('V-Fat','V-Fat'),('Glow Code','Glow Code'),('White Complex','White Complex'),('Skin Bright','Bubble Shot'),('Quick Blink','Quick Blink'),
                ('Protenza','Potenza'),('Claire','Claire Mask'),('IV :','IV Drip')]:
        if k.lower() in name.lower(): return 'Lumie '+m
    return 'Lumie'

def read_tx():
    wb = openpyxl.load_workbook(find('*Lumie*Service*Package*.xlsx'), data_only=True)
    rows=[]
    for r in wb['TX'].iter_rows(min_row=2, values_only=True):
        code=r[0]
        if not code or not str(code).startswith('NPLH'): continue
        name=str(r[1]).strip(); price=r[2] or 0; df=float(r[3] or 0)*100
        g,sg=group_of(code,name)
        ref,fc,ov,note = COST.get(code,(None,None,None,''))
        if code.startswith('NPLHHR') and ref is None: fc,ov,note=0,0,'Hair removal: ไม่มีวัสดุ (ค่ามือ therapist คนละ 15–30 บาท ยังไม่ใส่)'
        unit = ('line' if 'Line' in name else 'shot' if 'shot' in name.lower() else 'ml' if ' ml' in name or 'ml)' in name else 'unit' if 'unit' in name.lower()
                else 'bottle' if 'bottle' in name.lower() else 'syringe' if 'Syringe' in name else 'box' if 'กล่อง' in name else 'time')
        rows.append(dict(code=code,name=name,group=g,subgroup=sg,machine=machine_of(name),unit=unit,price=price,df_pct=df,df_flat=0,
                         nurse=NURSE.get(code,0),therapist_tiers=TX.get(code,''),slc_ref=ref or '',file_cost='' if fc is None else fc,
                         cost_override='' if ov is None else ov,cost_note=note,provisional='N',source='TX sheet (Lumie Service Package 10 Jun P_L3.xlsx)'))
    for e in EXTRA:
        code,name,g,sg,m,unit,price,df,dff,nurse,tx,ref,fc,ov,note=e
        rows.append(dict(code=code,name=name,group=g,subgroup=sg,machine=m,unit=unit,price=price,df_pct=df,df_flat=dff,nurse=nurse,therapist_tiers=tx,
                         slc_ref=ref or '',file_cost='' if fc is None else fc,cost_override='' if ov is None else ov,cost_note=note,provisional='Y',
                         source='Lumie P&L / TikTok sheets (ไม่มีรหัสใน TX)'))
    return rows

# ---------------------------------------------------------------- packages -----------------------------------------
# short aliases used below
UP='NPLHST000101001'; MPT='NPLHST000301001'; VOL='NPLHST000401001'; TI_LF='NPLHST000201001'; TI_LB='NPLHST000202001'
TI_RF='NPLHRJ000201001'; TI_RB='NPLHRJ000202001'; TI_BF='NPLHRJ000301001'; TI_BB='NPLHRJ000302001'; TI_ALL='NPLHCB000101001'
YV='NPLHIJ000101001'; VOLIFT='NPLHIJ000104001'; SKV='NPLHIJ000105001'; ULTRA='NPLHIJ000106001'; VOLUMA='NPLHIJ000107001'
NAB='NPLHIJ000201001'; AL50='NPLHIJ000202001'; AL100='NPLHIJ000202002'; HUT='NPLHIJ000203001'
SCU='NPLHIJ000301001'; RAD='NPLHIJ000401001'; HAR='NPLHIJ000501001'; PRO='NPLHIJ000601001'; REJ_B='NPLHIJ000701001'; REJ_R='NPLHIJ000702001'
PN_H='NPLHIJ000801001'; PN='NPLHIJ000801002'; VFAT='NPLHIJ000901001'; GLOW='NPLHIJ001001001'; WC='NPLHIJ001101001'; SB='NPLHIJ001201001'; QB='NPLHIJ001301001'
POT='NPLHRJ000101001'; MASK='NPLHTM000101001'; IV_SB='NPLHWN000101001'; IV_DX='NPLHWN000201001'; IV_BB='NPLHWN000301001'; IV_IM='NPLHWN000401001'
FUS='LUM-FUSION-GLOW'; AQ='LUM-AQUALYX'; THF='LUM-THERAFILL'; FB='LUM-IV-FATBURN'; EMY='LUM-EMYOUNG'

# (cat, name, price, components "code*qty[+free]" list, channel, othp%, note, source)
P='Lumie Service Package 10 Jun P_L3.xlsx'; T='Tiktok Lumie 2.xlsx'
PK = [
 # Titanium
 ('Titanium','Titanium Rejuvenate mode Face',3990,[f'{TI_RF}*1'],'clinic',10,'','%s › Titanium'%P),
 ('Titanium','Titanium Rejuvenate mode Body 1 area',3500,[f'{TI_RB}*1'],'clinic',10,'','%s › Titanium'%P),
 ('Titanium','Titanium Brightening mode Face',2990,[f'{TI_BF}*1'],'clinic',10,'','%s › Titanium'%P),
 ('Titanium','Titanium Brightening mode Body 1 area',2500,[f'{TI_BB}*1'],'clinic',10,'','%s › Titanium'%P),
 ('Titanium','Titanium Lifting mode Face',9900,[f'{TI_LF}*1'],'clinic',10,'','%s › Titanium'%P),
 ('Titanium','Titanium Lifting mode Body 1 area',9500,[f'{TI_LB}*1'],'clinic',10,'','%s › Titanium'%P),
 # Potenza
 ('Potenza','Potenza หน้าและคอ 1 ครั้ง',14000,[f'{POT}*1'],'clinic',10,'','%s › Potenza'%P),
 ('Potenza','แพ็กเกจ Potenza ทั่วหน้า + White Complex 3 cc',19999,[f'{POT}*1',f'{WC}*3'],'clinic',10,'ไฟล์ใช้ Potenza 3,000 (แคตตาล็อก 2,600)','%s › XS S M L (AL65)'%P),
 ('Potenza','Touch up Potenza + White Complex 3 cc',10000,[f'{POT}*1',f'{WC}*3'],'clinic',10,'','%s › XS S M L (AP65)'%P),
 # Ulthera Prime
 ('Ulthera Prime','Ulthera Prime 100 Lines (MOU Price)',13000,[f'{UP}*100'],'clinic',10,'','%s › Ulthera Prime'%P),
 ('Ulthera Prime','Ulthera Prime 300 Lines',29900,[f'{UP}*300'],'clinic',10,'','%s › Ulthera Prime'%P),
 ('Ulthera Prime','Ulthera Prime 600 Lines',55000,[f'{UP}*600'],'clinic',10,'','%s › Ulthera Prime'%P),
 ('Ulthera Prime','Ulthera Prime 800 Lines',72000,[f'{UP}*800'],'clinic',10,'','%s › Ulthera Prime'%P),
 ('Ulthera Prime','Ulthera Prime Up line 1 Line (ซื้อเกิน 600 lines)',90,[f'{UP}*1'],'clinic',10,'ราคาต่อ line เพิ่ม','%s › Ulthera Prime'%P),
 ('Ulthera Prime','Ulthera Prime 100 Lines + แถม MPT 100 Shots',13000,[f'{UP}*100',f'{MPT}*0+100'],'clinic',10,'MPT แถม','%s › Ulthera Prime'%P),
 ('Ulthera Prime','Ulthera Prime 100 Lines + แถม Volnewmer 100 Shots',13000,[f'{UP}*100',f'{VOL}*0+100'],'clinic',10,'Volnewmer แถม','%s › Ulthera Prime'%P),
 # MPT
 ('MPT','Ultraformer MPT 4D Lift 100 Shots',4990,[f'{MPT}*100'],'clinic',10,'','%s › MPT'%P),
 ('MPT','Ultraformer MPT 4D Lift 300 Shots',13900,[f'{MPT}*300'],'clinic',10,'','%s › MPT'%P),
 ('MPT','Ultraformer MPT 4D Lift 500 Shots',19900,[f'{MPT}*500'],'clinic',10,'','%s › MPT'%P),
 ('MPT','Ultraformer MPT 4D Lift 800 Shots',29900,[f'{MPT}*800'],'clinic',10,'','%s › MPT'%P),
 ('MPT','Ultraformer MPT 4D Lift 1200 Shots',39900,[f'{MPT}*1200'],'clinic',10,'','%s › MPT'%P),
 ('MPT','Ultraformer MPT 100 + แถม Volnewmer 100 Shots',8990,[f'{MPT}*100',f'{VOL}*0+100'],'clinic',10,'','%s › MPT'%P),
 # Volnewmer
 ('Volnewmer','Volnewmer 100 Shots',4990,[f'{VOL}*100'],'clinic',10,'','%s › Volnewmer'%P),
 ('Volnewmer','Volnewmer 300 Shots',13900,[f'{VOL}*300'],'clinic',10,'','%s › Volnewmer'%P),
 ('Volnewmer','Volnewmer 500 Shots',19900,[f'{VOL}*500'],'clinic',10,'','%s › Volnewmer'%P),
 ('Volnewmer','Volnewmer 800 Shots',29900,[f'{VOL}*800'],'clinic',10,'','%s › Volnewmer'%P),
 ('Volnewmer','Volnewmer 1200 Shots',39900,[f'{VOL}*1200'],'clinic',10,'','%s › Volnewmer'%P),
 # Filler
 ('Filler','Yvoire Filler 1 cc (MOU Price)',6900,[f'{YV}*1'],'clinic',10,'Yvoire ทุกรุ่นราคาเท่ากัน — ใช้รหัส Volume Plus','%s › Filler'%P),
 ('Filler','Yvoire Filler 1 cc (Promotion)',5900,[f'{YV}*1'],'clinic',10,'','%s › Filler'%P),
 ('Filler','Yvoire Filler 3 cc',16500,[f'{YV}*3'],'clinic',10,'','%s › Filler'%P),
 ('Filler','Yvoire Filler 5 cc',25900,[f'{YV}*5'],'clinic',10,'','%s › Filler'%P),
 ('Filler','Juvederm Volift 1 cc',12900,[f'{VOLIFT}*1'],'clinic',10,'','%s › Filler'%P),
 ('Filler','Juvederm Voluma 1 cc',14900,[f'{VOLUMA}*1'],'clinic',10,'','%s › Filler'%P),
 ('Filler','Juvederm Skinvive 1 cc',7900,[f'{SKV}*1'],'clinic',10,'','%s › Filler'%P),
 ('Filler','Juvederm Ultra Plus 1 cc',7900,[f'{ULTRA}*1'],'clinic',10,'','%s › Filler'%P),
 # Botox
 ('Botox','Botox Nabota 100 Units 1 ขวด',8900,[f'{NAB}*1'],'clinic',10,'','%s › Botox'%P),
 ('Botox','Botox Allergan 50 Units 1 ขวด',8900,[f'{AL50}*1'],'clinic',10,'','%s › Botox'%P),
 ('Botox','Botox Allergan 100 Units 1 ขวด',17500,[f'{AL100}*1'],'clinic',10,'','%s › Botox'%P),
 ('Botox','Botox Hutox 50 Units',3500,[f'{HUT}*50'],'clinic',10,'','%s › Botox'%P),
 ('Botox','Botox Hutox 100 Units',5999,[f'{HUT}*100'],'clinic',10,'','%s › Botox'%P),
 # Sculptra
 ('Sculptra','Sculptra 1 ขวด',25000,[f'{SCU}*1'],'clinic',10,'','%s › Sculptra'%P),
 ('Sculptra','(โปรลับ) Sculptra 1 ขวด',19000,[f'{SCU}*1'],'clinic',10,'','%s › Sculptra'%P),
 ('Sculptra','(โปรลับ) Sculptra 2 ขวด',35900,[f'{SCU}*2'],'clinic',10,'','%s › Sculptra'%P),
 ('Sculptra','(โปรลับ) Sculptra 4 ขวด',70000,[f'{SCU}*4'],'clinic',10,'','%s › Sculptra'%P),
 # Radiesse
 ('Radiesse','RADIESSE Plus 1 Dose (MOU Price)',29000,[f'{RAD}*1'],'clinic',10,'','%s › RADIESSE'%P),
 ('Radiesse','(โปรลับ) RADIESSE Plus 1 Dose',25000,[f'{RAD}*1'],'clinic',10,'','%s › RADIESSE'%P),
 ('Radiesse','(โปรลับ) RADIESSE Plus 2 Dose',48900,[f'{RAD}*2'],'clinic',10,'','%s › RADIESSE'%P),
 ('Radiesse','(โปรลับ) RADIESSE Plus 4 Dose',90000,[f'{RAD}*4'],'clinic',10,'','%s › RADIESSE'%P),
 ('Radiesse','Radiesse 2 หลอด + แถม MPT 400 Shots',55000,[f'{RAD}*2',f'{MPT}*0+400'],'clinic',10,'','%s › RADIESSE'%P),
 ('Radiesse','Radiesse 2 หลอด + แถม Volnewmer 400 Shots',55000,[f'{RAD}*2',f'{VOL}*0+400'],'clinic',10,'','%s › RADIESSE'%P),
 # HArmonyCa
 ('HArmonyCa','HArmonyCa 1 Dose',19900,[f'{HAR}*1'],'clinic',10,'','%s › HArmonyCa'%P),
 ('HArmonyCa','HArmonyCa 2 Dose',38000,[f'{HAR}*2'],'clinic',10,'','%s › HArmonyCa'%P),
 ('HArmonyCa','HArmonyCa 4 Dose',75900,[f'{HAR}*4'],'clinic',10,'','%s › HArmonyCa'%P),
 ('HArmonyCa','HArmonyCa 2 หลอด + แถม MPT 400 Shots',55000,[f'{HAR}*2',f'{MPT}*0+400'],'clinic',10,'','%s › HArmonyCa'%P),
 ('HArmonyCa','HArmonyCa 2 หลอด + แถม Volnewmer 400 Shots',55000,[f'{HAR}*2',f'{VOL}*0+400'],'clinic',10,'','%s › HArmonyCa'%P),
 # Profhilo
 ('Profhilo','PROFHILO 1 กล่อง',25000,[f'{PRO}*1'],'clinic',10,'','%s › PROPHILO'%P),
 ('Profhilo','(โปรลับ) PROFHILO 1 กล่อง',19000,[f'{PRO}*1'],'clinic',10,'','%s › PROPHILO'%P),
 ('Profhilo','(โปรลับ) PROFHILO 2 กล่อง',35900,[f'{PRO}*2'],'clinic',10,'','%s › PROPHILO'%P),
 ('Profhilo','(โปรลับ) PROFHILO 4 กล่อง',70000,[f'{PRO}*4'],'clinic',10,'','%s › PROPHILO'%P),
 ('Profhilo','PROFHILO 2 boxes + แถม MPT 4D Lift 400 Shots',45000,[f'{PRO}*2',f'{MPT}*0+400'],'clinic',10,'','%s › PROPHILO'%P),
 # Rejuran
 ('Rejuran','Rejuran Classic (กล่องดำ) 1 Syringe (2 cc)',9900,[f'{REJ_B}*1'],'clinic',10,'','%s › Rejunran'%P),
 ('Rejuran','Rejuran Classic (กล่องดำ) 2 Syringes',19500,[f'{REJ_B}*2'],'clinic',10,'','%s › Rejunran'%P),
 ('Rejuran','Rejuran Classic (กล่องดำ) 4 Syringes',36900,[f'{REJ_B}*4'],'clinic',10,'Master เขียน 75,900 แต่ P&L ใช้ 36,900 — ใช้ P&L','%s › Rejunran'%P),
 ('Rejuran','Rejuran HB Plus (กล่องแดง) 1 Syringe (1 cc)',9900,[f'{REJ_R}*1'],'clinic',10,'','%s › Rejunran'%P),
 ('Rejuran','Rejuran HB Plus (กล่องแดง) 2 Syringes',19500,[f'{REJ_R}*2'],'clinic',10,'','%s › Rejunran'%P),
 ('Rejuran','Rejuran HB Plus (กล่องแดง) 4 Syringes',35900,[f'{REJ_R}*4'],'clinic',10,'Master เขียน 75,900 แต่ P&L ใช้ 35,900','%s › Rejunran'%P),
 # PN
 ('PN','PN Integration 1 Syringe (2 cc)',7900,[f'{PN}*1'],'clinic',10,'','%s › PN'%P),
 ('PN','PN Integration 2 Syringes (4 cc)',14900,[f'{PN}*2'],'clinic',10,'','%s › PN'%P),
 ('PN','PN Integration 4 Syringes (8 cc)',28900,[f'{PN}*4'],'clinic',10,'','%s › PN'%P),
 # Meso
 ('Meso','Skin Glow (Fusion Glow) 1 cc',1500,[f'{FUS}*1'],'clinic',10,'','%s › Meso'%P),
 ('Meso','Skin Glow (Fusion Glow) 1 Dose',1600,[f'{FUS}*1'],'clinic',10,'','%s › Meso'%P),
 ('Meso','Skin Glow (Fusion Glow) เหมา 5 cc',5999,[f'{FUS}*5'],'clinic',10,'','%s › Meso'%P),
 # GLP-1
 ('GLP-1','Mounjaro 2.5 mg 1 pen',15900,['LUM-MJ-PEN-2.5*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 5 mg 1 pen',17500,['LUM-MJ-PEN-5*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 7.5 mg 1 pen',21500,['LUM-MJ-PEN-7.5*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 10 mg 1 pen',25900,['LUM-MJ-PEN-10*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 2.5 mg 3 pens (Program)',63000,['LUM-MJ-PEN-2.5*3'],'clinic',10,'ไฟล์ Lumie ไม่คิด DF/Others ในบล็อก 3 pens — ที่นี่คิดตามปกติ','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 5 mg 3 pens (Program)',75000,['LUM-MJ-PEN-5*3'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 7.5 mg 3 pens (Program)',87000,['LUM-MJ-PEN-7.5*3'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 10 mg 3 pens (Program)',99000,['LUM-MJ-PEN-10*3'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Mounjaro 2.5 mg 1 shot',4900,['LUM-MJ-SHOT-2.5*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Wegovy 0.25 mg 1 shot',790,['LUM-WG-SHOT-0.25*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Wegovy 1 mg 1 shot',632,['LUM-WG-SHOT-1*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Wegovy 1 mg 1 pen (+inbody/dexa scan)',12640,['LUM-WG-PEN-1*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Wegovy 2.4 mg 1 pen (+inbody/dexa scan)',35900,['LUM-WG-PEN-2.4*1'],'clinic',10,'','%s › GLP-1'%P),
 ('GLP-1','Wegovy 2.4 mg 1 shot',790,['LUM-WG-SHOT-2.4*1'],'clinic',10,'','%s › GLP-1'%P),
 # 8.8 campaign
 ('8.8 Campaign','Lumie White 5 cc (Normal Price)',3500,[f'{WC}*5'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','Lumie Glow 3 cc (Normal Price)',4900,[f'{GLOW}*3'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Lumie White 15 cc',9888,[f'{WC}*15'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Lumie Glow 9 cc',9888,[f'{GLOW}*9'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Center Lift — MPT 4D Lift 300 Shots',9888,[f'{MPT}*300'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Idol Lift — MPT 400 Shots + Hutox 50 Units',14888,[f'{MPT}*400',f'{HUT}*50'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Star Lift — Volnewmer 400 Shots + Hutox 50 Units',14888,[f'{VOL}*400',f'{HUT}*50'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Queen Lift — Titanium All mode + MPT 200 Shots',14888,[f'{TI_ALL}*1',f'{MPT}*200'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Legend Lift — Titanium All mode + Volnewmer 200 Shots',14888,[f'{TI_ALL}*1',f'{VOL}*200'],'clinic',10,'','%s › 8.8'%P),
 ('8.8 Campaign','8.8 Unnie Eyes — PN 1 Syringe + Therafill 0.5 cc',14888,[f'{PN}*1',f'{THF}*0.5'],'clinic',10,'ไฟล์ใช้ PN 3,942/syringe (แคตตาล็อก 1,971)','%s › 8.8'%P),
 # Grand Opening XS
 ('Grand Opening XS','Quick Blink (Push injection)',999,[f'{QB}*1'],'clinic',10,'nurse ฿150 ตามไฟล์ (แคตตาล็อก IV ใช้ 200)','%s › XS'%P),
 ('Grand Opening XS','IV : Detox Blink',1999,[f'{IV_DX}*1'],'clinic',10,'','%s › XS'%P),
 ('Grand Opening XS','IV : Immune Booster',1999,[f'{IV_IM}*1'],'clinic',10,'','%s › XS'%P),
 ('Grand Opening XS','IV : Superbright',2999,[f'{IV_SB}*1'],'clinic',10,'','%s › XS'%P),
 ('Grand Opening XS','IV : Brain Booster',2999,[f'{IV_BB}*1'],'clinic',10,'','%s › XS'%P),
 ('Grand Opening XS','Hutox 50 Units + V-Fat 1 dose',3999,[f'{HUT}*50',f'{VFAT}*1'],'clinic',10,'','%s › XS'%P),
 ('Grand Opening XS','Lumie Glow 3 cc',3999,[f'{GLOW}*3'],'clinic',10,'','%s › XS'%P),
 ('Grand Opening XS','Lumie Fat Burn (IV)',3999,[f'{FB}*1'],'clinic',10,'ไฟล์มีอีก 2 ราคา 5,999','%s › XS'%P),
 # Grand Opening S
 ('Grand Opening S','Botox Hutox 100 Units',5999,[f'{HUT}*100'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','Yvoire Filler 1 cc',5999,[f'{YV}*1'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','PN Integration 1 Syringe (2 cc)',5999,[f'{PN}*1'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','V-Fat 1 ขวด',5999,[f'{VFAT}*1'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','I-Fat (Aqualyx) 1 vial',5999,[f'{AQ}*1'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','Ultraformer MPT 4D Lift 150 Shots',5999,[f'{MPT}*150'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','Volnewmer 150 Shots',5999,[f'{VOL}*150'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','Set ผิว Skin Glow — Glow Code 3 cc + White Complex 3 cc',5999,[f'{GLOW}*3',f'{WC}*3'],'clinic',10,'P&L ในไฟล์คิด Glow 0 cc ราคา 4,900 — ใช้ตามชื่อแพ็กเกจ','%s › S'%P),
 ('Grand Opening S','Pepper Glow — Fusion Glow 1 Dose',5999,[f'{FUS}*1'],'clinic',10,'','%s › S'%P),
 ('Grand Opening S','Skin Bright (Bubble Shot) + Celline HA',5999,[f'{SB}*1'],'clinic',10,'ไฟล์ไม่มีต้นทุน — ใช้ Reju Shot + ทิป','%s › S'%P),
 # Grand Opening M
 ('Grand Opening M','Combo หน้าเรียว Size M — Hutox 50 + Filler 1 cc + V-Fat 1',9999,[f'{HUT}*50',f'{YV}*1',f'{VFAT}*1'],'clinic',10,'','%s › M'%P),
 ('Grand Opening M','Combo หน้าใส Skin Wow — Hutox 50 + Glow Code 3 cc + PN 1 cc',9999,[f'{HUT}*50',f'{GLOW}*3',f'{PN_H}*1'],'clinic',10,'','%s › M'%P),
 ('Grand Opening M','Ultraformer MPT 4D Lift 300 Shots',9999,[f'{MPT}*300'],'clinic',10,'','%s › M'%P),
 ('Grand Opening M','Volnewmer 300 Shots',9999,[f'{VOL}*300'],'clinic',10,'','%s › M'%P),
 ('Grand Opening M','Titanium Lift All mode + Mask',9999,[f'{TI_ALL}*1',f'{MASK}*1'],'clinic',10,'','%s › M'%P),
 ('Grand Opening M','Ulthera Prime 100 Lines',9999,[f'{UP}*100'],'clinic',10,'','%s › M'%P),
 ('Grand Opening M','Idol Eyes — PN 1 Syringe + Lumie Glow 3 cc',9999,[f'{PN}*1',f'{GLOW}*3'],'clinic',10,'','%s › M (AH28)'%P),
 # Grand Opening L
 ('Grand Opening L','MPT 4D Lift 400 Shots + Hutox 50 Units',14999,[f'{MPT}*400',f'{HUT}*50'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Volnewmer 400 Shots + Hutox 50 Units',14999,[f'{VOL}*400',f'{HUT}*50'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Ulthera Prime 100 Lines + MPT 4D Lift 200 Shots',14999,[f'{UP}*100',f'{MPT}*200'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Ulthera Prime 100 Lines + Volnewmer 200 Shots',14999,[f'{UP}*100',f'{VOL}*200'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Titanium Lift All mode + MPT 4D Lift 200 Shots',14999,[f'{TI_ALL}*1',f'{MPT}*200'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Titanium Lift All mode + Volnewmer 200 Shots',14999,[f'{TI_ALL}*1',f'{VOL}*200'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Combo หน้าเรียว Size L — Hutox 50 + Filler 2 cc',14999,[f'{HUT}*50',f'{YV}*2'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Combo หน้าเรียว Size L — Hutox 100 + Filler 1 cc',14999,[f'{HUT}*100',f'{YV}*1'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Combo หน้าใส Skin Velvet — Potenza + White Complex 3 cc',14999,[f'{POT}*1',f'{WC}*3'],'clinic',10,'','%s › L'%P),
 ('Grand Opening L','Combo หน้าใส Skin Devy — Hutox 50 + PN 2 cc + Glow Code 3 cc',14999,[f'{HUT}*50',f'{PN}*1',f'{GLOW}*3'],'clinic',10,'PN 2 cc = 1 syringe','%s › L'%P),
 ('Grand Opening L','MPT 4D Lift 300 Shots + Volnewmer 200 Shots',14999,[f'{MPT}*300',f'{VOL}*200'],'clinic',10,'แพ็กด่วน','%s › L'%P),
 ('Grand Opening L','MPT 4D Lift 250 Shots + Volnewmer 250 Shots',14999,[f'{MPT}*250',f'{VOL}*250'],'clinic',10,'','%s › L'%P),
 # TikTok (Interlab) — Others 5% ตามไฟล์, ค่าธรรมเนียม TikTok worst case + ITL 3%
 ('TikTok','[TikTok] คูปอง V-Fat ฿9 (ครึ่งขวด)',9,[f'{VFAT}*0.5'],'tiktok',5,'"ยุบด่วน ขายล่อลูกค้า" — 57 ออเดอร์','%s › 1, TikTok'%T),
 ('TikTok','[TikTok] Ultraformer MPT 150 Shots + Hutox 10 Units',3599,[f'{MPT}*150',f'{HUT}*10'],'tiktok',5,'ไฟล์เรียก "Ulthera Prime" แต่คิดต้นทุน MPT 4/shot — ถือเป็น MPT · 76 ออเดอร์','%s › 2'%T),
 ('TikTok','[TikTok] Wegovy 1 shot ฿790',790,['LUM-WG-SHOT-0.25*1'],'tiktok',5,'ชีต 3 ("ดินสอดิ…") ราคา 790 = Wegovy 1 shot ในชีต TikTok · 5 ออเดอร์ — เช็กชื่อจริง','%s › 3, TikTok (W81)'%T),
 ('TikTok','[TikTok] Unnie Eyes — Glow Code 0.5 cc + Therafill 0.25 cc',14999,[f'{GLOW}*0.5',f'{THF}*0.25'],'tiktok',5,'14 ออเดอร์ · ชีต TikTok มี "ปรับสูตร" ราคา 7,499','%s › 4'%T),
 ('TikTok','[TikTok] Unnie Eyes S ปรับสูตร',7499,[f'{GLOW}*0.5',f'{THF}*0.25'],'tiktok',5,'','%s › TikTok (K32)'%T),
 ('TikTok','[TikTok] Botox Hutox 10 Units',999,[f'{HUT}*10'],'tiktok',5,'47 ออเดอร์','%s › 5'%T),
 ('TikTok','[TikTok] Ultraformer MPT 150 Shots',2999,[f'{MPT}*150'],'tiktok',5,'95 ออเดอร์ · Fee Matrix เขียน 100 shots, ชีต 6/TikTok เขียน 150','%s › 6, TikTok'%T),
 ('TikTok','[TikTok] Filler Yvoire 1 cc',5999,[f'{YV}*1'],'tiktok',5,'5 ออเดอร์','%s › 7'%T),
 ('TikTok','[TikTok] Lumie Glow 1.5 cc',2999,[f'{GLOW}*1.5'],'tiktok',5,'1 ออเดอร์','%s › 8'%T),
 ('TikTok','[TikTok] Lumie Glow 1.5 cc ฿1,999',1999,[f'{GLOW}*1.5'],'tiktok',5,'','%s › TikTok (A18)'%T),
 ('TikTok','[TikTok] Lumie White 2.5 cc ฿1,999',1999,[f'{WC}*2.5'],'tiktok',5,'','%s › TikTok (E18)'%T),
 ('TikTok','[TikTok] คุ้มไม่เลือกหน้า ฿99 (Yvoire 1 cc)',99,[f'{YV}*1'],'tiktok',5,'1 ออเดอร์ — ขาดทุนแน่นอน','%s › 9'%T),
 ('TikTok','[TikTok] M-Young (Emyoung) 1 piece',1999,[f'{EMY}*1'],'tiktok',5,'Therapist TF ฿200','%s › M-Young'%T),
 ('TikTok','[TikTok] Lumie Push Blink',999,[f'{QB}*1'],'tiktok',5,'= Quick Blink · ไฟล์ inventory 46, nurse 150','%s › Lumie Push Blink'%T),
 ('TikTok','[TikTok] Mounjaro 2.5 mg 1 shot',1999,['LUM-MJ-SHOT-2.5*1'],'tiktok',5,'','%s › Mounjaro 1 Shot'%T),
 ('TikTok','[TikTok] Wegovy 1 mg 1 shot ฿632 (ไม่ได้ขอ)',632,['LUM-WG-SHOT-1*1'],'tiktok',10,'Others 10% ตามไฟล์','%s › TikTok (O81)'%T),
 ('TikTok','[TikTok] Wegovy 1 shot + V-Fat 2 ขวด',3000,['LUM-WG-SHOT-0.25*1',f'{VFAT}*2'],'tiktok',10,'ไฟล์ไม่คิดค่า TikTok ในบล็อกนี้','%s › TikTok (AA81)'%T),
 ('TikTok','[TikTok] Volnewmer 100 Shots ฿3,999',3999,[f'{VOL}*100'],'tiktok',10,'Others 10% ตามไฟล์','%s › Volnewmer'%T),
 ('TikTok','[TikTok] Volnewmer 100 Shots ฿4,999',4999,[f'{VOL}*100'],'tiktok',10,'','%s › Volnewmer (A24)'%T),
 ('TikTok','[TikTok] Volnewmer 300 Shots',13900,[f'{VOL}*300'],'tiktok',10,'','%s › Volnewmer'%T),
 ('TikTok','[TikTok] Volnewmer 400 Shots',9999,[f'{VOL}*400'],'tiktok',10,'','%s › Volnewmer'%T),
 ('TikTok','[TikTok] Volnewmer "ขายดี" ฿3,790',3790,[f'{VOL}*100'],'tiktok',10,'ชีต TikTok AB99 — สมมติ 100 shots','%s › TikTok (AB99)'%T),
 ('TikTok','[TikTok] SO5 แพ็คเล็ก — Volnewmer 100 Shots',1990,[f'{VOL}*100'],'tiktok',5,'','%s › SO5'%T),
 ('TikTok','[TikTok] MPT 400 Shots + Hutox 50 Units',14999,[f'{MPT}*400',f'{HUT}*50'],'tiktok',5,'ชีต TikTok K16 (เรียก Ulthera Prime 400)','%s › TikTok (K16)'%T),
]

CAT_COLS=['code','name','group','subgroup','machine','unit','price','df_pct','df_flat','nurse','therapist_tiers','slc_ref','file_cost','cost_override','cost_note','provisional','source']
PKG_COLS=['pkg_id','cat','name','price','components','channel','othp','note','source','apply']

def main():
    cat=os.path.join(BASE,'lumie_catalog.csv'); pkg=os.path.join(BASE,'lumie_packages.csv')
    if (os.path.exists(cat) or os.path.exists(pkg)) and '--force' not in sys.argv:
        sys.exit('lumie_catalog.csv / lumie_packages.csv มีอยู่แล้ว — seed จะทับ ถ้าตั้งใจให้รัน py lumie_seed.py --force')
    rows=read_tx()
    with open(cat,'w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=CAT_COLS);w.writeheader();[w.writerow(r) for r in rows]
    with open(pkg,'w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=PKG_COLS);w.writeheader()
        for i,(c,n,p,comp,ch,oth,note,src) in enumerate(PK,1):
            w.writerow(dict(pkg_id=f'LUM-{i:03d}',cat=c,name=n,price=p,components=' | '.join(comp),channel=ch,othp=oth,note=note,source=src,apply='Y'))
    print(f'catalog {len(rows)} services · packages {len(PK)}')

if __name__=='__main__': main()
