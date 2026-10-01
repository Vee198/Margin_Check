# SLC Margin Studio

วิเคราะห์ต้นทุน (COGS) และ Contribution Margin ราย **บริการ** และราย **Type** จาก BOM × ต้นทุนจริง × ยอดขาย Revones
พร้อมเครื่องมือ **จำลองโปรโมชั่น** (ปรับจำนวน/ราคา → เห็น CM ทันที)

## เริ่มใช้เร็วสุด
เปิดไฟล์ `dist\SLC_Margin_Studio.html` ได้เลย (ดับเบิลคลิก — ข้อมูลฝังในไฟล์ ไม่ต้องต่อเน็ต)

## อัปเดตข้อมูลใหม่
วางไฟล์ 3 ตัวไว้ในโฟลเดอร์นี้ (ชื่อขึ้นต้นเดิมได้ ระบบหาให้เอง):
- `*FinalBom*.xlsx` — BOM
- `Q2 … Peak*.xlsx` — Unit Cost master
- `3_JO_Inventory_Detail_JO*.xlsx` — ต้นทุนเบิกจริงต่อ JO

และให้มี Revones export ที่ `..\Rental\data\Jo_Master_data.parquet` (หรือ sidecar `.csvparts`)

แล้วรันใน PowerShell:
```powershell
.\RUN.bat
```
จะสร้าง `public\margin_data.json` + `dist\SLC_Margin_Studio.html` ใหม่

## 3 แท็บในแอป
1. **ภาพรวมราย Type** — Type ไหน margin ดี/ไม่ดี (ถ่วงน้ำหนักด้วยรายได้จริง) + รายการที่ต้องรีวิวหน่วยนับ
2. **รายบริการ** — ค้นหา/กรอง/จัดเรียงทุกบริการ คลิกดูโครงสร้างต้นทุน + BOM รายตัว
3. **จำลองโปรโมชั่น** — สร้างแพ็กเกจ ปรับจำนวน (เช่น 50→100 cc) ตั้งราคา ดู CM แบบ waterfall ทันที

## Deploy (เว็บ, ทำเหมือนโปรเจกต์ Rental)
```powershell
wrangler pages deploy public --project-name slc-margin-studio
```

ดูรายละเอียดวิธีคิดและโครงสร้างข้อมูลใน `CLAUDE.md`
