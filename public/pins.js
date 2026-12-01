/* pins.js — ผู้ใช้และสิทธิ์ของ SLC Margin Studio (owner 2026-12-01)
   เพิ่ม/ลบผู้ใช้: เพิ่มแถวใน SLC_USERS · pinHash = SHA-256 ของ "slc-margin-studio-2026:<PIN 6 หลัก>"
   สร้าง hash ใหม่ (PowerShell):
     $p="123456"; $b=[Text.Encoding]::UTF8.GetBytes("slc-margin-studio-2026:$p"); ([Security.Cryptography.SHA256]::Create().ComputeHash($b)|%{$_.ToString("x2")}) -join ""
   role: "admin" = ทำได้ทุกอย่าง (มีได้คนเดียว: Veerachai) · "viewer" = ดูแท็บจำลองโปรอย่างเดียว ไม่มีปุ่มบันทึก/ส่งเมล/Export และไม่เขียนอะไรลงเครื่อง
   ⚠ นี่คือการกันหน้าจอ ไม่ใช่ความปลอดภัยจริง: ไฟล์ข้อมูลบน Cloudflare (margin_data.json ฯลฯ) ใครรู้ URL ก็เปิดได้ — ใช้ Cloudflare Access ถ้าต้องการกันจริง */
window.SLC_AUTH_SALT = "slc-margin-studio-2026";
window.SLC_USERS = [
  { name: "Veerachai", role: "admin",  pinHash: "5a76e7d0405ca690e3129becb206778ae709a52baf8a7333b079459bc7347c8b" },
  { name: "Atom",      role: "viewer", pinHash: "26ba69a374824a9d2b3be5658e303bba226c2e296146724c57a30b5d1fe6247e" }
];
