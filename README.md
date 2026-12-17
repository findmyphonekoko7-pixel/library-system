# ระบบยืม-คืนหนังสือ (Google Apps Script + Google Sheets)

![ER-Diagram](ER-Diagram.png)

## ติดตั้ง
1. สร้าง Google Sheet แล้วเปิด Extensions > Apps Script
2. วางโค้ดจาก `Code.gs` และสร้างไฟล์ HTML ชื่อ `Index` แล้ววางโค้ดจาก `Index.html`
3. รันฟังก์ชัน `setup` หนึ่งครั้ง เพื่อสร้างตาราง Users, Books, Loans
4. Deploy > New deployment > Web app

## ความสามารถ
- สมาชิก: สมัคร เข้าสู่ระบบ ดูรายการและสถานะหนังสือ ยืม คืน ดูประวัติ
- ผู้ดูแลระบบ: เข้าสู่ระบบ ดูสมาชิก เพิ่มหนังสือ ดูหนังสือที่ถูกยืม

รหัสผ่านตัวอย่างใน `setup` ใช้ทดสอบเท่านั้น ควรเปลี่ยนก่อนใช้งานจริง
