# ระบบอบรมออนไลน์ | Chiang Mai Thailand by UTMB

เว็บแอพสำหรับอบรมออนไลน์แบบบังคับดูวิดีโอ (Single-file HTML + Tailwind CSS + Vanilla JS) เชื่อมต่อ Google Apps Script และ Google Sheets

## ไฟล์ในโปรเจกต์
- `index.html` — หน้าเว็บหลัก (ผู้เรียน + ระบบกันโกง + ลงทะเบียน/เข้าสู่ระบบ + หน้า Admin + Backup)
- `Code.gs` — โค้ด Google Apps Script สำหรับวางใน Google Sheets (`doPost` / `doGet`)

## การเปิดใช้งานผ่าน GitHub Pages
1. อัปโหลดโปรเจกต์ขึ้น GitHub Repository
2. ไปที่ **Settings > Pages**
3. เลือก **Source**: `Deploy from a branch` และ **Branch**: `main` (`/ (root)`) แล้วกด **Save**
4. เปิดใช้งานผ่านลิงก์ `https://<username>.github.io/<repo-name>/`
