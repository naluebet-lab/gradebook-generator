# เว็บสร้างไฟล์รวมคะแนน–ตัดเกรด

เว็บแอปสำหรับสร้างไฟล์ Excel รวมคะแนน–ตัดเกรด แยกชีตตามห้อง พร้อมสูตรคำนวณและตัดเกรดอัตโนมัติ
ทำงานฝั่งเบราว์เซอร์ล้วน (ไม่มีเซิร์ฟเวอร์ ไม่มีฐานข้อมูล) — ข้อมูลนักเรียนไม่ถูกส่งออกจากเครื่องผู้ใช้เลย

## รันบนเครื่องตัวเอง (dev)

```bash
npm install
npm run dev
```

## Build สำหรับ deploy

```bash
npm run build
```

ไฟล์ที่ build แล้วจะอยู่ในโฟลเดอร์ `dist/` เป็น static site ล้วน ๆ นำไป deploy ที่ไหนก็ได้ที่ host static
site ได้ (Netlify, Vercel, GitHub Pages, Cloudflare Pages ฯลฯ) แล้วแชร์ลิงก์ให้ครูท่านอื่นใช้งานได้ทันที
โดยไม่ต้องติดตั้งอะไรเพิ่มที่เครื่องผู้ใช้

## โครงสร้างโค้ดหลัก

- `src/lib/types.ts` — โครงสร้างข้อมูล config (รายวิชา, หมวดคะแนน, เกณฑ์ตัดเกรด, รายชื่อห้อง)
- `src/lib/csv.ts` — อ่านไฟล์รายชื่อ CSV รองรับทั้ง UTF-8 และ TIS-620/Windows-874 (ไฟล์จาก ศธ.02)
- `src/lib/columns.ts` — คำนวณตำแหน่งคอลัมน์ของแต่ละชีตตามจำนวนหมวด/ช่องคะแนนดิบที่ตั้งค่าไว้
- `src/lib/configSheet.ts`, `gradeBandsSheet.ts`, `roomSheet.ts`, `summarySheet.ts`, `overviewSheet.ts` —
  ตัวสร้างแต่ละชีตในไฟล์ Excel ด้วย [ExcelJS](https://github.com/exceljs/exceljs)
- `src/lib/formulas.ts` — สูตร Excel ที่ใช้ (ใช้ INDEX/MATCH ไม่ใช้ XLOOKUP/FILTER เพื่อความเข้ากันได้กว้าง)
- `src/lib/workbook.ts` — ประกอบทุกชีตเข้าด้วยกันตามลำดับที่กำหนด
- `src/components/` — ฟอร์มกรอกข้อมูลฝั่ง UI

ไฟล์ที่สร้างออกมาใช้สูตร Excel มาตรฐาน เปิดได้ทั้ง Microsoft Excel และ LibreOffice
