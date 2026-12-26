# จดไว (Quick Slip & Expense Logger)

เว็บแอปจดบันทึกรายรับ-รายจ่าย แนบสลิปด่วน และติดตามหนี้ค้างชำระ ออกแบบสำหรับใช้งานมือเดียวบนมือถือแนวตั้ง ทำงานแบบ **Offline-first** (Pure HTML + CSS + Vanilla JS) และรองรับการติดตั้งผ่าน **Safari Add to Home Screen (PWA)**

## ความสามารถหลัก

- **จดด่วนในไม่กี่วินาที:** เปิดแอปมาพร้อม Custom Numpad โซนล่างทันที ไม่ต้องรอคีย์บอร์ดมือถือเด้งบังจอ
- **โยนสลิปทิ้งไว้ก่อนได้:** แนบรูปสลิป (บีบอัดขนาดอัตโนมัติในเครื่อง) แล้วกดบันทึกทันทีโดยติดป้าย `รอใส่ยอด` ไว้กลับมาเติมทีหลังได้
- **ติดตามหนี้ค้างชำระ:** แยกฝั่ง `เราต้องจ่าย (ค้างเขา)` และ `รอรับคืน (เขาค้างเรา)` พร้อมวันครบกำหนด แจ้งเตือนเลยกำหนด ทยอยจ่าย/ปิดยอดพร้อมแถบความคืบหน้า และเชื่อมบันทึกลงรายรับ-รายจ่ายอัตโนมัติ
- **ธีมสว่าง / ธีมมืด (Light / Dark):** สลับใช้งานตามช่วงวันได้ทันทีและจำค่าไว้โดยไม่เกิดจอขาววาบ
- **สำรองและนำเข้าข้อมูล:** ส่งออกเป็น `.json` (ครบทุกรายการ รูปสลิป และหนี้ค้างชำระ) หรือ `.csv` (เปิดใน Excel/Google Sheets) และนำเข้าแบบผสาน (Merge) หรือเขียนทับทั้งหมดได้
- **ออกแบบตามกติกา UX ([UX_RULES.md](UX_RULES.md)):**
  - ปุ่มสำคัญอยู่โซนล่าง ขนาดไม่ต่ำกว่า `44×44px`
  - ตัวเลขที่เปลี่ยนค่าใช้ `tabular-nums`
  - การลบ/ชำระมีปุ่ม **Undo (5 วิ)** และการล้างข้อมูล/เขียนทับใช้ **Hold-to-confirm (1.5 วิ)**
  - มี Feedback ทันที พร้อม Empty State และ Error State ชัดเจน

## โครงสร้างไฟล์

```text
.
├── index.html          # โครงสร้างหน้าจอทั้งหมด + Safari PWA meta tags
├── styles.css          # สไตล์ Mobile-first, Thumb Zone และธีม Light/Dark
├── db.js               # IndexedDB, บีบอัดภาพสลิป, Export/Import JSON & CSV
├── app.js              # ตรรกะแอป, Custom Numpad, Debt Tracker, Undo & Hold-to-confirm
├── manifest.json       # Web App Manifest สำหรับ PWA
├── sw.js               # Service Worker สำหรับแคชใช้งานออฟไลน์
├── icons/              # ไอคอน PNG สำหรับ iOS Safari และ PWA
├── UX_RULES.md         # กติกาการออกแบบ UX ของโปรเจกต์
└── .nojekyll           # ปิดการประมวลผล Jekyll บน GitHub Pages
```

## การเปิดใช้งานผ่าน GitHub Pages (HTTPS) และ Safari Add to Home Screen

1. Push โปรเจกต์นี้ขึ้น Repository บน GitHub (branch `main`)
2. ไปที่ **Settings → Pages** ใน Repository ของคุณ
3. เลือก Source เป็น **Deploy from a branch** → เลือก branch `main` และโฟลเดอร์ `/ (root)` แล้วกด **Save**
4. นำลิงก์ `https://<username>.github.io/<repo-name>/` ไปเปิดใน **Safari** บน iPhone
5. กดปุ่ม **แชร์ (Share)** → **เพิ่มไปยังหน้าจอโฮม (Add to Home Screen)** เพื่อใช้งานเต็มจอแบบแอปและออฟไลน์ได้ทันที
