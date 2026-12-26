# UX Rules

กติกาการออกแบบและพัฒนา UX ของโปรเจกต์นี้:

1. **Thumb-Friendly Primary Actions**
   - ปุ่มสำคัญต้องอยู่โซนล่างของจอ ขนาดไม่ต่ำกว่า `44x44px` กดมือเดียวได้ง่าย

2. **Tabular Numerals for Dynamic Numbers**
   - ตัวเลขที่เปลี่ยนค่าตลอดเวลาต้องใช้ `tabular-nums`

3. **Safe Destructive Actions**
   - ปุ่มลบหรือรีเซ็ตต้องเป็นแบบกดค้าง (Hold-to-confirm) หรือมี Undo เสมอ

4. **Immediate Feedback & Clear States**
   - ทุกการแตะต้องมี Feedback ทันที และต้องมีหน้า Empty/Error State ชัดเจน
