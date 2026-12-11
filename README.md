# Car Mile web app

เปิดใช้: `python -m http.server 8765` ในโฟลเดอร์นี้ แล้วเข้า http://localhost:8765
(หรืออัปขึ้น GitHub Pages เพื่อใช้บน iPhone — เพิ่มลง Home Screen)

- แท็ปฟอร์ม/Map สร้างจากไฟล์ต้นแบบ (Tahoma, merge, ความกว้าง-สูง, ขอบ, สูตร (A)/(B)) ฝังใน template.js
- Export สะสมทุกสัปดาห์ในไฟล์เดียว; เกิน 30 MB จะลบแท็ปเก่าสุดก่อน
- ประวัติ Export (วัน-เวลา) เก็บในแท็บ "ประวัติ"
- ซิงก์ Firebase: ใส่ config ใน firebase-config.js, เปิด Firestore (default) + Google sign-in,
  Rules ล็อกอีเมลเจ้าของ (ดู skill web-firestore-sync) และเพิ่มโดเมน github.io ใน Authorized domains

## รูปแบบไฟล์ Export (เลือกได้ที่แท็บ Export)
- **Type B · ฟอร์มต้นฉบับ (ค่าเริ่มต้น)** — `xlsx-builder-original.js` + `template-original.js`: ใช้ XML ของชีตฟอร์มต้นฉบับตรง ๆ
  ล็อกชีตเหมือนเดิม สูตรครบ (รวม AB43), comment ช่องลายเซ็น, สเกลพิมพ์ 100% / Map 53% แถว 23.25 — กรอกเฉพาะช่องที่ต้นฉบับปลดล็อกไว้
- **Type A · แบบเดิม** — `xlsx-builder.js` (ExcelJS) เหมือนเวอร์ชันก่อนหน้า

สร้าง template-original.js ใหม่จากไฟล์ต้นฉบับ: `python tools/make_template_original.py "Car Mile Form Company car2.xlsx" tpl.xlsx template-original.js`
เทียบไฟล์ที่ Export กับต้นฉบับ: ใช้ `compare()` ใน `tools/compare.py`
