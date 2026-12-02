# Car Mile web app

เปิดใช้: `python -m http.server 8765` ในโฟลเดอร์นี้ แล้วเข้า http://localhost:8765
(หรืออัปขึ้น GitHub Pages เพื่อใช้บน iPhone — เพิ่มลง Home Screen)

- แท็ปฟอร์ม/Map สร้างจากไฟล์ต้นแบบ (Tahoma, merge, ความกว้าง-สูง, ขอบ, สูตร (A)/(B)) ฝังใน template.js
- Export สะสมทุกสัปดาห์ในไฟล์เดียว; เกิน 30 MB จะลบแท็ปเก่าสุดก่อน
- ประวัติ Export (วัน-เวลา) เก็บในแท็บ "ประวัติ"
- ซิงก์ Firebase: ใส่ config ใน firebase-config.js, เปิด Firestore (default) + Google sign-in,
  Rules ล็อกอีเมลเจ้าของ (ดู skill web-firestore-sync) และเพิ่มโดเมน github.io ใน Authorized domains
