# คลัง CPN

แอปตรวจนับคลัง: https://amorn-nice.github.io/cpn-scanner/

- `index.html` แอปหน้าเดียว (ตรวจนับด้วยกล้อง / ตัดตามงาน / หาไม่เจอ / ของเกิน / นำเข้าไฟล์เดือนใหม่)
- `enrich.js` สคริปต์ที่ปุ่มบุ๊กมาร์กโหลดไปรันในหน้า CRM เพื่อเช็ค STRF/WO แล้วเขียนลงชีต
- `sync.js` บุ๊กมาร์กเช็คสถานะใบ STRF ที่รอ Approve จาก CRM แล้วเขียนลงชีต
- `HANDOFF.md` สถานะงานและวิธีทำต่อจากเครื่องอื่น
- `apps-script/Code.gs` โค้ดฐานข้อมูล วางใน Google Sheet > Extensions > Apps Script

ข้อมูลคลังทั้งหมดอยู่ใน Google Sheet ของเจ้าของเท่านั้น repo นี้ไม่มีข้อมูลคลัง
