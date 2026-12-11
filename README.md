# คลัง CPN

แอปตรวจนับคลัง: https://amorn-nice.github.io/cpn-scanner/

- `index.html` แอปหน้าเดียว (ตรวจนับด้วยกล้อง / ตัดตามงาน / หาไม่เจอ / ของเกิน / นำเข้าไฟล์เดือนใหม่)
- งานใน CRM ทั้งหมด (เช็คผล CRM ของรอบ, ตัดของ, เช็คสถานะ STRF, รับของเข้า, คืนของ, ติดตั้งลูกค้า) ทำโดยชีต (`apps-script/Code.gs`) ล็อกอิน CRM เองด้วย CRM_USER / CRM_PASS ใน Script Properties ไม่ใช้บุ๊กมาร์กแล้ว (appsscript.json ต้องมี oauthScopes ตามไฟล์ใน repo)
- แท็บ "คืนของ": คืนของจากลูกค้ากลับคลังกลาง เปิดใบ STRF ใน WO ของงาน, Approve ครั้งแรก, ใส่ของ และเช็คสถานะ
- แท็บ "ติดตั้งลูกค้า": หน้างานสแกน SN + VPN กดปุ่มเดียว ชีตเปิดใบ STRF CPN1 → ASSET@Customer ใน WO ของงาน (WO ประเภท New Installation ก่อน แล้วค่อย New Link Main) ใส่ของ Reason Install
- `HANDOFF.md` สถานะงานและวิธีทำต่อจากเครื่องอื่น
- `apps-script/Code.gs` โค้ดฐานข้อมูล วางใน Google Sheet > Extensions > Apps Script

ข้อมูลคลังทั้งหมดอยู่ใน Google Sheet ของเจ้าของเท่านั้น repo นี้ไม่มีข้อมูลคลัง
