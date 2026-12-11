# ทำต่อจากเครื่องอื่น (สถานะงาน ณ 11 ธ.ค. 2569)

ไฟล์นี้อยู่ใน repo สาธารณะ จึงไม่มีข้อมูลคลัง (Serial, เลข STRF, ชื่อลูกค้า)
ข้อมูลพวกนั้นอยู่ใน Google Sheet ของเจ้าของ และในโปรเจกต์ Claude "CRM Work"

## เปิดทำต่อจากเครื่องไหนก็ได้
1. เปิด claude.ai ด้วยบัญชีเดิม เข้าโปรเจกต์ "CRM Work" แล้วเปิดเธรด "Help run CPN warehouse tasks"
   (ประวัติ ความจำโปรเจกต์ และไฟล์ผลลัพธ์อยู่ในโปรเจกต์ ใช้ได้ทุกเครื่อง)
2. ถ้าจะให้ Claude อ่าน/ทำใน CRM ต้องใช้แอป Claude บนคอม (เบราว์เซอร์ในตัว) แล้วล็อกอิน CRM เองในนั้น
   CRM: http://203.151.143.173:8080/app/index.php ต้องเข้าถึงได้จากเครือข่ายของเครื่องนั้น
3. แอปตรวจนับ: https://amorn-nice.github.io/cpn-scanner/ ใส่ลิงก์ Web app (/exec), PIN และชื่อในแท็บตั้งค่า ครั้งเดียวต่อเครื่อง
4. ไฟล์ในไดรฟ์ D: ของเครื่องที่ทำงานเข้าไม่ได้จากบ้าน ใช้ Google Sheet ของรอบนั้นแทน
5. แก้โค้ด: git clone https://github.com/AMORN-nice/cpn-scanner แก้แล้ว push ที่ main แล้ว GitHub Pages จะอัปเดตเองภายในไม่กี่นาที

## ไฟล์ใน repo
- index.html  แอป (ตรวจนับ / ตัดตามงาน / รอ Approve / หาไม่เจอ / ของเกิน / นำเข้าเดือนใหม่ / ตั้งค่า)
- enrich.js   บุ๊กมาร์ก "เช็ค CRM → ชีต" ค้น Serial ใน CRM แล้วเขียนผล STRF/WO/SO ลงชีต (อ่าน CRM อย่างเดียว)
- sync.js     บุ๊กมาร์ก "เช็คสถานะ STRF" อ่านสถานะใบ STRF ที่รอ Approve จาก CRM แล้วเขียนลงชีต (อ่าน CRM อย่างเดียว)
- apps-script/Code.gs  ฐานข้อมูลบน Google Sheet (ชีต รอบนับ / รายการ / บันทึก)

## ค้างอยู่
- Apps Script ใน Sheet ต้องอัปเดตเป็น Code.gs ล่าสุด (หรือแก้บรรทัดที่ขึ้นต้นด้วย `if ([` ให้มี
  'dest','cutwo','cutstrf','apv','cutreq','strfst','strfid') แล้ว Deploy > Manage deployments > ดินสอ > New version
  ถ้าแทนทั้งไฟล์ อย่าลืมใส่ PIN เดิมที่บรรทัด `const PIN`
- ชีตยังขาดผล CRM บางตัว: แท็บนำเข้าเดือนใหม่ > "นำเข้าผลเช็ค CRM จากไฟล์ Excel" ด้วยไฟล์ผลเช็คของรอบนี้
- ปุ่ม "ตัดของเลย" ตอนนี้แค่บันทึกคำสั่งไว้ในชีต ส่วนที่ไปทำใน CRM อัตโนมัติยังไม่ได้สร้าง
  ต้องสอนงาน Node ก่อน และให้ Claude ดูเมนู Options ตอนใบ STRF ยังเป็น Initial (ปุ่ม approve ครั้งแรก)
- ยังไม่ได้สอน: ตรวจของ, รับของเข้า

## ขั้นตอนตัดของที่สอนแล้ว (งานลูกค้า มี WO+SO)
1. Workorders > ค้น WO > เปิด (ถ้ามีแต่ SO ให้เปิด SO แล้วเลือก WO ที่เป็น new link main)
2. กล่อง Stock Transfers > Create
3. SAP Transfer Type = ASSET_STRF_Between_StorageLocation, From = CPN1-คลังชุมพร, To = ASSET@Customer,
   Description = ติดตั้งปลายทาง, ใส่ Requestor และผู้ตรวจ/ยืนยัน/ตรวจสอบ/อนุมัติ > Save
4. เปิดใบ STRF > Options > approve 1 ครั้ง (Initial → Pending Checks)
5. กล่อง Stock Transfer Items > Create > ปุ่ม + ที่ Items In Warehouse > ค้น Serial > คลิกแถว
   > Reason = Install, Supplied = 1, Received = 1 > Save (ทำซ้ำทีละ Serial)
6. ผู้อนุมัติแต่ละคน approve ต่อจนสถานะเป็น Approved
- ของที่ไม่มี WO/SO: สร้าง STRF จากเมนู Stock Transfer โดยตรง ต้องระบุ Node หรือที่อยู่ปลายทาง (รายละเอียดยังไม่ได้สอน)
- WO ที่ไม่มี SO: เปิด STRF ใน WO นั้นได้เลย

## กติกา
- ห้ามบันทึก/ส่ง/ตัด/รับของใน CRM ในขั้นตอนที่ยังไม่ได้สอนและยังไม่ได้รับอนุญาต
- ห้ามส่ง PIN ในแชท
- repo นี้ห้ามมีข้อมูลคลัง
