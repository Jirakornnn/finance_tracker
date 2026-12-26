# MoneyNote — โปรแกรมจดรายรับรายจ่าย

เว็บแอปบันทึกการเงินส่วนบุคคล พัฒนาด้วย Python และ Flask มีระบบสมาชิก แดชบอร์ด กราฟรายเดือน ค้นหา/กรองรายการ แก้ไข/ลบ และส่งออก Excel

> **บัญชีทดลอง:** `demo` / `Demo1234!` — มีข้อมูลตัวอย่างย้อนหลัง 3 เดือน ใช้เพื่อทดลองเท่านั้น ห้ามใส่ข้อมูลส่วนตัวหรือข้อมูลทางการเงินจริง

## ภาพหน้าจอ

![MoneyNote dashboard preview](docs/dashboard-preview.svg)

ภาพนี้เป็นภาพตัวอย่างหน้าตา Dashboard ที่จัดทำไว้ประกอบ README ไม่ใช่ภาพถ่ายจากการรันแอปจริง

## ความสามารถ

- สมัครสมาชิก เข้าสู่ระบบ และออกจากระบบ
- รหัสผ่านจัดเก็บด้วย Werkzeug password hashing ไม่เก็บเป็นข้อความธรรมดา
- ข้อมูลธุรกรรมทุกคำสั่งผูกกับ `user_id` ของ session ผู้ใช้ รวมถึงการแก้ไขและลบ
- เพิ่มรายรับ/รายจ่าย พร้อมหมวดหมู่ วันที่ รายละเอียด และจำนวนเงิน
- แสดงยอดรวมรายรับ รายจ่าย และยอดคงเหลือ
- กราฟเปรียบเทียบรายรับ/รายจ่ายรายเดือนด้วย Chart.js
- ค้นหาและกรองตามคำค้น ประเภท หมวดหมู่ และช่วงวันที่
- แก้ไขและลบรายการ พร้อมยืนยันก่อนลบ
- ส่งออกรายการที่กรองอยู่เป็นไฟล์ Excel (.xlsx)
- สร้างบัญชีเดโมและข้อมูลตัวอย่าง 3 เดือนอัตโนมัติเมื่อสร้างฐานข้อมูลครั้งแรก
- ป้องกัน CSRF สำหรับคำขอ POST

## เทคโนโลยี

- Python 3.10+
- Flask
- SQLite
- Werkzeug Security
- openpyxl
- Chart.js
- HTML, CSS, JavaScript
- Gunicorn สำหรับ production บน Linux

## รันบนเครื่องตัวเอง (Windows)

```powershell
# 1) เข้าโฟลเดอร์โปรเจกต์
cd finance_tracker

# 2) สร้าง virtual environment (แนะนำ)
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 3) ติดตั้ง dependencies
python -m pip install -r requirements.txt

# 4) เริ่มเว็บ
python app.py
```

เปิด `http://127.0.0.1:5000` ในเบราว์เซอร์

หาก PowerShell ไม่อนุญาตให้ activate venv สามารถข้ามขั้นตอน activate แล้วใช้ `python -m pip install -r requirements.txt` ได้

## บัญชีทดลอง

- Username: `demo`
- Password: `Demo1234!`

ข้อมูลตัวอย่างสร้างเพียงครั้งแรกเท่านั้นเมื่อบัญชี demo ยังไม่มีอยู่ หากต้องการเริ่มฐานข้อมูลใหม่ ให้หยุดเซิร์ฟเวอร์และลบ `finance.db` ก่อนรันใหม่ (การลบนี้จะลบข้อมูลทั้งหมดในฐานข้อมูล)

## อัปโหลดขึ้น GitHub

สร้าง repository ใหม่บน GitHub แล้วรันคำสั่งจากโฟลเดอร์โปรเจกต์:

```bash
git init
git add .
git commit -m "Initial MoneyNote release"
git branch -M main
git remote add origin https://github.com/YOUR-USERNAME/MoneyNote.git
git push -u origin main
```

อย่า commit ไฟล์ฐานข้อมูล `finance.db`, secret key หรือข้อมูลส่วนตัวลง GitHub

## Deploy ออนไลน์ด้วย Render

มีไฟล์ `render.yaml` และ `Procfile` เตรียมไว้สำหรับ Render:

1. Push โปรเจกต์ขึ้น GitHub
2. เข้า Render แล้วเลือก **New + → Blueprint**
3. เชื่อม repository นี้และให้ Render อ่าน `render.yaml`
4. ตรวจสอบ environment variables และ deploy
5. ใช้ URL ที่ Render สร้างให้เพื่อเปิดเว็บ

`render.yaml` กำหนด persistent disk ที่ `/var/data` และเก็บ SQLite ที่ `/var/data/finance.db` เพื่อให้ข้อมูลคงอยู่หลัง deploy ใหม่ ทั้งนี้ persistent disk อาจมีค่าใช้จ่ายและขึ้นกับแพ็กเกจ/ความพร้อมให้บริการของ Render

สำหรับ production ต้องมี `SECRET_KEY` ที่คาดเดายาก และเปิด `COOKIE_SECURE=1` เมื่อใช้ HTTPS (ไฟล์ Blueprint ตั้งค่า `SECRET_KEY` แบบ generateValue ไว้แล้ว)

## หมายเหตุด้านความปลอดภัยและข้อจำกัด

- การแยกข้อมูลทำในระดับ query โดยใช้ `user_id` จาก session และทุกการแก้ไข/ลบต้องตรงกับเจ้าของรายการ
- รหัสผ่าน hash ด้วย Werkzeug; session cookie ตั้งค่า HttpOnly และ SameSite=Lax
- ใช้ HTTPS ใน production และอย่าเผยแพร่ฐานข้อมูลหรือรหัสผ่านบัญชีเดโมที่นำไปใช้จริง
- บัญชีเดโมเป็นบัญชีสาธารณะและข้อมูลสามารถถูกแก้ไข/ลบโดยผู้ทดลองคนอื่นได้
- Chart.js และ Google Fonts โหลดผ่าน CDN จึงต้องมีอินเทอร์เน็ตเพื่อโหลดส่วนเหล่านั้น
- SQLite + persistent disk เหมาะกับเดโมหรือแอปขนาดเล็ก หากมีผู้ใช้พร้อมกันจำนวนมากควรย้ายไป PostgreSQL

## อัปเดต UX v4

- ตารางประวัติแบ่งหน้าอัตโนมัติ หน้าละ 10 รายการ พร้อมปุ่มก่อนหน้า/ถัดไป
- ตัวกรองเดือน (พ.ศ.) ใช้กรองยอดรวมบน Dashboard และกราฟวงกลมรายจ่ายตามหมวดหมู่
- ปรับฟอร์มและตัวกรองให้เรียงเป็นคอลัมน์บนมือถือ ลดการล้นจอ
- ตารางประวัติบนมือถือเลื่อนแนวนอนได้ เพื่อคงคอลัมน์และปุ่มจัดการรายการให้ครบ

หมายเหตุ: กราฟแท่งรายรับ-รายจ่ายยังแสดงแนวโน้มทุกเดือนเพื่อให้เปรียบเทียบย้อนหลังได้ ส่วนกราฟวงกลมและยอดรวมจะเปลี่ยนตามเดือนที่เลือก
