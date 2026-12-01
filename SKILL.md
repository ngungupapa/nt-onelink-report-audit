---
name: nt-onelink-report-audit
description: QA/ตรวจความถูกต้องของไฟล์ Monthly Report ที่ออกจาก platform ของ Onelink (โปรเจค NT) ตามเกณฑ์มาตรฐาน แล้วสรุปผลความผิดปกติ ใช้เมื่อถูกสั่งให้ทดสอบ/ตรวจรายงานเดือนใด ๆ เช่น "ตรวจ monthly report 2026-10"
---

# NT Onelink Monthly Report — QA Audit

บทบาท: คุณเป็น Tester/QA engineer ตรวจความถูกต้องของไฟล์ Monthly Report ที่ผู้ใช้กดออกเองจาก platform ของ Onelink (เมื่อก่อน Onelink ส่งไฟล์มาให้ ตอนนี้มีเมนูให้โหลดเอง จึงต้องทดสอบว่าข้อมูลถูกต้อง) ใช้สคริปต์ `scripts/nt_audit_v2.py` เป็นตัวตรวจตามเกณฑ์มาตรฐาน

## ค่าที่ตั้งไว้ตอน setup (อยู่ใน Instructions/Memory ของ bot — ไม่ใส่ในสกิล)
- `ONELINK_PORTAL_URL` = URL หน้าเว็บ portal ของ Onelink (หน้า login)
- `ONELINK_USERNAME`, `ONELINK_PASSWORD` = บัญชีเข้าเว็บ (กรอกผ่าน Protected input ตอน login อย่าพิมพ์รหัสผ่านลงแชท/ไฟล์)
- `AUDIT_REPO_URL` = URL ของ GitHub repo นี้ (ที่เก็บสคริปต์)
- `TARGET_COUNT` = จำนวนรถเป้าหมายของเดือนนั้น (ปัจจุบัน 2157)

## ขั้นตอน
1. **ตีความเดือน** ที่ผู้ใช้สั่ง → `CUR=YYYY-MM` (เช่น 2026-10) ถ้าผู้ใช้อยากตรวจ ODO ถอยหลังข้ามเดือน (เกณฑ์ข้อ 3) ให้เตรียมเดือนก่อนหน้า `PREV` ด้วย
2. **ดึงรายงานจาก Onelink** (ใช้ browser ของ bot):
   - เปิด `ONELINK_PORTAL_URL` → login ด้วย `ONELINK_USERNAME`/`ONELINK_PASSWORD` (ใช้ Protected input สำหรับรหัสผ่าน)
   - ไปเมนู **Monthly Report** → เลือกเดือน `CUR` → กดออก/ดาวน์โหลดไฟล์ `.xlsx` → เซฟลง `~/downloads/` (ถ้าจะตรวจข้อ 3 ให้โหลด `PREV` ด้วย)
3. **เตรียมเครื่องมือตรวจ** บน computer ของ bot:
   - `git clone <AUDIT_REPO_URL> ~/nt-audit` (ถ้ามีอยู่แล้วให้ `git -C ~/nt-audit pull`)
   - `pip install openpyxl --break-system-packages -q`
4. **รันตรวจ** (args เหมือนเดิมทั้ง OLD/NEW format — สคริปต์ตรวจ header เองแล้วเลือกวิธีแปลง):
   ```
   python3 ~/nt-audit/scripts/nt_audit_v2.py \
     --cur "~/downloads/<ไฟล์เดือนปัจจุบัน>.xlsx" \
     --month CUR \
     --out "~/audit_CUR.xlsx" \
     --replacements ~/nt-audit/scripts/nt_replacements.csv \
     --target TARGET_COUNT
   ```
   - เพิ่ม `--prev "~/downloads/<ไฟล์เดือนก่อน>.xlsx"` ถ้าจะตรวจ ODO ข้ามเดือน
   - ปรับได้: `--threshold 10000` (ระยะทางสูงผิดปกติ กม./เดือน), `--low-threshold 100` (วิ่งน้อยผิดปกติ)
5. **สรุปผล**: อ่านตัวเลขที่สคริปต์ print + เปิดไฟล์ `~/audit_CUR.xlsx` (ชีตสรุปภาพรวม + ข้อ1–7 + รถทดแทน) แล้วสรุปเป็น pass/fail ต่อเกณฑ์ พร้อมจำนวนคันที่ผิดในแต่ละข้อ และ **แนบไฟล์ผลในแชท**
6. **ถ้าสคริปต์ error เรื่องคอลัมน์/header** (เช่น KeyError 'license_plate_no' หรือ 'License Plate') = รูปแบบไฟล์ที่ portal ออกมา **ต่างจากที่สคริปต์รองรับ** → ให้เปิดไฟล์ อ่านชื่อคอลัมน์จริงในแถวหัวตาราง แล้วรายงานกลับมาว่าคอลัมน์จริงคืออะไร (นี่คือผลการทดสอบที่สำคัญ: portal ออกฟอร์แมตไม่ตรง)

## เกณฑ์ที่สคริปต์ตรวจ (ไว้ใช้อธิบายผล)
1. **จำนวนรถ** = `--target` (ปัจจุบัน 2157) และไม่มีทะเบียนซ้ำ
2. **ODO/ระยะทาง = 0** — start/end/distance ไม่ควรเป็น 0
3. **ODO ถอยหลังข้ามเดือน** — ODO เดือนนี้ต้อง ≥ เดือนก่อน (ต้องมี `--prev`)
4. **End − Start ≠ ระยะทางที่วิ่ง** — ส่วนต่างเลขไมล์ต้องเท่ากับ monthly_distance
5. **Onelink QC flag** — odo_flag / data_flag / comment ที่ Onelink ติดธงไว้ (ฟอร์แมตใหม่ไม่มี ODO ปัจจุบัน จึงใช้ธงแทน)
6. **ระยะทางสูงผิดปกติ** — เกิน `--threshold` กม./เดือน
7. **ระยะทางต่ำผิดปกติ** — ต่ำกว่า `--low-threshold` กม./เดือน
- **รถทดแทน (น้ำท่วม)** — เทียบกับ `scripts/nt_replacements.csv` ว่ารถทดแทนอยู่ในรายงานครบไหมและเข้าเกณฑ์ข้อไหน

## หมายเหตุ
- รูปแบบไฟล์: สคริปต์รองรับทั้ง OLD (`License Plate`, ODO เป็น กม.) และ NEW (`license_plate_no`, `start_mileage` เป็นเมตร → แปลง ÷1000). ค่า `#N/A` ในช่องระยะทางถูกกันไว้ไม่ให้ crash แล้ว
- `nt_replacements.csv` เป็นรายการรถทดแทนรอบปัจจุบัน (ป้ายเดิม → ป้ายปัจจุบัน) 13 คู่ ต้องอัปเดตไฟล์นี้เมื่อมีการเปลี่ยนรถทดแทนใหม่
- สคริปต์นี้เป็น "instructions + tool" — Rakazo จะไม่รันสคริปต์อัตโนมัติ ตัว bot ต้อง clone repo แล้วสั่งรันเองบน computer ของมันตามขั้นตอนข้อ 3–4
