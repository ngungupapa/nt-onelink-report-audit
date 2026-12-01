# nt-onelink-report-audit (Rakazo skill)

สกิลสำหรับ QA bot ใน Rakazo — ให้ bot ล็อกอินเว็บ Onelink, โหลด Monthly Report, แล้วตรวจความถูกต้องตามเกณฑ์มาตรฐานของโปรเจค NT

## โครงสร้าง
```
SKILL.md                      ← ตัวสกิล (Rakazo import อันนี้)
scripts/nt_audit_v2.py        ← สคริปต์ตรวจ (รองรับ OLD/NEW format, กัน #N/A แล้ว)
scripts/nt_replacements.csv   ← รายการรถทดแทนรอบปัจจุบัน 13 คู่ (ป้ายเดิม,ป้ายปัจจุบัน)
```

## วิธี push ขึ้น GitHub ส่วนตัว (por.aekapot@gmail.com)
สร้าง repo ว่างชื่อ `nt-onelink-report-audit` บน GitHub ก่อน แล้วรันในโฟลเดอร์นี้:
```
git init
git add .
git commit -m "NT Onelink monthly report QA audit skill"
git branch -M main
git remote add origin https://github.com/<your-username>/nt-onelink-report-audit.git
git push -u origin main
```

## วิธี import เข้า Rakazo
1. เมนูรูปโปรไฟล์ (มุมล่างซ้าย) → **Skills** → **Skills library** → **From GitHub**
2. วาง URL ของ repo นี้ → **Preview** → ตรวจว่าชื่อ/คำอธิบายถูก → **Add**
3. ถ้า Preview อ่าน frontmatter ไม่ได้ ให้ลองชี้ไปที่โฟลเดอร์ที่มี SKILL.md โดยตรง หรือใช้ **New skill** วางเนื้อหาเอง (ชื่อ/คำอธิบาย/ขั้นตอน)

## ตั้งค่าตอน setup bot (ไม่ใส่รหัสผ่านในสกิล)
ใส่ค่าพวกนี้ในช่อง **Instructions** ของ bot (คลิกชื่อ bot → Advanced → Instructions) หรือใน Memory:
- ONELINK_PORTAL_URL = URL หน้า login ของ Onelink
- ONELINK_USERNAME / ONELINK_PASSWORD = บัญชีเข้าเว็บ (รหัสผ่านให้กรอกผ่าน Protected input ตอน login)
- AUDIT_REPO_URL = URL ของ repo นี้
- TARGET_COUNT = 2157
