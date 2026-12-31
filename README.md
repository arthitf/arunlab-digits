# Arunlab แปลงเลข

แอดออน Microsoft Word สำหรับแปลงเลขไทยและเลขอารบิก จัดทำโดย อาทิตย์ ฟิเชอร์ (Arthit Fischer)

## นำขึ้น GitHub Pages

1. สร้าง repository แบบ Public ชื่อ `arunlab-digits` ในบัญชี `arthitf`
2. อัปโหลดทุกไฟล์ในโฟลเดอร์นี้ รวมโฟลเดอร์ `assets`
3. Settings → Pages → Deploy from a branch → `main` / `(root)` → Save
4. เปิด https://arthitf.github.io/arunlab-digits/ ต้องเห็นหน้าวิธีติดตั้ง

ถ้าใช้ชื่อ repository หรือที่อยู่อื่น ต้องแก้ URL ทุกแห่งใน `manifest.xml` และลิงก์ Issues ใน `index.html`

## ทดสอบใน Word บนเว็บ

Home → Add-ins → More Add-ins → MY ADD-INS → Manage My Add-ins → Upload My Add-in → เลือก `manifest.xml`

ทดสอบกับสำเนาเอกสารที่มี: เนื้อหา ตาราง หัวกระดาษ ท้ายกระดาษ เชิงอรรถ ลิงก์ ตัวยก และเลขหน้า

## ไฟล์หลัก

| ไฟล์ | หน้าที่ |
|---|---|
| `manifest.xml` | บอก Word ว่ามีปุ่มอะไร และโหลดหน้าเว็บจากที่ใด |
| `digits.js` | ตรรกะแปลงเลขทั้งหมด |
| `commands.html` `commands.js` | ปุ่มบน Ribbon |
| `taskpane.html` `taskpane.js` | แผงด้านข้าง |
| `privacy.html` | นโยบายความเป็นส่วนตัว |

## ทดสอบโค้ด

`node tests/test.js` ทดสอบตรรกะกับ Word จำลอง (ไม่ใช่ Word จริง)
