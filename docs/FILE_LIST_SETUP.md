# ใช้หน้าเว็บค้นหากับ OneDrive โดยไม่ต้องมี App จาก IT (ไฟล์รายการ Excel)

ใช้เมื่อ **ยังไม่ได้ Tenant ID / Client ID / Client secret** และ **รัน CMD / PowerShell บนเครื่องไม่ได้**

```
Excel บนเครื่อง (Power Query ใช้บัญชีบริษัทของคุณเอง)
   └─ รายการไฟล์ใน 3 CONTROL DRAWINGS → บันทึกเป็น .xlsx ใน OneDrive (หรือ Google Drive)
        └─ Apps Script อ่านไฟล์นี้ทุกรอบ sync → หน้าเว็บค้นหา
              └─ ผู้ใช้กด เปิดดู / ดาวน์โหลด → ไปที่ไฟล์จริงใน OneDrive (ลิงก์ Can view)
```

| | |
|---|---|
| ต้องมี | Excel บนเครื่อง (Microsoft 365 / 2016 ขึ้นไป — Excel บนเว็บสร้างไฟล์นี้ไม่ได้) · บัญชี Google ที่ติดตั้งระบบ |
| ไม่ต้องมี | App ใน Entra ID, CMD, PowerShell, โปรแกรมเพิ่ม |
| ค้นได้จาก | ชื่อไฟล์, ชื่อโฟลเดอร์ (เลขโปรเจกต์), Rev — **ไม่ค้นเนื้อหาในไฟล์** |
| อัปเดตข้อมูล | ด้วยมือ: เปิด Excel → Refresh All (ไฟล์ใน OneDrive บันทึกเองด้วย AutoSave) — เช่น สัปดาห์ละครั้ง หรือเมื่อมีแบบใหม่ |

---

## 1. สร้างไฟล์รายการด้วย Excel (ครั้งแรกครั้งเดียว ~5 นาที)

1. เปิด Excel → **Blank workbook**
2. **Data → Get Data → From File → From SharePoint Folder**
3. Site URL ใส่ **แค่ถึงชื่อบัญชี** (ไม่ต้องใส่โฟลเดอร์):
   ```
   https://daihenelectric-my.sharepoint.com/personal/premwit_daihen_co_th
   ```
4. ถ้าถามวิธี login → เลือก **Microsoft account / Organizational account** → **Sign in** ด้วย @daihen.co.th → **Connect**
5. หน้าตัวอย่างข้อมูล → กด **Transform Data** (ไม่ใช่ Load)
6. ใน Power Query Editor:
   - คอลัมน์ **Folder Path** → กดลูกศร ▾ → **Text Filters → Contains** → พิมพ์ `3 CONTROL DRAWINGS` → OK
   - กด Ctrl ค้างแล้วคลิกหัวคอลัมน์ **Name**, **Extension**, **Date modified**, **Folder Path** → คลิกขวา → **Remove Other Columns**
   - (ไม่บังคับ) ถ้าอยากเห็นขนาดไฟล์: ก่อนลบคอลัมน์ ให้ขยายคอลัมน์ **Attributes** (ปุ่ม ⇄ ที่หัวคอลัมน์) → เลือก **Size** แล้วเก็บไว้ด้วย
7. **Home → Close & Load** → ได้ตารางรายการไฟล์ใน sheet
8. **บันทึก** เป็น `.xlsx` เช่น `control-drawings-list.xlsx`

> ทางเลือก: ถ้าเครื่อง sync โฟลเดอร์ `3 CONTROL DRAWINGS` ไว้แล้ว ใช้ **Data → Get Data → From File → From Folder** แล้วเลือกโฟลเดอร์นั้นแทนข้อ 2–4 ได้ (ขั้นตอนที่เหลือเหมือนกัน — ระบบอ่าน path บนเครื่องได้)

## 2. ให้ระบบใช้ไฟล์นี้

เลือกที่เก็บไฟล์รายการ แบบใดแบบหนึ่ง:

| | **A. OneDrive (แนะนำ — อัปเดตง่าย)** | B. Google Drive |
|---|---|---|
| เก็บไฟล์ | บันทึก `.xlsx` ไว้ใน OneDrive ของคุณ (ที่ไหนก็ได้ **นอก** `3 CONTROL DRAWINGS`) | อัปโหลด `.xlsx` ขึ้น Google Drive ของบัญชีที่ติดตั้งระบบ |
| ลิงก์ | คลิกขวาไฟล์ → Share → ⚙ → **Anyone with the link · Can view** → Copy link | คลิกขวา → Share → Copy link (ไม่ต้องแชร์ให้ใคร) |
| อัปเดต | เปิดไฟล์ด้วย Excel บนเครื่อง → **Data → Refresh All** → AutoSave บันทึกให้เอง | Refresh → บันทึก → Google Drive: คลิกขวาไฟล์ → **File information → Manage versions → Upload new version** |
| ข้อควรรู้ | ต้องเป็นลิงก์ **Anyone** เพราะระบบเปิดลิงก์โดยไม่ login — ลิงก์ "People in Daihen Electric" ใช้ไม่ได้ · ไฟล์นี้มีแค่ **ชื่อไฟล์และโฟลเดอร์** ไม่มีตัวแบบ แต่ถ้าลิงก์หลุด คนนอกจะเห็นรายชื่อแบบ/เลขโปรเจกต์ | ไม่มีลิงก์สาธารณะ |

> ตรวจลิงก์แบบ A: เปิดลิงก์ในหน้าต่าง Incognito (ไม่ login) → ต้องเห็นหรือดาวน์โหลดไฟล์ได้ทันที ถ้าถูกพาไปหน้า login ระบบก็อ่านไม่ได้
> ไฟล์รายการแชร์แบบ Anyone ได้ แต่โฟลเดอร์ `3 CONTROL DRAWINGS` ยังควรเป็น "People in Daihen Electric · Can view" ตามเดิม

จากนั้น Google Sheet ของระบบ → เมนู **🔎 SearchDocSystem → 2. ตั้งค่า**

| ช่อง | ใส่ |
|---|---|
| แหล่งเอกสาร | ลิงก์โฟลเดอร์ OneDrive ที่มี `id=/personal/...` (ลิงก์ `/:f:/r/...onedrive.aspx?id=...` ที่ใช้อยู่ได้เลย) |
| ลิงก์ไฟล์รายการ | ลิงก์ไฟล์ Excel จากตารางด้านบน (OneDrive `/:x:/...` หรือ Google Drive) |
| Tenant / Client ID / Client secret | **เว้นว่าง** |

1. เมนู **ทดสอบ → เชื่อมต่อแหล่งเอกสาร** → ต้องขึ้น `✅ อ่านไฟล์รายการ "…" ได้` และจำนวนไฟล์
2. เมนู **Sync ตอนนี้** → เปิดหน้าเว็บ (เมนู 3)
3. (แนะนำ) sheet **Settings** → `site_title` = `Control Drawings`

## 3. อัปเดตเมื่อมีแบบใหม่

ทำตามแถว "อัปเดต" ในตารางข้อ 2 แล้วรอรอบ sync ถัดไป (ทุก 30 นาที) หรือกด **Sync ตอนนี้**
(ไม่บังคับ) ให้ Excel Refresh เองทุกครั้งที่เปิดไฟล์: Data → Queries & Connections → คลิกขวา query → Properties → ติ๊ก **Refresh data when opening the file**

---

## คำถามที่พบบ่อย

| ปัญหา | วิธีแก้ |
|---|---|
| `ใช้ลิงก์โฟลเดอร์ OneDrive ที่มี id=/personal/...` | ช่องแหล่งเอกสารต้องเป็นลิงก์ที่มี `id=` — เปิดโฟลเดอร์ใน browser แล้วคัดลอกจากแถบที่อยู่ ลิงก์แชร์แบบสั้น `/:f:/g/...` ใช้ไม่ได้ |
| `ไม่มีคอลัมน์ Name และ Folder Path` | ตอนลบคอลัมน์ในข้อ 1.6 ต้องเก็บ Name และ Folder Path ไว้ (ห้ามเปลี่ยนชื่อหัวคอลัมน์) |
| `ไม่พบไฟล์ใต้โฟลเดอร์นี้` | Folder Path ในไฟล์ต้องมีชื่อ `3 CONTROL DRAWINGS` — ตรวจตัวกรองในข้อ 1.6 |
| Excel ถาม login ทุกครั้งที่ Refresh / Refresh ไม่ผ่าน | Data → Get Data → Data Source Settings → เลือก URL → Edit Permissions → Organizational account → Sign in ใหม่ |
| `ลิงก์ไฟล์ Excel ต้อง login จึงจะเปิดได้` | การแชร์ไฟล์ Excel ยังเป็น "People in …" — เปลี่ยนเป็น **Anyone with the link · Can view** (ตรวจด้วยหน้าต่าง Incognito) หรือย้ายไฟล์ไป Google Drive |
| `ดาวน์โหลดไฟล์รายการจาก OneDrive ไม่ได้ — ได้หน้าเว็บแทนไฟล์` | ลิงก์เป็น Anyone แล้วแต่ SharePoint ยังไม่ส่งไฟล์ — ส่งข้อความ error ทั้งหมด (มีชื่อหน้าเว็บ) ให้ผู้ดูแลระบบ หรือใช้ Google Drive แทน |
| เปิดดู/ดาวน์โหลดจากหน้าเว็บแล้วเข้าไม่ได้ | ผู้ใช้ต้องมีสิทธิ์ในลิงก์ Can view ของโฟลเดอร์ (ดู [OPTION_C_ONEDRIVE_ONLY.md](OPTION_C_ONEDRIVE_ONLY.md)) |

> ภายหลังถ้าได้ App จาก IT: ลบค่า "ลิงก์ไฟล์รายการ" (พิมพ์ `-`) แล้วใส่ Tenant / Client ID / Secret — ระบบจะดึงรายการจาก OneDrive เองอัตโนมัติ และค้นเนื้อหาใน PDF ได้ หน้าเว็บเหมือนเดิม
