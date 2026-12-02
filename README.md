# McEnergy PCC v1.1.0 — วิธีติดตั้ง (Google Sheets + Apps Script + Vercel)

ไฟล์ในโฟลเดอร์นี้

| ไฟล์ | ใช้ทำอะไร |
|---|---|
| `index.html` | ตัวแอป (ขึ้น Vercel) |
| `apple-touch-icon.png`, `icon-192.png`, `icon-512.png`, `site.webmanifest` | ไอคอนแอป |
| `apps-script/Code.gs` | API ที่วางใน Apps Script ของ Google Sheet |
| `.vercelignore` | กันไม่ให้ Vercel เผยแพร่ `apps-script/` และไฟล์นี้ |

ข้อมูลทั้งหมดเก็บใน Google Sheet ไฟล์แนบเก็บในโฟลเดอร์ Drive ชื่อ "McEnergy PCC files"
ผู้ใช้เข้าสู่ระบบด้วยบัญชี Google ส่วนบทบาทกำหนดในชีต `Users` เซิร์ฟเวอร์ตรวจสิทธิ์ทุกครั้งที่บันทึก

> **ตอนนี้ปิด Google login อยู่** (`LOGIN: false` ใน index.html และ `REQUIRE_LOGIN = false` ใน Code.gs)
> - ผู้ใช้เลือกบทบาทจากเมนูด้านบน และพิมพ์ชื่อเองที่หน้า Settings
> - **ข้ามขั้นที่ 2 และขั้นที่ 6 ได้** ใน index.html ใส่แค่ `API_URL`
> - ข้อควรระวัง: ใครมีลิงก์เว็บก็เปิดดูและแก้ข้อมูลได้ทั้งหมด รวมถึงมูลค่าสัญญา อย่าเผยแพร่ลิงก์ออกนอกทีม
> - ถ้าจะเปิด login ภายหลัง ให้ทำขั้นที่ 2 ใส่ `CLIENT_ID` แล้วเปลี่ยนทั้งสองค่าเป็น `true` จากนั้น Deploy Code.gs เป็น New version

---

## ขั้นที่ 1 — สร้าง Google Sheet และใส่ API

1. ใช้บัญชี Google ที่จะเป็นเจ้าของข้อมูล (แนะนำบัญชีบริษัท ไม่ใช่บัญชีส่วนตัวของพนักงาน) สร้าง Google Sheet ใหม่ ตั้งชื่อเช่น **McEnergy PCC Database**
2. ไปที่เมนู **Extensions › Apps Script** ลบโค้ดเดิมทิ้ง แล้ววางเนื้อหาทั้งหมดจาก `apps-script/Code.gs` จากนั้นกด 💾 Save
3. เลือกฟังก์ชัน `setup` ในแถบด้านบน แล้วกด **Run**
   - Google จะขอสิทธิ์ ให้กด Review permissions และเลือกบัญชี
   - ถ้าขึ้นว่า "Google hasn't verified this app" ให้กด Advanced › Go to … (unsafe) ข้อความนี้ขึ้นเพราะเป็นสคริปต์ของเราเอง
   - เมื่อรันเสร็จ ระบบจะสร้างชีต `Users` `Data` `Projects` `Log` และโฟลเดอร์ Drive ให้ พร้อมใส่อีเมลของคุณเป็น GM

## ขั้นที่ 2 — สร้าง Google Client ID (สำหรับปุ่ม Sign in with Google)

1. เปิด <https://console.cloud.google.com> แล้วสร้าง Project ใหม่ เช่น "McEnergy PCC"
2. ไปที่ **APIs & Services › OAuth consent screen**
   - ใส่ชื่อแอปและอีเมลติดต่อ
   - User type: ถ้าทุกคนใช้อีเมลบริษัทบน Google Workspace เลือก **Internal** ถ้ามีคนใช้ Gmail ส่วนตัว เลือก **External**
   - ถ้าเลือก External ให้กด **Publish app** (เปลี่ยนเป็น In production) แอปนี้ขอแค่อีเมลและชื่อ จึงไม่ต้องผ่านการตรวจของ Google ถ้ายังค้างสถานะ Testing จะมีแค่คนในรายชื่อ Test users เท่านั้นที่ login ได้
3. ไปที่ **APIs & Services › Credentials › Create credentials › OAuth client ID**
   - Application type: **Web application**
   - Authorized JavaScript origins: ใส่ URL เว็บบน Vercel เช่น `https://mcenergy-pcc.vercel.app` และถ้าจะทดสอบในเครื่อง ให้ใส่ `http://localhost:3000` เพิ่มด้วย
   - กด Create แล้วคัดลอก **Client ID** (ลงท้ายด้วย `.apps.googleusercontent.com`)
4. กลับไปที่ Apps Script แล้วไปที่ **Project Settings (⚙) › Script Properties › Add script property**
   - Property: `CLIENT_ID`
   - Value: Client ID ที่คัดลอกไว้

## ขั้นที่ 3 — Deploy API

1. ใน Apps Script ไปที่ **Deploy › New deployment** แล้วกด ⚙ เลือก **Web app**
2. ตั้งค่าดังนี้
   - Execute as: **Me**
   - Who has access: **Anyone**
   - ที่ต้องเลือก Anyone เพราะเบราว์เซอร์เรียก API โดยตรง ส่วนความปลอดภัยมาจากการตรวจ Google token กับรายชื่อในชีต Users ทุกครั้งที่เรียก
3. กด Deploy แล้วคัดลอก **Web app URL** (ลงท้ายด้วย `/exec`)

> แก้ `Code.gs` ภายหลังเมื่อไหร่ ต้องไปที่ **Deploy › Manage deployments › ✎ › Version: New version › Deploy** ทุกครั้ง URL จะยังเป็นอันเดิม

## ขั้นที่ 4 — ใส่ค่าใน index.html

เปิด `index.html` ค้นหาคำว่า `const CONFIG` แล้วใส่ 2 ค่า

```js
const CONFIG = {
  API_URL: "https://script.google.com/macros/s/xxxx/exec",
  CLIENT_ID: "xxxx.apps.googleusercontent.com"
};
```

## ขั้นที่ 5 — ขึ้น GitHub และ Vercel

1. สร้าง repo ใหม่บน GitHub (ตั้งเป็น **Private**) แล้วอัปโหลดไฟล์ทั้งหมดในโฟลเดอร์นี้
2. ที่ Vercel ไปที่ **Add New › Project › Import** แล้วเลือก repo นั้น ตั้ง Framework Preset เป็น **Other** ไม่ต้องตั้ง build command จากนั้นกด Deploy
3. ได้ URL ของ Vercel แล้ว ให้กลับไปใส่ URL นี้ใน **Authorized JavaScript origins** ตามขั้นที่ 2 ข้อ 3 การเปลี่ยนแปลงอาจใช้เวลาสักครู่กว่าจะมีผล

ทดสอบในเครื่องโดยไม่ต้องขึ้น Vercel: ในโฟลเดอร์นี้รัน `npx serve -l 3000 .` แล้วเปิด <http://localhost:3000>
ถ้าดับเบิลคลิกเปิดไฟล์ตรง ๆ จะ login ไม่ได้ เพราะ Google ไม่อนุญาตให้ sign-in จาก `file://`

## ขั้นที่ 6 — เพิ่มผู้ใช้

ในชีต **Users** ให้ใส่ข้อมูล 1 แถวต่อ 1 คน

| email | name | role | active |
|---|---|---|---|
| somchai@mcenergy.co.th | Somchai K. | PM | TRUE |

- role ต้องเป็นค่าใดค่าหนึ่งต่อไปนี้: `Admin` `Procurement` `Engineer` `PM` `GM` `CEO`
- ถ้าต้องการปิดสิทธิ์ใครชั่วคราว ให้ใส่ `FALSE` ในคอลัมน์ active
- คนที่ไม่มีชื่อในชีตนี้จะ login เข้ามาไม่ได้

## ขั้นที่ 7 — ย้ายข้อมูลเดิมจาก v1.0.9

ทำได้ 2 ทาง
- ให้ GM login ครั้งแรกบน **เครื่องและเบราว์เซอร์เดิม** ที่ใช้ v1.0.9 ระบบจะถามว่าจะอัปโหลดข้อมูลเดิมขึ้นฐานข้อมูลกลางหรือไม่ ไฟล์แนบเดิมจะถูกย้ายขึ้น Drive ให้ด้วย
- หรือใช้ไฟล์สำรอง `.json` ที่ export จาก v1.0.9 ไปที่ **Settings › Data › Import backup** (เฉพาะ GM)

---

## ข้อควรรู้

- **อย่าแชร์ Google Sheet ให้คนทั่วไป** เพราะในชีตมีข้อมูลทุกอย่าง รวมทั้งมูลค่าสัญญาและต้นทุน การซ่อนตามบทบาททำงานผ่านแอปเท่านั้น
- **สำรองข้อมูล** Google Sheet มีประวัติเวอร์ชันอยู่แล้ว (File › Version history) และควร Export backup `.json` จาก Settings เป็นประจำ เช่นทุกสัปดาห์
- **มีคนแก้ข้อมูลพร้อมกัน** ข้อมูลเก็บเป็นก้อนต่อโปรเจกต์ต่อหมวด เช่นเอกสารทั้งหมดของโปรเจกต์ A อยู่ในก้อนเดียว ถ้าสองคนแก้ก้อนเดียวกันพร้อมกัน คนที่บันทึกทีหลังจะได้ข้อความแจ้งให้ทำรายการซ้ำ ข้อมูลจะไม่ถูกเขียนทับแบบเงียบ ๆ
- **ความเร็ว** แต่ละครั้งที่บันทึกใช้ประมาณ 1–2 วินาที (ข้อจำกัดของ Apps Script) มุมขวาบนจะแสดงสถานะ ✓ Saved / Saving… และแอปดึงข้อมูลที่คนอื่นแก้ทุก 45 วินาที
- **ไฟล์แนบ** ขนาดไม่เกิน 200 MB ต่อไฟล์ (ไฟล์เกิน 8 MB ระบบแบ่งส่งเป็นชิ้นละ 8 MB อัตโนมัติ)
- **Log** ทุกการแก้ไขจะบันทึกในชีต `Log` ว่าใคร ทำอะไร เมื่อไหร่

## Microsoft 365 backend (v2 — replaces Google Sheets + Apps Script)

- `api/pcc.js` — the API (same actions as `apps-script/Code.gs`), runs on Vercel. `lib/core.js` = logic, `lib/graph.js` = Microsoft Graph.
- Data and files live in the SharePoint site (`SP_SITE`), Documents › `PCC/` (`db/` records, `files/<project>/` attachments, `log/`).
- `api/cron-gm.js` — daily GM email (Vercel Cron, 08:00 Bangkok).
- Vercel › Settings › Environment Variables:
  - `MS_CLIENT_SECRET` — Entra app "McEnergy PCC" client secret (**never commit it**)
  - `SP_SITE` — e.g. `https://contoso.sharepoint.com/sites/McEnergyPCC`
  - `MAIL_FROM` — mailbox that sends alerts and invitations
  - `DEV_EMAILS` — Developer emails, comma separated (also in `CONFIG.DEV_EMAILS` in `index.html`)
  - `MIGRATE_KEY` — only while moving data from Google (`exportToM365()` in Code.gs). The move was done on 2 Dec 2026; the key is now "off", so import is closed.
  - `CRON_SECRET` — optional, protects the daily cron
- Entra app permissions: Graph Application `Sites.Selected`, `Mail.Send`; Delegated `User.Read`, `Sites.FullControl.All` (only used by the Developer's "Link app to SharePoint site" button in Settings).
- Switch the web app over: `CONFIG.API_URL = "/api/pcc"` and `CONFIG.SP_SITE` in `index.html`.
