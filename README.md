# MailDesk for Windows

[Thai version](#%E0%B8%A0%E0%B8%B2%E0%B8%A9%E0%B8%B2%E0%B9%84%E0%B8%97%E0%B8%A2)

[![Download for Windows](https://img.shields.io/badge/Download-Windows-2563eb?style=for-the-badge)](https://github.com/sukritmrk/MailDesk-Windows/releases/download/v1.0/MailDesk.exe)
[![Download Linux Worker](https://img.shields.io/badge/Download-Linux_Worker-15803d?style=for-the-badge)](https://github.com/sukritmrk/MailDesk-Windows/releases/download/v1.0/MailDesk-Linux-Worker.zip)

MailDesk Flexible v1.0 is a Windows desktop app for sending individual emails from a spreadsheet. Each row can have its own recipient, subject, message, PDF attachment and optional link. Preview the batch before sending it through Gmail or SMTP, then export the results as CSV.

## Quick start

1. On 64-bit Windows, open `MailDesk.exe`. If you received a ZIP, extract it first.
2. Drop an Excel or CSV file into MailDesk, or use the file picker. To start from a template, open **View Excel format** and copy the column headers into cell A1.
3. Review each recipient, message, link and PDF. Configure the sender account, then confirm the sender and message count in the send dialog.
4. For a first test, use one row addressed to yourself and attach a sample PDF.

## Settings and program information

Open **Settings** on the main toolbar and choose a language. The main controls update immediately and MailDesk saves your choice. The available languages are Thai, English, Japanese, Simplified Chinese, Korean, Vietnamese, Indonesian, Spanish, French and German. Some detailed prompts and validation messages are still in Thai. Changing the interface language leaves spreadsheet values and email content as entered.

Use **Settings → Bot API settings** to change the local API port. Pause the API first if it is running. **Settings → About MailDesk** shows the installed version and supported delivery methods.

## Prepare the spreadsheet

Use an `.xlsx` workbook or a UTF-8 `.csv` file. The table below uses English labels. If you use the app’s built-in template, keep its original headers.

| Column | What to enter |
| --- | --- |
| Record ID | A unique record ID for the sender account. Keep it when correcting or retrying the same item. |
| Recipient email | The recipient’s email address. |
| Subject | The email subject. |
| Message / Message file | Enter the message directly or provide a path to a UTF-8 `.txt` file. |
| PDF attachment | One PDF per message, up to 18 MB. Your mail provider may impose a lower limit. |
| Link | An optional HTTP or HTTPS link the recipient can access. |

Keep attachments and text files next to the spreadsheet or in a subfolder, for example `pdf/001.pdf`. MailDesk asks you to review identical PDFs assigned to different recipients. Use plain values in send fields. Put the mailing list on the first sheet, or select the desired sheet during import. Hidden and filtered rows with data can still be imported. Remove unwanted rows from the copy you plan to send and reload the file after edits.

## Connect a sender

- **Gmail or Google Workspace.** Use a Google Cloud project approved by your organization. Enable the Gmail API, configure Google Auth and create a Desktop app OAuth client. In MailDesk, open sender settings, select the OAuth client JSON file and sign in through your browser. MailDesk requests access to the account email address and permission to send email. The connection is held in memory until you disconnect or close the app.
- **SMTP.** Enter the server, port, sender address and encryption type (STARTTLS or TLS). Enter a username and password if the server requires them. An approved relay may accept connections without credentials. MailDesk keeps these settings for the current session. Microsoft Graph and Microsoft-only OAuth require a separate integration or an approved SMTP relay.

## Review delivery results

- **Accepted by mail provider.** Gmail or SMTP accepted the request. The message may still bounce later.
- **Failed.** Correct the error and retry with the same record IDs. MailDesk skips records already accepted for that sender.
- **Check history.** Acceptance could not be confirmed. For Gmail, search Sent mail for `rfc822msgid:` followed by the Message-ID without angle brackets. For SMTP, ask your administrator to check the server logs. Create a new record ID only after confirming that the original message did not go out.

The duplicate check uses the sender account and record ID in a local SQLite database at `%LOCALAPPDATA%\ExcelMailDesk\delivery.sqlite3`. The history is specific to the Windows profile and does not automatically transfer to another machine.

## Send from a bot

Connect Gmail and select **Bot API**. MailDesk starts a local API on `127.0.0.1:8765` by default and copies the session’s bearer token to the clipboard. Run the bot on the same Windows machine. Keep MailDesk open and connected to the same Gmail account. After a restart, reconnect Gmail, enable the API again, and give the bot the new token. Pending jobs remain on disk and resume for the original sender.

- `POST /v1/jobs` queues one email. Send JSON with string fields `id`, `to`, `subject`, `body`, and an optional `url`. Attach PDFs through the manual workflow.
- `GET /v1/jobs/{id}` returns the status. Both endpoints require the header `Authorization: Bearer <token>`.
- The first submission returns HTTP `202`. Reusing the same ID and content returns the existing status. Reusing that ID with different content returns `409`.
- Gmail HTTP `429` pauses the queue. MailDesk retries at the time given by `Retry-After` or after an increasing delay. `retry_at` is a Unix timestamp. If the status is `check_history`, check the provider’s send history before submitting a new job.
- Select **Pause bot API** to stop taking new jobs and pause automatic sending. The manual Send button still asks for confirmation.

The following example assumes the bot’s token is in `MAILDESK_BOT_TOKEN`. Replace `YOUR_EMAIL` with your test recipient.

```powershell
$headers = @{ Authorization = "Bearer $env:MAILDESK_BOT_TOKEN" }
$job = @{ id = 'test-001'; to = 'YOUR_EMAIL'; subject = 'Test'; body = 'Hello' }
Invoke-RestMethod http://127.0.0.1:8765/v1/jobs -Method Post -Headers $headers -ContentType 'application/json' -Body ($job | ConvertTo-Json)
Invoke-RestMethod http://127.0.0.1:8765/v1/jobs/test-001 -Headers $headers
```

## Headless worker for Linux

Run the bot API and Gmail queue on Linux without a desktop session. Setup, authentication, and background-service instructions are in the [Linux worker guide](Linux/README.md).

## Development

The local development files contain the flexible import adapter and a script that rebuilds the Windows executable using an existing Python 3.14 MailDesk bundle. A complete source build requires the main app and its mail modules, which are absent from this folder.

With a compatible `Development/MailDesk-Base.exe`, this command rebuilds the bundle. Close MailDesk first because the command replaces the root executable.

```powershell
python .\Development\maildesk_build.py
```

## ภาษาไทย

MailDesk Flexible v1.0 เป็นโปรแกรม Windows สำหรับส่งอีเมลแยกฉบับจากตาราง Excel หรือ CSV แต่ละแถวระบุผู้รับ หัวข้อ ข้อความ PDF และลิงก์ของตัวเองได้ ตรวจรายการก่อนส่งผ่าน Gmail หรือ SMTP และบันทึกผลเป็น CSV ได้

### เริ่มใช้งาน

1. เปิด `MailDesk.exe` บน Windows 64 บิต ถ้าได้รับเป็น ZIP ให้แตกไฟล์ก่อน
2. ลาก Excel หรือ CSV มาวางในโปรแกรม หรือกด **เลือกไฟล์ Excel** หากยังไม่มีตาราง ให้กด **ดูรูปแบบ Excel → คัดลอกหัวคอลัมน์** แล้ววางใน A1
3. ตรวจผู้รับ ข้อความ ลิงก์ และ PDF ตั้งค่าบัญชีผู้ส่ง แล้วตรวจจำนวนฉบับกับบัญชีอีกครั้งในหน้าต่างยืนยัน
4. ทดสอบครั้งแรกด้วยตารางหนึ่งแถวที่ส่งถึงตัวเองและแนบ PDF ตัวอย่าง

### ตั้งค่าและดูข้อมูลโปรแกรม

กด **ตั้งค่า** บนแถบเครื่องมือแล้วเลือกภาษา ปุ่มและเมนูหลักจะเปลี่ยนทันที พร้อมบันทึกภาษาที่เลือก รองรับไทย อังกฤษ ญี่ปุ่น จีนตัวย่อ เกาหลี เวียดนาม อินโดนีเซีย สเปน ฝรั่งเศส และเยอรมัน ข้อความเตือนและรายละเอียดการตรวจข้อมูลบางส่วนยังเป็นภาษาไทย เนื้อหาในตารางและอีเมลจะแสดงตามที่กรอกไว้

ใช้ **ตั้งค่า → ตั้งค่า API บอต** เพื่อเปลี่ยนพอร์ตในเครื่อง หาก API เปิดอยู่ให้พักก่อน ส่วน **ตั้งค่า → เกี่ยวกับ MailDesk** ใช้ดูเวอร์ชันที่ติดตั้งและช่องทางส่งอีเมลที่รองรับ

### เตรียมตาราง

ใช้ `.xlsx` หรือ `.csv` แบบ UTF-8 และใช้หัวคอลัมน์จากตัวอย่างในโปรแกรม

| คอลัมน์ | สิ่งที่ต้องกรอก |
| --- | --- |
| รหัสรายการ | รหัสที่ไม่ซ้ำสำหรับบัญชีผู้ส่ง ใช้รหัสเดิมเมื่อแก้ไขหรือลองส่งรายการเดิมอีกครั้ง |
| อีเมลผู้รับ | ที่อยู่อีเมลปลายทาง |
| หัวข้อ | หัวข้ออีเมล |
| ข้อความ / ไฟล์ข้อความ | กรอกข้อความโดยตรงหรือระบุไฟล์ `.txt` แบบ UTF-8 อย่างใดอย่างหนึ่ง |
| ไฟล์ PDF | หนึ่งไฟล์ต่อฉบับ สูงสุด 18 MB ระบบอีเมลของหน่วยงานอาจกำหนดต่ำกว่านี้ |
| ลิงก์ | เว้นว่างได้ หากกรอกให้ใช้ HTTP หรือ HTTPS ที่ผู้รับเปิดได้ |

เก็บไฟล์แนบและไฟล์ข้อความข้างตารางหรือในโฟลเดอร์ย่อย เช่น `pdf/001.pdf` โปรแกรมจะแจ้งให้ตรวจเมื่อใช้ PDF เนื้อหาเดียวกันกับผู้รับคนละอีเมล หากข้อมูลมาจากสูตรให้วางเป็นค่า โปรแกรมอ่านชีต `รายการส่ง` ก่อน ถ้าไม่มีก็อ่านชีตแรก แถวที่ซ่อนหรือกรองไว้ยังอาจถูกนำเข้า ให้ลบแถวที่ไม่ต้องการจากสำเนาที่จะใช้ส่ง และกด **อ่านใหม่** หลังแก้ไฟล์

### เชื่อมบัญชีผู้ส่ง

- **Gmail หรือ Google Workspace** ใช้โครงการ Google Cloud ที่หน่วยงานอนุมัติ เปิด Gmail API ตั้งค่า Google Auth และสร้าง OAuth Client ประเภท Desktop app จากนั้นเลือกไฟล์ JSON ในหน้าตั้งค่าอีเมลผู้ส่งและลงชื่อเข้าใช้ผ่านเบราว์เซอร์ โปรแกรมขอสิทธิ์ดูอีเมลบัญชีและส่งเมล การเชื่อมต่ออยู่ในหน่วยความจำจนกว่าจะยกเลิกหรือปิดโปรแกรม
- **SMTP** ระบุเซิร์ฟเวอร์ พอร์ต อีเมลผู้ส่ง และชนิดการเข้ารหัส STARTTLS หรือ TLS กรอกชื่อผู้ใช้และรหัสผ่านเมื่อเซิร์ฟเวอร์กำหนด SMTP relay ที่ได้รับอนุญาตอาจใช้ได้โดยเว้นช่องเหล่านี้ โปรแกรมจำค่าระหว่างที่เปิดอยู่ ส่วน Microsoft Graph และ OAuth เฉพาะของ Microsoft ต้องใช้ตัวเชื่อมเพิ่มเติมหรือ relay ที่ได้รับอนุญาต

### อ่านผลการส่ง

- **ระบบอีเมลรับแล้ว** ระบบ Gmail หรือ SMTP รับคำขอแล้ว อีเมลยังอาจตีกลับภายหลัง
- **ส่งไม่สำเร็จ** แก้สาเหตุแล้วลองส่งด้วยรหัสเดิม โปรแกรมจะข้ามรายการของบัญชีนั้นที่ระบบรับแล้ว
- **ต้องตรวจประวัติ** โปรแกรมยังยืนยันผลไม่ได้ ถ้าใช้ Gmail ให้ค้นในกล่องส่งแล้วด้วย `rfc822msgid:` ตามด้วย Message-ID ที่ตัดเครื่องหมายวงเล็บมุมออก ถ้าใช้ SMTP ให้ผู้ดูแลระบบตรวจบันทึกการส่ง สร้างรหัสใหม่เมื่อยืนยันแล้วว่าฉบับเดิมยังไม่ได้ส่ง

โปรแกรมกันการส่งซ้ำโดยดูบัญชีผู้ส่งและรหัสรายการในฐานข้อมูล `%LOCALAPPDATA%\ExcelMailDesk\delivery.sqlite3` ประวัติผูกกับโปรไฟล์ Windows และจะไม่ตามไปโดยอัตโนมัติเมื่อย้ายเครื่อง

### ส่งอัตโนมัติจากบอต

เชื่อม Gmail แล้วกด **API บอต** โปรแกรมเปิด API ที่ `127.0.0.1:8765` ตามค่าเริ่มต้น และคัดลอก Bearer token ไว้ในคลิปบอร์ด ให้บอตทำงานบน Windows เครื่องเดียวกัน และเปิด MailDesk ค้างไว้พร้อมบัญชี Gmail เดิม หลังเปิดโปรแกรมใหม่ให้เชื่อม Gmail เปิด API และตั้ง token ใหม่ให้บอต งานที่ค้างถูกเก็บไว้ในเครื่องและส่งต่อได้ด้วยบัญชีผู้ส่งเดิม

- `POST /v1/jobs` รับ JSON ที่มี `id`, `to`, `subject`, `body` และ `url` ถ้ามี ทุกค่าเป็นข้อความ หนึ่งงานคือหนึ่งอีเมล ใช้ API ส่งข้อความและลิงก์ได้ ส่วน PDF แนบผ่านการส่งเอง
- `GET /v1/jobs/{id}` ใช้ดูสถานะ ทั้งสองคำสั่งต้องส่ง `Authorization: Bearer <token>` ดูตัวอย่าง PowerShell ในหัวข้อภาษาอังกฤษด้านบน
- งานใหม่ได้ HTTP `202` ส่งรหัสและเนื้อหาเดิมซ้ำจะได้สถานะของงานเดิม ถ้าใช้รหัสเดิมกับเนื้อหาที่เปลี่ยนจะได้ `409`
- เมื่อ Gmail ตอบ HTTP `429` คิวจะพักและลองใหม่ตาม `Retry-After` หรือเพิ่มเวลารอทีละขั้น ค่า `retry_at` เป็นเวลาแบบ Unix หากสถานะเป็น `check_history` ให้ตรวจประวัติการส่งก่อนส่งงานด้วยรหัสใหม่
- ปุ่ม **ส่ง** ยังใช้ขั้นตอนยืนยันเดิม กด **พัก API บอต** เพื่อหยุดรับงานใหม่และพักการส่งอัตโนมัติ

### ตัวรับงานบน Linux

ใช้ API บอตและคิว Gmail บน Linux ได้โดยไม่ต้องเปิดหน้าต่าง ดูวิธีเชื่อม Gmail ตั้งค่า API และรันเบื้องหลังใน [คู่มือ Linux](Linux/README.md#ภาษาไทย)

### สำหรับนักพัฒนา

โฟลเดอร์ `Development` มีโค้ดส่วนปรับการนำเข้าและสคริปต์สำหรับประกอบไฟล์ Windows ใหม่โดยใช้ MailDesk ที่บันเดิล Python 3.14 ไว้แล้ว การสร้างจากซอร์สทั้งหมดต้องใช้โค้ดแอปหลักและโมดูลส่งเมล ซึ่งยังไม่มีในโฟลเดอร์ชุดนี้

เมื่อมี `Development/MailDesk-Base.exe` ที่เข้ากันได้ ให้ปิด MailDesk แล้วรันคำสั่งด้านล่างเพื่อสร้างทับไฟล์โปรแกรมเดิม

```powershell
python .\Development\maildesk_build.py
```

ดูรายละเอียดเพิ่มเติมใน [คู่มือภาษาไทย](คู่มือ.md)
