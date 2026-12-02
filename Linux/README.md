# MailDesk headless worker for Linux

[Thai version](#ภาษาไทย)

The worker accepts email jobs from a bot, stores them in SQLite, and sends them through Gmail API. It binds to localhost and needs no desktop session after Gmail authorization. Requires Python 3.10 or later.

## Install and authorize

1. Enable Gmail API in Google Cloud and download an OAuth client JSON for a **Desktop app**.
2. Run these commands from the repository root on a machine with Python and a browser. Open the URL printed by the authorization command on that same machine. Sign in with the Gmail account that will send the email.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r Linux/requirements.txt
.venv/bin/python Linux/maildesk_worker.py authorize ~/Downloads/client.json ~/.config/maildesk/gmail.json
```

For a server without a browser, authorize on a separate machine and securely copy `gmail.json` to the Linux service account. The file contains a refresh token. Keep it out of Git and set its permissions to `0600` on Linux. [Google Desktop OAuth setup](https://developers.google.com/identity/protocols/oauth2/native-app)

## Start the worker

```bash
export MAILDESK_SENDER='you@gmail.com'
export MAILDESK_GMAIL_CREDENTIALS="$HOME/.config/maildesk/gmail.json"
export MAILDESK_BOT_TOKEN="$(python3 -c 'import secrets; print(secrets.token_urlsafe(32))')"
.venv/bin/python Linux/maildesk_worker.py serve
```

Use the same secret token in the bot configuration. The API listens at `127.0.0.1:8765` by default. Use `serve --port 9876` to change the port. The database is stored in `$XDG_DATA_HOME/maildesk/queue.sqlite3`, or `~/.local/share/maildesk/queue.sqlite3` when the variable is unset. Keep the database between restarts so pending jobs and sent IDs are retained.

## Send and inspect a test job

Replace `YOUR_EMAIL` with your test recipient. The API supports one recipient per job, plain text, and an optional link.

```bash
curl -sS http://127.0.0.1:8765/v1/jobs \
  -H "Authorization: Bearer $MAILDESK_BOT_TOKEN" \
  -H 'Content-Type: application/json' \
  -d '{"id":"test-001","to":"YOUR_EMAIL","subject":"Test","body":"Hello from MailDesk"}'

curl -sS http://127.0.0.1:8765/v1/jobs/test-001 \
  -H "Authorization: Bearer $MAILDESK_BOT_TOKEN"
```

- A new job returns HTTP `202`. The same ID and content returns the existing status (`200`). Reusing an ID with different content returns `409`.
- `paused` means the worker will retry. A Gmail rate limit pauses that sender’s queue until `Retry-After` or an increasing delay. The response includes `retry_at` as Unix seconds.
- `accepted` means Gmail accepted the request. `failed` means Gmail rejected it. `check_history` means the outcome is uncertain, so the worker leaves that job for review. Check Gmail Sent using `rfc822msgid:` followed by the response’s `message_id` without angle brackets. Submit a fresh ID only after confirming the original was not sent.

## Keep it running with systemd

Install the checkout and its virtual environment in `~/MailDesk-Windows`. Save the three environment variables above as literal `NAME=value` lines in `~/.config/maildesk/worker.env`. Use an absolute path for the credentials file, your actual token, and permissions `0600`. Then save the following as `~/.config/systemd/user/maildesk.service`.

```ini
[Unit]
Description=MailDesk Gmail queue

[Service]
EnvironmentFile=%h/.config/maildesk/worker.env
ExecStart=%h/MailDesk-Windows/.venv/bin/python %h/MailDesk-Windows/Linux/maildesk_worker.py serve
Restart=on-failure
RestartSec=5

[Install]
WantedBy=default.target
```

Run `systemctl --user daemon-reload`, then `systemctl --user enable --now maildesk.service`. See logs with `journalctl --user -u maildesk.service`. For operation before login or after logout, enable lingering for the service account or have the system administrator deploy it as a system service.

## ภาษาไทย

MailDesk รุ่น Linux เปิด API ให้บอตส่งงานเข้าคิว SQLite และส่งผ่าน Gmail API โดยไม่ต้องเปิดหน้าต่าง ใช้ Python 3.10 ขึ้นไป

1. เปิด Gmail API ใน Google Cloud และสร้าง OAuth Client ประเภท **Desktop app** ดาวน์โหลดไฟล์ JSON แล้วทำตามคำสั่งในหัวข้อ **Install and authorize** สำหรับเซิร์ฟเวอร์ที่ไม่มีเบราว์เซอร์ ให้เชื่อมบัญชีบนอีกเครื่องแล้วคัดลอกไฟล์ `gmail.json` ไปอย่างปลอดภัย
2. ตั้งค่าอีเมลผู้ส่ง ตำแหน่งไฟล์ Gmail และโทเคนของบอตตามหัวข้อ **Start the worker** แล้วรันคำสั่ง `serve` API เปิดที่ `127.0.0.1:8765` โดยค่าเริ่มต้น
3. ใช้ `POST /v1/jobs` เพื่อส่งงาน และ `GET /v1/jobs/{id}` เพื่อดูสถานะ ใส่โทเคนในหัวข้อ `Authorization: Bearer <token>` ตามตัวอย่างด้านบน
4. ถ้าต้องการให้ทำงานเบื้องหลังและเริ่มใหม่เมื่อโปรแกรมหยุด ให้ตั้งค่า systemd ตามตัวอย่างด้านบน

ส่งรหัสงานและเนื้อหาเดิมซ้ำจะได้สถานะงานเดิมกลับมา ถ้า Gmail จำกัดการส่ง คิวจะพักและส่งต่ออัตโนมัติ หากสถานะเป็น `check_history` ให้ตรวจกล่องส่งแล้วด้วย `message_id` ก่อนส่งงานใหม่ เก็บไฟล์ฐานข้อมูลเดิมไว้เพื่อให้โปรแกรมจำทั้งงานค้างและรหัสที่เคยส่ง
