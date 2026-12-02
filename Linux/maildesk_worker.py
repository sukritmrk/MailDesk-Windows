"""Headless Gmail delivery queue for MailDesk bots."""

import argparse
import base64
import hmac
import json
import logging
import os
import re
import signal
import sqlite3
from contextlib import closing, contextmanager
from email.message import EmailMessage
from email.policy import SMTP
from email.utils import formatdate, make_msgid, parsedate_to_datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Event, Thread
from time import time
from urllib.parse import urlsplit


SCOPE = "https://www.googleapis.com/auth/gmail.send"
SEND_URL = "https://gmail.googleapis.com/gmail/v1/users/me/messages/send"
JOB_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,79}")
ADDRESS = re.compile(r"[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+"
                     r"(?:\.[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+)*"
                     r"@(?:[A-Za-z0-9-]+\.)+[A-Za-z0-9-]+")


def validate_job(data):
    required = {"id", "to", "subject", "body"}
    if (not isinstance(data, dict) or not required <= data.keys()
            or data.keys() - required - {"url"} or not all(isinstance(v, str) for v in data.values())):
        raise ValueError("Provide id, to, subject and body strings; url is optional")
    for value in data.values():
        value.encode("utf-8")
    if not JOB_ID.fullmatch(data["id"]):
        raise ValueError("Invalid job ID")
    if not ADDRESS.fullmatch(data["to"]) or not data["to"].isascii():
        raise ValueError("Provide one recipient email address")
    if not data["subject"].strip() or any(ord(c) < 32 or ord(c) == 127 for c in data["subject"]):
        raise ValueError("Subject must be a nonempty single line")
    if not data["body"].strip():
        raise ValueError("Provide a message body")
    if data.get("url"):
        link = urlsplit(data["url"])
        if link.scheme not in ("http", "https") or not link.hostname or any(c.isspace() for c in data["url"]):
            raise ValueError("Link must be an HTTP or HTTPS URL")
    return {**data, "url": data.get("url", "")}


def retry_delay(header, attempt, now):
    if header:
        try:
            return max(5, int(header))
        except ValueError:
            try:
                return max(5, parsedate_to_datetime(header).timestamp() - now)
            except (AttributeError, ValueError, TypeError, OverflowError, OSError):
                pass
    return min(3600, 60 * 2 ** min(attempt - 1, 6))


class BotStore:
    def __init__(self, path):
        self.path = path
        with self.connect() as db:
            db.execute("""CREATE TABLE IF NOT EXISTS job (
                sender TEXT NOT NULL, id TEXT NOT NULL, payload TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'queued', attempts INTEGER NOT NULL DEFAULT 0,
                retry_at REAL NOT NULL DEFAULT 0, detail TEXT NOT NULL DEFAULT '',
                message_id TEXT NOT NULL DEFAULT '', PRIMARY KEY (sender, id)
            )""")

    @contextmanager
    def connect(self):
        with closing(sqlite3.connect(self.path, timeout=10)) as db, db:
            db.row_factory = sqlite3.Row
            yield db

    def recover(self):
        with self.connect() as db:
            db.execute("""UPDATE job SET status='check_history', detail='Interrupted during delivery'
                          WHERE status='sending'""")

    @staticmethod
    def public(job):
        return {key: job[key] for key in ("id", "status", "attempts", "retry_at", "detail", "message_id")}

    def enqueue(self, sender, job):
        encoded = json.dumps(job, ensure_ascii=False, sort_keys=True)
        with self.connect() as db:
            db.execute("BEGIN IMMEDIATE")
            existing = db.execute("SELECT * FROM job WHERE sender=? AND id=?", (sender, job["id"])).fetchone()
            if existing:
                if existing["payload"] != encoded:
                    return 409, {"error": "Job ID already exists with different content"}
                return 200, self.public(existing)
            pending = db.execute("""SELECT count(*) FROM job WHERE sender=?
                AND status IN ('queued','paused','sending')""", (sender,)).fetchone()[0]
            if pending >= 1000:
                return 503, {"error": "Queue is full"}
            db.execute("INSERT INTO job (sender,id,payload) VALUES (?,?,?)", (sender, job["id"], encoded))
            return 202, {"id": job["id"], "status": "queued"}

    def status(self, sender, job_id):
        with self.connect() as db:
            job = db.execute("SELECT * FROM job WHERE sender=? AND id=?", (sender, job_id)).fetchone()
        return (200, self.public(job)) if job else (404, {"error": "Job not found"})

    def claim(self, sender):
        with self.connect() as db:
            db.execute("BEGIN IMMEDIATE")
            job = db.execute("""SELECT rowid,* FROM job WHERE sender=?
                AND status IN ('queued','paused') ORDER BY rowid LIMIT 1""", (sender,)).fetchone()
            if not job or job["retry_at"] > time():
                return None
            message_id = job["message_id"] or make_msgid(domain=sender.rsplit("@", 1)[1])
            db.execute("""UPDATE job SET status='sending', attempts=attempts+1, message_id=?
                          WHERE rowid=?""", (message_id, job["rowid"]))
            return {**dict(job), "message_id": message_id, "attempts": job["attempts"] + 1}

    def finish(self, job, status, detail="", retry_at=0):
        with self.connect() as db:
            db.execute("UPDATE job SET status=?, detail=?, retry_at=? WHERE rowid=?",
                       (status, detail, retry_at, job["rowid"]))


class BotHandler(BaseHTTPRequestHandler):
    def setup(self):
        super().setup()
        self.connection.settimeout(10)

    def log_message(self, *_args):
        pass

    def reply(self, status, payload):
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def authorized(self):
        if hmac.compare_digest(self.headers.get("Authorization", "").encode(), self.server.authorization):
            return True
        self.reply(401, {"error": "Bearer token required"})
        return False

    def do_GET(self):
        if self.authorized():
            prefix = "/v1/jobs/"
            job_id = self.path[len(prefix):]
            if self.path.startswith(prefix) and JOB_ID.fullmatch(job_id):
                self.reply(*self.server.store.status(self.server.sender, job_id))
            else:
                self.reply(404, {"error": "Job not found"})

    def do_POST(self):
        if not self.authorized():
            return
        if self.path != "/v1/jobs":
            return self.reply(404, {"error": "Endpoint not found"})
        if self.headers.get_content_type() != "application/json" or self.headers.get("Transfer-Encoding"):
            return self.reply(415, {"error": "Use JSON with Content-Length"})
        try:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= 131072:
                return self.reply(413, {"error": "Request must be 1–131072 bytes"})
            job = validate_job(json.loads(self.rfile.read(size)))
        except (ValueError, UnicodeError, RecursionError) as exc:
            return self.reply(400, {"error": str(exc)})
        self.reply(*self.server.store.enqueue(self.server.sender, job))


class Gmail:
    def __init__(self, credentials, request, session):
        self.credentials = credentials
        self.request = request
        self.session = session

    def deliver(self, job):
        from google.auth.exceptions import GoogleAuthError
        from requests.exceptions import RequestException

        payload = json.loads(job["payload"])
        message = EmailMessage(policy=SMTP)
        message["From"] = job["sender"]
        message["To"] = payload["to"]
        message["Subject"] = payload["subject"]
        message["Date"] = formatdate(usegmt=True)
        message["Message-ID"] = job["message_id"]
        body = payload["body"]
        if payload["url"]:
            body += "\n\n" + payload["url"]
        message.set_content(body)
        headers = {}
        try:
            self.credentials.before_request(self.request, "POST", SEND_URL, headers)
        except (GoogleAuthError, RequestException):
            return "paused", "Gmail authorization unavailable; check credentials if this persists", time() + 300
        raw = base64.urlsafe_b64encode(message.as_bytes()).decode("ascii")
        try:
            response = self.session.post(SEND_URL, json={"raw": raw}, headers=headers,
                                         timeout=(10, 45), allow_redirects=False)
        except RequestException:
            return "check_history", "Connection interrupted after submitting to Gmail", 0
        status = response.status_code
        if status == 429 or (status == 403 and self.quota_error(response)):
            now = time()
            delay = retry_delay(response.headers.get("Retry-After"), job["attempts"], now)
            return "paused", f"Gmail rate limit (HTTP {status})", now + delay
        if status == 401:
            self.credentials.token = None
            return "paused", "Gmail authorization rejected", time() + 60
        if 200 <= status < 300:
            return "accepted", "Gmail accepted the request", 0
        if status in (408, 409) or status >= 500:
            return "check_history", f"Gmail delivery uncertain (HTTP {status})", 0
        return "failed", f"Gmail rejected the request (HTTP {status})", 0

    @staticmethod
    def quota_error(response):
        try:
            entries = response.json().get("error", {}).get("errors", [])
            return any(entry.get("reason") in {"rateLimitExceeded", "userRateLimitExceeded",
                                               "dailyLimitExceeded"} for entry in entries)
        except (ValueError, AttributeError, TypeError):
            return False


def drain(store, sender, gmail, stop):
    while not stop.is_set():
        job = store.claim(sender)
        if not job:
            stop.wait(1)
            continue
        try:
            result = gmail.deliver(job)
        except Exception:
            logging.exception("Unexpected delivery error")
            result = "check_history", "Delivery interrupted; check Gmail Sent mail", 0
        store.finish(job, *result)
        logging.info("Job %s: %s", job["id"], result[0])


def serve(database, port):
    import fcntl

    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from requests import Session

    sender = os.environ.get("MAILDESK_SENDER", "").lower()
    token = os.environ.get("MAILDESK_BOT_TOKEN", "")
    credentials_file = os.environ.get("MAILDESK_GMAIL_CREDENTIALS", "")
    if not ADDRESS.fullmatch(sender) or not sender.isascii() or len(token) < 32 or not token.isascii():
        raise ValueError("Set MAILDESK_SENDER and an ASCII MAILDESK_BOT_TOKEN of at least 32 characters")
    if not credentials_file:
        raise ValueError("Set MAILDESK_GMAIL_CREDENTIALS to the Gmail credentials file")
    credentials = Credentials.from_authorized_user_file(credentials_file, [SCOPE])
    database.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with database.with_suffix(database.suffix + ".lock").open("a") as lock:
        try:
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError as exc:
            raise ValueError("Another MailDesk worker already owns this queue") from exc
        with ThreadingHTTPServer(("127.0.0.1", port), BotHandler) as server, Session() as session:
            store = BotStore(database)
            store.recover()
            server.store, server.sender = store, sender
            server.authorization = ("Bearer " + token).encode("ascii")
            gmail = Gmail(credentials, Request(session=session), session)
            stop = Event()

            def shutdown(_signal, _frame):
                stop.set()

            signal.signal(signal.SIGINT, shutdown)
            signal.signal(signal.SIGTERM, shutdown)
            listener = Thread(target=server.serve_forever, daemon=True)
            listener.start()
            logging.info("Listening on http://127.0.0.1:%d", server.server_port)
            try:
                drain(store, sender, gmail, stop)
            finally:
                server.shutdown()
                listener.join()


def authorize(client_file, output):
    from google_auth_oauthlib.flow import InstalledAppFlow

    if output.exists():
        raise ValueError("Credentials output already exists; choose a new path")
    flow = InstalledAppFlow.from_client_secrets_file(str(client_file), [SCOPE], autogenerate_code_verifier=True)
    credentials = flow.run_local_server(host="127.0.0.1", port=0, open_browser=False,
                                        timeout_seconds=300, access_type="offline", prompt="consent")
    if not credentials.refresh_token:
        raise ValueError("Google did not return a refresh token")
    output.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with output.open("x", encoding="utf-8") as stream:
        stream.write(credentials.to_json())


def main():
    os.umask(0o077)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    run = commands.add_parser("serve")
    data = Path(os.environ.get("XDG_DATA_HOME") or Path.home() / ".local" / "share")
    run.add_argument("--db", type=Path, default=data / "maildesk" / "queue.sqlite3")
    run.add_argument("--port", type=int, default=8765)
    auth = commands.add_parser("authorize")
    auth.add_argument("client_file", type=Path)
    auth.add_argument("output", type=Path)
    args = parser.parse_args()
    try:
        if args.command == "serve":
            serve(args.db.resolve(), args.port)
        else:
            authorize(args.client_file, args.output)
    except (OSError, ValueError, sqlite3.Error) as exc:
        parser.exit(1, f"MailDesk: {exc}\n")


if __name__ == "__main__":
    main()
