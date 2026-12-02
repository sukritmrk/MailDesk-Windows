"""Flexible import and offline review for the bundled MailDesk app."""

from collections import deque
from contextlib import contextmanager, closing
from ctypes import WINFUNCTYPE, WinDLL, c_int, c_short, c_ssize_t, cast, POINTER
from ctypes.wintypes import BOOL, DWORD, HHOOK, HWND, LPARAM, MSG, UINT, WPARAM
import csv
from email.utils import parsedate_to_datetime
from hmac import compare_digest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import sqlite3
from threading import Thread, local
from time import time
from weakref import WeakKeyDictionary
from dataclasses import asdict, dataclass, fields as dataclass_fields, replace
from hashlib import sha256
from itertools import chain, islice
import json
import marshal
from os import environ, replace as replace_file, urandom
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import unicodedata

import mail_core
import mail_transport
from openpyxl.utils import get_column_letter


SAMPLE_ROWS = 40
FIELDS = mail_core.HEADERS
ALIASES = (
    ("รหัส", "ลำดับ", "เลขที่", "รหัสอ้างอิง", "ID", "Reference", "Ref"),
    ("อีเมล", "อีเมล์", "อีเมล์ผู้รับ", "ที่อยู่อีเมล", "อีเมลแอดเดรส", "email",
     "e-mail", "email address", "recipient email", "recipient", "to"),
    ("เรื่อง", "ชื่อเรื่อง", "หัวข้ออีเมล", "subject", "email subject", "title"),
    ("เนื้อหา", "เนื้อหาอีเมล", "ข้อความอีเมล", "message", "body", "email body"),
    ("ไฟล์ข้อความ txt", "ไฟล์ txt", "text file", "body file", "message file"),
    ("ชื่อไฟล์ PDF", "ไฟล์แนบ", "เอกสารแนบ", "PDF", "PDF file", "attachment",
     "attachment file", "PDF path", "attachment path"),
    ("URL", "Link", "ลิงก์เอกสาร", "ลิงค์", "ลิงก์เพิ่มเติม"),
)
UNMAPPED = "— ไม่ใช้คอลัมน์ —"
NO_HEADER = "ไม่มีหัวตาราง (เริ่มจากแถว 1)"
ADDRESS = 1
MISSING_PDF = "ระบุชื่อไฟล์ PDF ของผู้รับ"

original_validate = mail_core.validate_row
original_compose = mail_core.compose


def validate_row(folder, row):
    try:
        original_validate(folder, row)
    except mail_core.InputError as exc:
        if row.pdf_file or str(exc) != MISSING_PDF:
            raise
        # The native duplicate-attachment check groups every valid row by hash.
        # Keep unattached rows outside any real PDF group until parsing finishes.
        row.pdf_hash = b"no-pdf:" + row.address.casefold().encode("utf-8")


def compose(row, sender, message_id=None):
    if row.pdf_file:
        return original_compose(row, sender, message_id)
    core = mail_core
    message = core.EmailMessage(policy=core.SMTP)
    message["From"] = sender
    message["To"] = row.address
    message["Subject"] = row.subject
    message["Date"] = core.format_datetime(core.datetime.now().astimezone())
    message["Message-ID"] = message_id or core.make_msgid(domain=sender.rpartition("@")[2])
    message.set_content(row.complete_body)
    if row.url:
        body = core.escape(row.body).replace("\n", "<br>\n")
        link = core.escape(row.url, quote=True)
        message.add_alternative(
            f'<html lang="th"><body><div>{body}</div><p><a href="{link}">{link}</a></p></body></html>',
            subtype="html",
        )
    return message.as_bytes()


def normalized(value):
    value = unicodedata.normalize("NFKC", value).casefold()
    return "".join(char for char in value if char.isalnum() or unicodedata.category(char).startswith("M"))


def suggest(header):
    labels = [normalized(value) for value in header]
    result = []
    for field, aliases in zip(FIELDS, ALIASES):
        exact = [index for index, label in enumerate(labels) if label == normalized(field)]
        alternatives = {normalized(alias) for alias in aliases}
        matches = exact or [index for index, label in enumerate(labels) if label in alternatives]
        result.append(matches[0] if len(matches) == 1 else None)
    for index in result.copy():
        if index is not None and result.count(index) > 1:
            result = [None if value == index else value for value in result]
    return tuple(result)


def csv_rows(stream):
    sample = stream.read(32768)
    stream.seek(0)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
    except csv.Error:
        # The header may follow a title or contain fewer separators than the data.
        candidates = []
        for delimiter in (",", ";", "\t"):
            rows = list(islice(csv.reader(sample.splitlines(), delimiter=delimiter), SAMPLE_ROWS))
            recognized = max((sum(index is not None for index in suggest(row)) for row in rows), default=0)
            multiple = sum(len(row) > 1 for row in rows)
            candidates.append((recognized, multiple, delimiter))
        delimiter = max(candidates, key=lambda candidate: candidate[:2])[2]
        return csv.reader(stream, delimiter=delimiter)
    return csv.reader(stream, dialect)


@contextmanager
def csv_source(path):
    with path.open("rb") as source:
        bom = source.read(2)
    encoding = "utf-16" if bom in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig"
    try:
        with path.open(encoding=encoding, newline="") as source:
            yield csv_rows(source)
    except UnicodeDecodeError as exc:
        raise mail_core.InputError("อ่านตัวอักษรใน CSV ไม่ได้ กรุณาบันทึกเป็น CSV UTF-8 แล้วเปิดอีกครั้ง") from exc


def sample_tables(path):
    if path.suffix.lower() == ".csv":
        with csv_source(path) as source:
            return {"CSV": sample_rows(source)}
    if path.suffix.lower() != ".xlsx":
        raise mail_core.InputError("เลือกไฟล์ Excel .xlsx หรือ CSV")
    with closing(mail_core.load_workbook(path, read_only=True, keep_links=False)) as workbook:
        return {
            sheet.title: sample_rows(sheet.iter_rows())
            for sheet in workbook.worksheets
        }


def sample_rows(source, start=0):
    return [tuple(mail_core.values(row)) for row in islice(source, start, start + SAMPLE_ROWS)]


def sample_later(path, sheet, start):
    if path.suffix.lower() == ".csv":
        with csv_source(path) as source:
            return sample_rows(source, start)
    with closing(mail_core.load_workbook(path, read_only=True, keep_links=False)) as workbook:
        return sample_rows(workbook[sheet].iter_rows(), start)


@dataclass(frozen=True)
class Mapping:
    sheet: str
    header_row: int
    header: tuple
    columns: tuple
    subject: str = ""
    body: str = ""
    shared_pdf: Path | None = None


def selected_values(row, columns):
    return tuple(row[index] if index is not None and index < len(row) else "" for index in columns)


def shared_pdf_hash(shared_pdf):
    if shared_pdf:
        if shared_pdf.suffix.lower() != ".pdf":
            raise mail_core.InputError("ไฟล์แนบต้องเป็น PDF")
        data = mail_core.read_limited(shared_pdf, mail_core.MAX_PDF)
        if not data.startswith(b"%PDF-"):
            raise mail_core.InputError("ไฟล์แนบร่วมไม่ใช่ PDF ที่อ่านได้")
        return sha256(data).digest()
    return None


@dataclass(frozen=True)
class ReviewEntry:
    number: int
    fields: tuple
    manual: bool = False
    attachment: Path | None = None
    variables: tuple = ()


@dataclass(slots=True)
class ReviewRow(mail_core.Row):
    entry: ReviewEntry | None = None

    @property
    def source_fields(self):
        return self.entry.fields


PLACEHOLDER = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def fill_template(entry, subject, body):
    values = dict(entry.variables)
    missing = set()

    def substitute(match):
        name = match.group(1).strip()
        value = values.get(name)
        if not value:
            missing.add(name)
            return match.group(0)
        return value

    subject = PLACEHOLDER.sub(substitute, subject)
    body = PLACEHOLDER.sub(substitute, body)
    issue = "ไม่มีข้อมูลสำหรับ " + ", ".join(sorted(missing)) if missing else ""
    return subject, body, issue


def review_rows(folder, entries, shared_pdf, shared_hash):
    if not entries:
        return []
    rendered = [fill_template(entry, entry.fields[2], entry.fields[3]) for entry in entries]
    expanded = (
        (*entry.fields[:2], subject, body, *entry.fields[4:])
        for entry, (subject, body, _) in zip(entries, rendered, strict=True)
    )
    parsed = mail_core.parse_rows(folder, chain((FIELDS,), expanded))
    rows = []
    for original, entry, (_, _, issue) in zip(parsed, entries, rendered, strict=True):
        row = ReviewRow(**{field.name: getattr(original, field.name) for field in dataclass_fields(mail_core.Row)},
                        entry=entry)
        row.number = entry.number
        if issue:
            row.issue = issue
        if not row.pdf_file:
            row.pdf_hash = None
        attachment = entry.attachment if entry.manual else shared_pdf
        if attachment and not row.issue:
            try:
                if not entry.manual and isinstance(shared_hash, Exception):
                    raise shared_hash
                row.pdf_hash = shared_pdf_hash(attachment) if entry.manual else shared_hash
                row.pdf_file = attachment.name
                row.pdf_path = attachment
            except (OSError, mail_core.InputError) as exc:
                row.issue = str(exc)
        rows.append(row)
    return rows


def mapped_rows(path, mapping):
    path = path.resolve(strict=True)
    shared_hash = shared_pdf_hash(mapping.shared_pdf)

    def parse(source):
        source = iter(source)
        headings = ()
        if mapping.header_row:
            for _ in range(mapping.header_row - 1):
                next(source, None)
            header = tuple(mail_core.values(next(source, ())))
            if selected_values(header, mapping.columns) != selected_values(mapping.header, mapping.columns):
                raise mail_core.InputError("หัวตารางเปลี่ยนไป กรุณาเลือกไฟล์อีกครั้งเพื่อจับคู่คอลัมน์ใหม่")
            headings = tuple((index, name) for index, name in enumerate(header) if name and header.count(name) == 1)

        entries = []
        for number, row in enumerate(source, mapping.header_row + 1):
            cells = tuple(mail_core.values(row))
            fields = list(selected_values(cells, mapping.columns))
            if not any(cells):
                continue
            if not fields[2]:
                fields[2] = mapping.subject
            if not (fields[3] or fields[4]):
                fields[3] = mapping.body
            if mapping.columns[0] is None:
                identity = [fields[1].casefold(), *fields[2:], shared_hash.hex() if shared_hash else ""]
                digest = sha256(json.dumps(identity, ensure_ascii=False).encode("utf-8")).hexdigest()
                fields[0] = "auto-" + digest
            if any(fields):
                variables = tuple((name, cells[index] if index < len(cells) else "") for index, name in headings)
                entries.append(ReviewEntry(number, tuple(fields), variables=variables))
                if len(entries) > 1000:
                    raise mail_core.InputError("รองรับสูงสุด 1,000 รายการต่อไฟล์ กรุณาแบ่งเป็นหลายรอบ")
        if not entries:
            raise mail_core.InputError("ไม่พบรายการในตาราง")
        return review_rows(path.parent, entries, mapping.shared_pdf, shared_hash)

    if path.suffix.lower() == ".csv":
        with csv_source(path) as source:
            return parse(source)
    with closing(mail_core.load_workbook(path, read_only=True, keep_links=False)) as workbook:
        if mapping.sheet not in workbook.sheetnames:
            raise mail_core.InputError("ไม่พบชีตเดิม กรุณาเลือกไฟล์อีกครั้งเพื่อเลือกชีตใหม่")
        return parse(workbook[mapping.sheet].iter_rows())


def dialog_styles(dialog):
    families = dialog.tk.call("font", "families")
    family = "Leelawadee UI" if "Leelawadee UI" in families else "Tahoma"
    regular = (family, 11)
    style = ttk.Style(dialog)
    style.configure("Import.TFrame", background="#ffffff")
    style.configure("Import.TLabel", font=regular, foreground="#20344a", background="#ffffff")
    style.configure("ImportHint.TLabel", font=regular, foreground="#465e76", background="#ffffff")
    style.configure("ImportError.TLabel", font=regular, foreground="#ad2929", background="#ffffff")
    style.configure("Import.TEntry", padding=(8, 4), fieldbackground="#ffffff")
    style.configure("Import.TCombobox", padding=(8, 3))
    style.map("Import.TCombobox", fieldbackground=[("readonly", "#ffffff")],
              foreground=[("readonly", "#20344a")])
    style.configure("Import.TButton", font=regular, padding=(10, 6))
    style.configure("ImportPrimary.TButton", font=(family, 11, "bold"), padding=(12, 7),
                    foreground="#ffffff", background="#145398", bordercolor="#145398")
    style.map("ImportPrimary.TButton", background=[("disabled", "#637b96"), ("active", "#104781")],
              foreground=[("disabled", "#ffffff")])
    dialog.option_add("*TCombobox*Listbox.font", regular)
    return regular


class ImportDialog:
    def __init__(self, owner, path, tables, on_import, center):
        self.path = path
        self.tables = tables
        self.on_import = on_import
        self.shared_pdf = None
        self.dialog = dialog = tk.Toplevel(owner)
        dialog.withdraw()
        dialog.title("จับคู่คอลัมน์จากไฟล์")
        dialog.transient(owner)
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(0, weight=1)
        regular = dialog_styles(dialog)

        panel = ttk.Frame(dialog, padding=20, style="Import.TFrame")
        panel.grid(sticky="nsew")
        panel.columnconfigure(1, weight=1)
        ttk.Label(panel, text="เลือกแถวหัวตารางหรือพิมพ์เลขแถว แล้วเลือกคอลัมน์อีเมลผู้รับ",
                  wraplength=620, style="ImportHint.TLabel").grid(row=0, columnspan=3, sticky="w", pady=(0, 9))
        preferred = "รายการส่ง" if "รายการส่ง" in tables else next(iter(tables))
        self.sheet = tk.StringVar(dialog, preferred)
        self.header_row = tk.StringVar(dialog)
        ttk.Label(panel, text="ชีต", style="Import.TLabel").grid(row=1, column=0, sticky="w")
        sheet_picker = ttk.Combobox(panel, textvariable=self.sheet, values=list(tables), state="readonly",
                                    font=regular, style="Import.TCombobox")
        sheet_picker.grid(row=1, column=1, columnspan=2, sticky="ew", pady=2)
        sheet_picker.bind("<<ComboboxSelected>>", self.select_sheet)
        ttk.Label(panel, text="แถวหัวตาราง", style="Import.TLabel").grid(row=2, column=0, sticky="w")
        self.row_picker = ttk.Combobox(panel, textvariable=self.header_row, font=regular, style="Import.TCombobox")
        self.row_picker.grid(row=2, column=1, sticky="ew", pady=2)
        self.row_picker.bind("<<ComboboxSelected>>", self.select_header)
        self.row_picker.bind("<Return>", self.select_header)
        ttk.Button(panel, text="ใช้แถวนี้", command=self.select_header, style="Import.TButton").grid(
            row=2, column=2, sticky="w", padx=10)

        ttk.Separator(panel).grid(row=3, columnspan=3, sticky="ew", pady=8)
        self.pickers = []
        self.examples = []
        for index, field in enumerate(FIELDS):
            label = f"{field} *" if index == ADDRESS else field
            ttk.Label(panel, text=label, style="Import.TLabel").grid(
                row=index + 4, column=0, sticky="w", padx=(0, 12))
            picker = ttk.Combobox(panel, state="readonly", width=34, font=regular, style="Import.TCombobox")
            picker.grid(row=index + 4, column=1, sticky="ew", pady=2)
            picker.bind("<<ComboboxSelected>>", self.update_examples)
            self.pickers.append(picker)
            example = ttk.Label(panel, width=24, style="ImportHint.TLabel")
            example.grid(row=index + 4, column=2, sticky="w", padx=(10, 0))
            self.examples.append(example)

        ttk.Separator(panel).grid(row=11, columnspan=3, sticky="ew", pady=8)
        self.subject = tk.StringVar(dialog)
        ttk.Label(panel, text="หัวข้อร่วม", style="Import.TLabel").grid(row=12, column=0, sticky="w")
        ttk.Entry(panel, textvariable=self.subject, font=regular, style="Import.TEntry").grid(
            row=12, column=1, columnspan=2, sticky="ew", pady=2)
        ttk.Label(panel, text="ข้อความร่วม", style="Import.TLabel").grid(row=13, column=0, sticky="nw", pady=3)
        self.body = tk.Text(panel, height=3, width=35, wrap="word", font=regular, foreground="#20344a", undo=True,
                            highlightthickness=1, highlightbackground="#a4b3c4", highlightcolor="#145398",
                            relief="flat", padx=8, pady=5)
        self.body.grid(row=13, column=1, columnspan=2, sticky="ew", pady=3)
        ttk.Label(panel, text="PDF ร่วม (ถ้ามี)", style="Import.TLabel").grid(row=14, column=0, sticky="w")
        self.pdf_label = ttk.Label(panel, text="ไม่มีไฟล์แนบร่วม", style="ImportHint.TLabel")
        self.pdf_label.grid(row=14, column=1, sticky="w", pady=3)
        pdf_actions = ttk.Frame(panel, style="Import.TFrame")
        pdf_actions.grid(row=14, column=2, sticky="w", padx=10, pady=3)
        ttk.Button(pdf_actions, text="เลือก PDF", command=self.choose_pdf, style="Import.TButton").pack(side="left")
        ttk.Button(pdf_actions, text="ล้าง", command=self.clear_pdf, style="Import.TButton").pack(side="left", padx=3)
        ttk.Label(panel, text="หัวข้อและข้อความร่วมใช้กับช่องว่างในไฟล์ โปรแกรมสร้างรหัสให้เมื่อไม่ได้เลือกคอลัมน์รหัส",
                  wraplength=620, style="ImportHint.TLabel").grid(row=15, columnspan=3, sticky="w", pady=(6, 0))
        self.error = tk.StringVar(dialog)
        ttk.Label(panel, textvariable=self.error, style="ImportError.TLabel", wraplength=620).grid(
            row=16, columnspan=3, sticky="w", pady=5)
        actions = ttk.Frame(panel, style="Import.TFrame")
        actions.grid(row=17, columnspan=3, sticky="e")
        ttk.Button(actions, text="ยกเลิก", command=dialog.destroy, style="Import.TButton").pack(side="left", padx=6)
        self.confirm = ttk.Button(actions, text="นำเข้าและตรวจรายการ", command=self.submit,
                                  style="ImportPrimary.TButton")
        self.confirm.pack(side="left")
        self.select_sheet()
        center(dialog, owner)

    def select_sheet(self, _event=None):
        rows = self.tables[self.sheet.get()]
        self.header_choices = {
            f"{index + 1}  ·  " + " | ".join(value[:45] for value in row if value)[:100]: index
            for index, row in enumerate(rows) if any(row)
        }
        self.row_picker.configure(values=[NO_HEADER, *self.header_choices])
        if self.header_choices:
            best = max(self.header_choices, key=lambda key: sum(
                index is not None for index in suggest(rows[self.header_choices[key]])))
            first = rows[next(iter(self.header_choices.values()))]
            self.header_row.set(NO_HEADER if any(mail_core.email_valid(value) for value in first) else best)
        else:
            self.header_row.set(NO_HEADER)
        self.select_header()

    def select_header(self, _event=None):
        text = self.header_row.get().strip()
        rows = self.tables[self.sheet.get()]
        if text == NO_HEADER:
            self.header_number, self.header, self.sample = 0, (), rows
        elif text in self.header_choices or (text.isdecimal() and 0 < int(text) <= 1048576):
            index = self.header_choices[text] if text in self.header_choices else int(text) - 1
            try:
                section = rows[index:] if index < len(rows) - 1 else sample_later(self.path, self.sheet.get(), index)
            except (ValueError, OSError, KeyError) as exc:
                self.error.set(str(exc))
                return
            if not section:
                self.error.set("ไม่พบแถวนี้ในไฟล์")
                return
            self.header_number, self.header, self.sample = index + 1, section[0], section[1:]
        else:
            self.error.set("พิมพ์เลขแถวหัวตารางตั้งแต่ 1 หรือเลือกไม่มีหัวตาราง")
            return
        self.applied_header = (self.sheet.get(), text)
        width = max((len(row) for row in [self.header, *self.sample]), default=0)
        self.columns = tuple(range(width))
        labels = [UNMAPPED] + [
            f"{get_column_letter(index + 1)}  ·  {(self.header[index] if index < len(self.header) else '')[:80]}"
            for index in self.columns
        ]
        suggestions = list(suggest(self.header))
        if suggestions[ADDRESS] is None:
            email_columns = {index for row in self.sample for index, value in enumerate(row)
                             if mail_core.email_valid(value)}
            if len(email_columns) == 1 and not email_columns.intersection(suggestions):
                suggestions[ADDRESS] = email_columns.pop()
        for picker, index in zip(self.pickers, suggestions):
            picker.configure(values=labels)
            picker.current(index + 1 if index is not None else 0)
        self.update_examples()

    def mapping(self):
        choices = [picker.current() for picker in self.pickers]
        return tuple(self.columns[index - 1] if index > 0 else None for index in choices)

    def update_examples(self, _event=None):
        for label, index in zip(self.examples, self.mapping()):
            example = next((row[index] for row in self.sample if index is not None and index < len(row)
                            and row[index]), "")
            label.configure(text=example[:24].replace("\n", " "))
        self.error.set("" if self.columns else "ยังไม่พบข้อมูล เลือกชีตหรือพิมพ์เลขแถวที่ต้องการ")
        self.confirm.state(["!disabled"] if self.columns else ["disabled"])

    def choose_pdf(self):
        path = filedialog.askopenfilename(parent=self.dialog, initialdir=self.path.parent,
                                          filetypes=[("PDF", "*.pdf")])
        if path:
            self.shared_pdf = Path(path)
            self.pdf_label.configure(text=self.shared_pdf.name[:38])

    def clear_pdf(self):
        self.shared_pdf = None
        self.pdf_label.configure(text="ไม่มีไฟล์แนบร่วม")

    def submit(self):
        if (self.sheet.get(), self.header_row.get().strip()) != getattr(self, "applied_header", None):
            self.select_header()
            return
        columns = self.mapping()
        selected = [index for index in columns if index is not None]
        if columns[ADDRESS] is None:
            self.error.set("กรุณาเลือกคอลัมน์อีเมลผู้รับ")
        elif len(set(selected)) != len(selected):
            self.error.set("กรุณาใช้คอลัมน์คนละคอลัมน์สำหรับแต่ละช่อง")
        elif self.shared_pdf and columns[5] is not None:
            self.error.set("เลือกไฟล์ PDF ร่วม หรือเลือกคอลัมน์ PDF อย่างใดอย่างหนึ่ง")
        else:
            mapping = Mapping(self.sheet.get(), self.header_number, self.header, columns,
                              self.subject.get().strip(), self.body.get("1.0", "end-1c").strip(),
                              self.shared_pdf)
            self.dialog.destroy()
            self.on_import(mapping)


class DropFeedback:
    def __init__(self, window, copy, refuse):
        self.window = window
        self.host = window.inbox.master
        self.copy = copy
        self.refuse = refuse
        self.redraw_window = WinDLL("user32").RedrawWindow
        self.redraw_window.argtypes = (HWND, HWND, HWND, UINT)
        self.redraw_window.restype = BOOL
        surface = "#edf5ff"
        blue = "#2064a8"
        self.layer = tk.Frame(self.host, bg=surface, highlightbackground=blue, highlightthickness=2)
        center = tk.Frame(self.layer, bg=surface)
        center.place(relx=.5, rely=.5, anchor="center")
        icon = tk.Canvas(center, width=78, height=84, bg=surface, highlightthickness=0)
        icon.create_polygon(20, 8, 47, 8, 63, 24, 63, 71, 20, 71,
                            fill="#ffffff", outline=blue, width=2)
        icon.create_line(47, 8, 47, 24, 63, 24, fill=blue, width=2)
        icon.create_line(41, 34, 41, 56, fill=blue, width=3)
        icon.create_line(32, 48, 41, 57, 50, 48, fill=blue, width=3)
        icon.pack()
        tk.Label(center, text="ปล่อยไฟล์ตรงนี้เพื่อนำเข้า", bg=surface, fg="#132d4b",
                 font=("Leelawadee UI", 24, "bold")).pack()
        tk.Label(center, text="Excel (.xlsx) หรือ CSV (.csv) · ครั้งละ 1 ไฟล์", bg=surface,
                 fg="#3c5875", font=("Leelawadee UI", 12)).pack(pady=(8, 0))

        # Let the main window handle the whole drag so the overlay can appear
        # beneath the pointer without changing the registered target.
        window.inbox.drop_target_unregister()
        window.root.dnd_bind("<<DropEnter>>", self.position)
        window.root.dnd_bind("<<DropPosition>>", self.position)
        window.root.dnd_bind("<<DropLeave>>", self.clear)

    def position(self, event):
        if self.window.busy or self.window.root.grab_current():
            self.clear()
            return self.refuse
        x = event.x_root - self.host.winfo_rootx()
        y = event.y_root - self.host.winfo_rooty()
        if 0 <= x < self.host.winfo_width() and 0 <= y < self.host.winfo_height():
            if not self.layer.winfo_manager():
                self.layer.place(x=0, y=0, relwidth=1, relheight=1)
                self.layer.lift()
                self.repaint()
        else:
            self.clear()
        return self.copy

    def clear(self, _event=None):
        if self.layer.winfo_manager():
            self.layer.place_forget()
            self.repaint()

    def repaint(self):
        # Explorer can keep Windows in its OLE drag loop while the mouse is held.
        # Lay out the overlay and repaint now, without dispatching another drag event.
        invalidate, all_children, update_now = 0x0001, 0x0080, 0x0100
        self.host.update_idletasks()
        self.redraw_window(self.host.winfo_id(), None, None, invalidate | all_children | update_now)
        self.host.update_idletasks()


@dataclass
class ReviewState:
    entries: list
    drafts: dict
    checked: set
    selected: int | None


def editor_values(row):
    return row.source_fields[2], row.source_fields[3] if not row.source_fields[4] else row.body


def restore_rows(source, mapping, entries):
    folder = source.parent if source else Path.cwd()
    shared_pdf = mapping.shared_pdf if mapping else None
    digest = None
    if shared_pdf and any(not entry.manual for entry in entries):
        try:
            digest = shared_pdf_hash(shared_pdf)
        except (OSError, mail_core.InputError) as exc:
            digest = exc
    return review_rows(folder, entries, shared_pdf, digest)


class EntryUndo:
    """Track text edits in the single-line Tk widgets that lack native undo."""

    def __init__(self, widget):
        self.widget = widget
        self.name = str(widget.cget("textvariable"))
        if not self.name:
            self.value = tk.StringVar(widget, value=widget.get())
            widget.configure(textvariable=self.value)
            self.name = str(self.value)
        if not self.name.startswith("::"):
            self.name = "::" + self.name
        self.reset()
        self.recording = True
        self.trace = widget.register(self.changed)
        widget.tk.call("trace", "add", "variable", self.name, "write", self.trace)
        widget.bind("<Destroy>", self.detach, add="+")

    def detach(self, _event):
        self.widget.tk.call("trace", "remove", "variable", self.name, "write", self.trace)

    def reset(self):
        self.previous = str(self.widget.tk.globalgetvar(self.name))
        self.undo = []
        self.redo = []

    def changed(self, *_args):
        current = str(self.widget.tk.globalgetvar(self.name))
        if self.recording and current != self.previous:
            self.undo.append(self.previous)
            del self.undo[:-200]
            self.redo.clear()
        self.previous = current

    def one_edit(self, action):
        before = self.previous
        self.recording = False
        try:
            action()
        finally:
            self.recording = True
            self.previous = before
            self.changed()

    def travel(self, redo=False):
        source, destination = (self.redo, self.undo) if redo else (self.undo, self.redo)
        if source:
            destination.append(self.previous)
            self.recording = False
            try:
                self.widget.tk.globalsetvar(self.name, source.pop())
                self.widget.icursor("end")
            finally:
                self.recording = True


class EditorShortcuts:
    EDITORS = (tk.Entry, ttk.Entry, tk.Text)
    KEYS = {0x41: "select", 0x43: "copy", 0x56: "paste", 0x58: "cut", 0x59: "redo", 0x5A: "undo"}

    def __init__(self, root, review):
        self.root = root
        self.review = review
        self.tag = "MailDeskEditing"
        self.keyboard_windows = {}
        self.focused_window = None
        self.pending_keys = deque()
        user32 = WinDLL("user32")
        self.key_state = user32.GetKeyState
        self.key_state.argtypes = (UINT,)
        self.key_state.restype = c_short
        self.activate_layout = user32.ActivateKeyboardLayout
        self.activate_layout.argtypes = (HWND, UINT)
        self.activate_layout.restype = HWND
        root.bind_class(self.tag, "<Control-KeyPress>", self.handle)
        root.bind_all("<Map>", self.register, add="+")
        root.bind_all("<Control-Shift-space>", self.switch_layout, add="+")
        self.install_native_shortcuts(user32)

    def install_native_shortcuts(self, user32):
        # Intercept only shortcuts addressed to MailDesk controls on its own
        # UI thread, before Windows/Tk translates the key into local text.
        hook_type = WINFUNCTYPE(c_ssize_t, c_int, WPARAM, LPARAM)
        self.native_callback = hook_type(self.keyboard_message)
        self.next_hook = user32.CallNextHookEx
        self.next_hook.argtypes = (HHOOK, c_int, WPARAM, LPARAM)
        self.next_hook.restype = c_ssize_t
        self.unhook = user32.UnhookWindowsHookEx
        self.unhook.argtypes = (HHOOK,)
        self.unhook.restype = BOOL
        install = user32.SetWindowsHookExW
        install.argtypes = (c_int, hook_type, HWND, DWORD)
        install.restype = HHOOK
        current_thread = WinDLL("kernel32").GetCurrentThreadId
        current_thread.restype = DWORD
        self.native_hook = install(3, self.native_callback, None, current_thread())  # WH_GETMESSAGE
        if self.native_hook:
            self.key_timer = self.root.after(15, self.process_keys)
        self.root.bind("<Destroy>", self.close_hook, add="+")

    def close_hook(self, event):
        if event.widget is self.root and self.native_hook:
            self.unhook(self.native_hook)
            self.native_hook = None
            self.root.after_cancel(self.key_timer)

    def process_keys(self):
        while self.pending_keys:
            widget, key, shifted = self.pending_keys.popleft()
            if widget.winfo_exists():
                if key == 0x20:
                    self.switch_layout()
                else:
                    self.apply_shortcut(widget, self.KEYS[key], shifted)
        self.key_timer = self.root.after(15, self.process_keys)

    def keyboard_message(self, code, removed, message_pointer):
        if code == 0 and removed == 1:  # HC_ACTION, PM_REMOVE
            message = cast(message_pointer, POINTER(MSG)).contents
            if message.message == 0x0100:  # WM_KEYDOWN
                self.route_native_key(message)
        return self.next_hook(None, code, removed, message_pointer)

    def route_native_key(self, message):
        key = message.wParam
        if key != 0x20 and key not in self.KEYS:
            return
        if self.key_state(0x11) >= 0 or self.key_state(0x12) < 0:  # Ctrl, without Alt/AltGr
            return
        widget = self.keyboard_windows.get(message.hWnd)
        # A grabbed Tk dialog receives Windows key messages on the toplevel
        # HWND; the focused editor is recorded by Tk's focus events.
        if widget is None and self.focused_window and self.focused_window[0] == message.hWnd:
            widget = self.focused_window[1]
        if widget is None:
            return
        shifted = self.key_state(0x10) < 0
        if key == 0x20 and not shifted:
            return
        # Leave Tcl calls to a timer outside the native message hook.
        self.pending_keys.append((widget, key, shifted))
        message.message = 0  # WM_NULL prevents the original key from also generating text.

    def register(self, event):
        widget = event.widget
        if isinstance(widget, self.EDITORS) or widget is self.review.window.table:
            tags = widget.bindtags()
            if self.tag not in tags:
                widget.bindtags((self.tag, *tags))
                hwnd = widget.winfo_id()
                self.keyboard_windows[hwnd] = widget
                widget.bind("<FocusIn>", self.remember_focus, add="+")
                widget.bind("<FocusOut>", self.forget_focus, add="+")
                widget.bind("<Destroy>", lambda _event: self.keyboard_windows.pop(hwnd, None), add="+")
                if isinstance(widget, (tk.Entry, ttk.Entry)):
                    widget.maildesk_undo = EntryUndo(widget)
                if isinstance(widget, self.EDITORS):
                    widget.bind("<Button-3>", self.edit_menu, add="+")

    def remember_focus(self, event):
        widget = event.widget
        self.focused_window = (widget.winfo_toplevel().winfo_id(), widget)

    def forget_focus(self, event):
        if self.focused_window and self.focused_window[1] is event.widget:
            self.focused_window = None

    def switch_layout(self, _event=None):
        next_layout = 1  # HKL_NEXT, cycle through the already installed Windows layouts.
        self.activate_layout(next_layout, 0)
        return "break"

    def handle(self, event):
        action = self.KEYS.get(event.keycode)
        if action is None or self.key_state(0x12) < 0:  # Leave AltGr and system combos alone.
            return
        return self.apply_shortcut(event.widget, action, bool(event.state & 0x01))

    def edit_menu(self, event):
        menu = self.menu_for_editor(event.widget)
        menu.tk_popup(event.x_root, event.y_root)
        return "break"

    def menu_for_editor(self, widget):
        menu = getattr(widget, "maildesk_menu", None)
        if menu is None:
            widget.maildesk_menu = menu = tk.Menu(widget, tearoff=False)
            for label, action, accelerator in (
                ("คัดลอก", "copy", "Ctrl+C"), ("วาง", "paste", "Ctrl+V"),
                ("เลิกทำ", "undo", "Ctrl+Z"), ("ทำซ้ำ", "redo", "Ctrl+Y"),
                ("เลือกทั้งหมด", "select", "Ctrl+A"),
            ):
                menu.add_command(label=label, accelerator=accelerator,
                                 command=lambda action=action: self.apply_shortcut(widget, action))
        state = "disabled" if str(widget.cget("state")) in ("disabled", "readonly") else "normal"
        for index in (1, 2, 3):
            menu.entryconfigure(index, state=state)
        return menu

    def apply_shortcut(self, widget, action, shifted=False):
        if not widget.winfo_exists():
            return
        if action == "undo" and shifted:
            action = "redo"
        if widget is self.review.window.table:
            if action == "undo":
                return self.review.undo()
            if action == "redo":
                return self.review.redo()
            if action == "copy" and self.review.editing is not None:
                widget.clipboard_clear()
                widget.clipboard_append(self.review.editing.address)
                return "break"
            return

        is_text = isinstance(widget, tk.Text)
        editable = str(widget.cget("state")) not in ("disabled", "readonly")
        editing = getattr(widget, "maildesk_undo", None)
        if action == "select":
            if is_text:
                widget.tag_add("sel", "1.0", "end-1c")
            else:
                widget.selection_range(0, "end")
        elif action == "copy" or (editable and action in ("cut", "paste")):
            virtual_event = {"copy": "<<Copy>>", "cut": "<<Cut>>", "paste": "<<Paste>>"}[action]
            if editing and action != "copy":
                editing.one_edit(lambda: widget.event_generate(virtual_event))
            else:
                widget.event_generate(virtual_event)
        elif editable and action in ("undo", "redo"):
            if is_text:
                try:
                    (widget.edit_redo if action == "redo" else widget.edit_undo)()
                except tk.TclError:
                    pass
            elif editing:
                editing.travel(redo=action == "redo")
        return "break"


class ManualEmailDialog:
    def __init__(self, owner, center, add, switch_layout):
        self.add = add
        self.attachment = None
        self.dialog = dialog = tk.Toplevel(owner)
        dialog.withdraw()
        dialog.title("เพิ่มอีเมลเอง")
        dialog.transient(owner)
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        regular = dialog_styles(dialog)
        panel = ttk.Frame(dialog, padding=20, style="Import.TFrame")
        panel.pack(fill="both", expand=True)
        panel.columnconfigure(1, weight=1)
        self.address, self.subject, self.link = (tk.StringVar(dialog) for _ in range(3))
        for row, label, variable in ((0, "อีเมลผู้รับ", self.address), (1, "หัวข้อ", self.subject),
                                     (3, "ลิงก์ (ถ้ามี)", self.link)):
            ttk.Label(panel, text=label, style="Import.TLabel").grid(row=row, column=0, sticky="w", padx=(0, 12))
            field = ttk.Entry(panel, textvariable=variable, width=44, font=regular, style="Import.TEntry")
            field.grid(row=row, column=1, columnspan=2, sticky="ew", pady=4)
            if row == 0:
                address_field = field
        ttk.Label(panel, text="เนื้อหา", style="Import.TLabel").grid(row=2, column=0, sticky="nw", pady=6)
        self.body = tk.Text(panel, width=44, height=5, font=regular, wrap="word", padx=7, pady=5,
                            highlightthickness=1, highlightbackground="#a4b3c4", relief="flat", undo=True)
        self.body.grid(row=2, column=1, columnspan=2, sticky="ew", pady=4)
        ttk.Label(panel, text="PDF (ถ้ามี)", style="Import.TLabel").grid(row=4, column=0, sticky="w")
        self.pdf_label = ttk.Label(panel, text="ยังไม่ได้เลือกไฟล์", style="ImportHint.TLabel")
        self.pdf_label.grid(row=4, column=1, sticky="w")
        files = ttk.Frame(panel, style="Import.TFrame")
        files.grid(row=4, column=2, sticky="e")
        ttk.Button(files, text="เลือก PDF", command=self.choose_pdf, style="Import.TButton").pack(side="left")
        ttk.Button(files, text="ล้าง", command=lambda: self.set_pdf(None),
                   style="Import.TButton").pack(side="left", padx=(4, 0))
        self.error = tk.StringVar(dialog)
        ttk.Label(panel, textvariable=self.error, style="ImportError.TLabel", wraplength=440).grid(
            row=5, columnspan=3, sticky="w", pady=6)
        actions = ttk.Frame(panel, style="Import.TFrame")
        actions.grid(row=6, columnspan=3, sticky="ew")
        ttk.Button(actions, text="สลับภาษา", command=switch_layout, style="Import.TButton").pack(side="left")
        ttk.Button(actions, text="เพิ่มเข้ารายการ", command=self.submit,
                   style="ImportPrimary.TButton").pack(side="right")
        ttk.Button(actions, text="ยกเลิก", command=dialog.destroy, style="Import.TButton").pack(side="right", padx=6)
        center(dialog, owner)
        address_field.focus_set()

    def choose_pdf(self):
        path = filedialog.askopenfilename(parent=self.dialog, filetypes=[("PDF", "*.pdf")])
        if path:
            self.set_pdf(Path(path))

    def set_pdf(self, path):
        self.attachment = path
        self.pdf_label.configure(text=path.name[:32] if path else "ยังไม่ได้เลือกไฟล์")

    def submit(self):
        address = self.address.get().strip()
        subject = self.subject.get().strip()
        body = self.body.get("1.0", "end-1c").strip()
        link = self.link.get().strip()
        if not mail_core.email_valid(address):
            self.error.set("ระบุอีเมลผู้รับหนึ่งที่อยู่ต่อรายการ")
        elif not subject or not body:
            self.error.set("กรอกหัวข้อและเนื้อหาอีเมล")
        else:
            fields = ("manual-" + urandom(16).hex(), address, subject, body, "", "", link)
            self.dialog.destroy()
            self.add(fields, self.attachment)


class MessageReview:
    def __init__(self, window, app):
        self.window = window
        self.checked = set()
        self.drafts = {}
        self.undo_stack = []
        self.redo_stack = []
        self.editing = None
        self.center = app["show_centered_window"]
        self.add_button = ttk.Button(window.settings_btn.master, text="＋ เพิ่มอีเมลเอง", command=self.open_manual)
        self.add_button.grid(row=0, column=3, rowspan=2, padx=(8, 0))
        table = window.table
        review_columns = (*table["columns"], "checked")
        table.configure(columns=review_columns, displaycolumns=("checked", *review_columns[:-1]))
        table.heading("checked", text="เลือก", anchor="center")
        table.column("checked", width=48, minwidth=46, anchor="center", stretch=False)
        table.bind("<Button-1>", self.click_checkbox, add="+")
        table.bind("<space>", self.toggle_focused)

        controls = tk.Frame(table.master, bg=app["WHITE"])
        controls.grid(row=0, column=0, columnspan=2, sticky="e", padx=10, pady=4)
        style = ttk.Style(controls)
        style.configure("ReviewArrow.TButton", font=("Segoe UI Symbol", 16), padding=(5, 1))
        style.configure("Review.TCheckbutton", font=(app["FONT"], 10), background=app["WHITE"])
        self.select_all = ttk.Checkbutton(controls, text="เลือกทั้งหมด", command=self.toggle_all,
                                          style="Review.TCheckbutton")
        self.select_all.pack(side="left", padx=(0, 8))
        self.undo_button = ttk.Button(controls, text="↶", width=3, style="ReviewArrow.TButton", command=self.undo)
        self.redo_button = ttk.Button(controls, text="↷", width=3, style="ReviewArrow.TButton", command=self.redo)
        self.undo_button.pack(side="left")
        self.redo_button.pack(side="left", padx=(4, 8))
        self.delete_one = ttk.Button(controls, text="ลบฉบับนี้", command=self.delete_focused)
        self.delete_checked = ttk.Button(controls, text="ลบที่ติ๊ก", command=self.remove_checked)
        self.delete_all = ttk.Button(controls, text="ลบทั้งหมด", command=self.remove_all)
        for button in (self.delete_one, self.delete_checked, self.delete_all):
            button.pack(side="left", padx=(4, 0))

        preview = window.message.master
        for widget in preview.winfo_children():
            if isinstance(widget, tk.Label) and widget.cget("text") == "ตรวจอีเมลก่อนส่ง":
                widget.configure(text="ตรวจและแก้ไขอีเมล")
        preview.grid_rowconfigure(1, weight=0)
        preview.grid_rowconfigure(2, weight=1)
        window.message.configure(height=4)
        window.pdf_btn.grid_configure(row=3)
        editor = tk.Frame(preview, bg=app["WHITE"])
        editor.grid(row=2, column=0, columnspan=2, sticky="nsew", padx=12)
        editor.grid_columnconfigure(0, weight=1)
        editor.grid_rowconfigure(3, weight=1)

        window.label(editor, "หัวข้อ", bold=True).grid(row=0, column=0, sticky="w", pady=(3, 2))
        self.subject = ttk.Entry(editor, font=(app["FONT"], 10))
        self.subject.grid(row=1, column=0, columnspan=2, sticky="ew")
        window.label(editor, "เนื้อหา", bold=True).grid(row=2, column=0, sticky="w", pady=(7, 2))
        self.body = tk.Text(editor, wrap="word", width=20, height=4, font=(app["FONT"], 10),
                            relief="solid", borderwidth=1, padx=6, pady=5, undo=True)
        self.body.grid(row=3, column=0, sticky="nsew")
        body_scroll = ttk.Scrollbar(editor, orient="vertical", command=self.body.yview)
        body_scroll.grid(row=3, column=1, sticky="ns")
        self.body.configure(yscrollcommand=body_scroll.set)
        self.save_button = ttk.Button(editor, text="บันทึกการแก้ไข", command=self.apply_edit)
        self.save_button.grid(row=4, column=0, columnspan=2, sticky="e", pady=(6, 0))
        self.preview_button = ttk.Button(editor, text="ดูตัวอย่าง", command=self.show_template_preview)
        self.preview_button.grid(row=4, column=0, sticky="w", pady=(6, 0))

    def reset(self):
        self.checked.clear()
        self.drafts.clear()
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.editing = None

    def values(self):
        return self.subject.get(), self.body.get("1.0", "end-1c")

    def capture_draft(self):
        row = self.editing
        if row is not None:
            values = self.values()
            if values == editor_values(row):
                self.drafts.pop(row.number, None)
            else:
                self.drafts[row.number] = values

    def confirm_discard(self, action):
        self.capture_draft()
        if not self.undo_stack and not self.drafts:
            return True
        return messagebox.askyesno(
            action,
            "การแก้ไขและรายการที่ลบในหน้าตรวจจะคงอยู่ระหว่างเปิดไฟล์นี้เท่านั้น\n"
            "ต้องการไปต่อหรือไม่?",
            parent=self.window.root,
        )

    def display(self, row):
        if row is not self.editing:
            self.capture_draft()
            self.editing = row
            self.subject.state(["!disabled"])
            self.body.configure(state="normal")
            subject, body = self.drafts.get(row.number, editor_values(row)) if row else ("", "")
            self.subject.delete(0, "end")
            self.subject.insert(0, subject)
            if hasattr(self.subject, "maildesk_undo"):
                self.subject.maildesk_undo.reset()
            self.body.delete("1.0", "end")
            self.body.insert("1.0", body)
            self.body.edit_reset()

        # Keep the native status, recipient and attachment details above the editor.
        message = self.window.message
        subject_tag = message.tag_nextrange("subject", "1.0")
        if subject_tag:
            message.configure(state="normal")
            message.delete(subject_tag[0], "end")
            if row and row.url:
                message.insert("end", f"ลิงก์   {row.url}", "link")
            message.configure(state="disabled")
        enabled = row is not None and not self.window.busy
        self.subject.state(["!disabled" if enabled else "disabled"])
        self.body.configure(state="normal" if enabled else "disabled")
        self.save_button.state(["!disabled" if enabled else "disabled"])
        self.preview_button.state(["!disabled" if enabled else "disabled"])
        self.update_delete_buttons()

    def update_delete_buttons(self):
        active = not self.window.busy
        for button, enabled in (
            (self.add_button, active),
            (self.select_all, active and bool(self.window.rows)),
            (self.undo_button, active and bool(self.undo_stack)),
            (self.redo_button, active and bool(self.redo_stack)),
            (self.delete_one, active and self.editing is not None),
            (self.delete_checked, active and bool(self.checked)),
            (self.delete_all, active and bool(self.window.rows)),
        ):
            button.state(["!disabled" if enabled else "disabled"])
        count = len(self.checked)
        all_checked = bool(count) and count == len(self.window.rows)
        self.select_all.state(["selected" if all_checked else "!selected",
                               "alternate" if count and not all_checked else "!alternate"])
        self.save_button.configure(text=f"บันทึกให้ {count} รายการที่ติ๊ก" if count else "บันทึกการแก้ไข")
        self.delete_checked.configure(text=f"ลบที่ติ๊ก ({len(self.checked)})" if self.checked else "ลบที่ติ๊ก")
        if hasattr(self.window, "delivery"):
            self.window.delivery.update_buttons()

    def sync_checks(self):
        table = self.window.table
        self.checked.intersection_update(row.number for row in self.window.rows)
        for item in table.get_children():
            table.set(item, "checked", "☑" if int(item) in self.checked else "☐")
        self.update_delete_buttons()

    def toggle(self, item):
        if self.window.busy or not item:
            return
        number = int(item)
        self.checked.symmetric_difference_update({number})
        self.window.table.set(item, "checked", "☑" if number in self.checked else "☐")
        self.update_delete_buttons()

    def toggle_all(self):
        if self.window.busy:
            return
        numbers = {row.number for row in self.window.rows}
        self.checked = set() if self.checked == numbers else numbers
        self.sync_checks()

    def click_checkbox(self, event):
        table = self.window.table
        if table.identify_region(event.x, event.y) == "cell" and table.identify_column(event.x) == "#1":
            self.toggle(table.identify_row(event.y))
            return "break"

    def toggle_focused(self, _event=None):
        selection = self.window.table.selection()
        if selection:
            self.toggle(selection[0])
        return "break"

    def apply_edit(self):
        window = self.window
        row = self.editing
        if window.busy or row is None:
            return
        subject, body = self.values()
        previous_subject, previous_body = editor_values(row)
        updates = {}
        if subject != previous_subject:
            updates[2] = subject
        if body != previous_body:
            updates.update({3: body, 4: ""})
        if not updates:
            return
        targets = self.checked or {row.number}
        entries = []
        for item in window.rows:
            fields = item.source_fields
            if item.number in targets:
                fields = list(fields)
                for index, value in updates.items():
                    fields[index] = value
                fields = tuple(fields)
            entries.append(replace(item.entry, fields=fields))
        status = f"บันทึกการแก้ไขแล้ว {len(targets)} รายการ"
        self.replace_rows(entries, targets, status, saved=updates, editor_number=row.number)

    def show_template_preview(self):
        row = self.editing
        if row is None:
            return
        subject, body, issue = fill_template(row.entry, *self.values())
        details = f"ถึง  {row.address}\nหัวข้อ  {subject}\n\n{body}"
        if row.url:
            details += f"\n\nลิงก์  {row.url}"
        if row.pdf_file:
            details += f"\nไฟล์แนบ  {row.pdf_file}"
        if issue:
            details += f"\n\n{issue}"
        if row.entry.variables:
            choices = ", ".join("{{" + name + "}}" for name, _ in row.entry.variables)
            details += f"\n\nใช้ชื่อคอลัมน์ในหัวข้อหรือเนื้อหาได้\n{choices}"
        detail_dialog(self.window.root, self.center, "ตัวอย่างอีเมล", details)

    def delete_focused(self):
        if self.editing is not None:
            self.remove({self.editing.number})

    def remove_checked(self):
        self.remove(set(self.checked))

    def remove_all(self):
        self.remove({row.number for row in self.window.rows})

    def remove(self, numbers):
        window = self.window
        if window.busy or not numbers:
            return
        if not messagebox.askyesno(
            "ลบรายการอีเมล",
            f"ลบ {len(numbers)} ฉบับจากรายการนี้หรือไม่?\nไฟล์ Excel ต้นฉบับจะยังอยู่ครบ",
            parent=window.root,
        ):
            return
        self.capture_draft()
        entries = [row.entry for row in window.rows if row.number not in numbers]
        self.replace_rows(entries, numbers, f"ลบ {len(numbers)} ฉบับจากรายการแล้ว", removed=numbers)

    def open_manual(self):
        if self.window.busy:
            return
        if len(self.window.rows) >= 1000:
            messagebox.showerror("เพิ่มอีเมลไม่ได้", "รายการนี้รองรับสูงสุด 1,000 ฉบับ", parent=self.window.root)
            return
        ManualEmailDialog(self.window.root, self.center, self.add_manual, self.window.editor_shortcuts.switch_layout)

    def add_manual(self, fields, attachment):
        entries = [row.entry for row in self.window.rows]
        number = max((entry.number for entry in entries), default=0) + 1
        entries.append(ReviewEntry(number, fields, manual=True, attachment=attachment))
        self.replace_rows(entries, set(), "เพิ่มอีเมลเข้ารายการแล้ว", selected=number)

    def snapshot(self):
        self.capture_draft()
        return ReviewState(
            [row.entry for row in self.window.rows],
            self.drafts.copy(), self.checked.copy(),
            self.editing.number if self.editing is not None else None,
        )

    def undo(self, _event=None):
        self.travel(self.undo_stack, self.redo_stack, "เลิกทำรายการล่าสุดแล้ว")
        return "break"

    def redo(self, _event=None):
        self.travel(self.redo_stack, self.undo_stack, "ทำรายการซ้ำแล้ว")
        return "break"

    def travel(self, source, destination, status):
        if self.window.busy or not source:
            return
        current = self.snapshot()
        target = source[-1]

        def commit():
            source.pop()
            destination.append(current)

        self.load_state(target, status, commit)

    def replace_rows(self, entries, finalized, status, *, removed=(), saved=None, editor_number=None, selected=None):
        before = self.snapshot()
        drafts = {number: draft for number, draft in before.drafts.items() if number not in removed}
        if saved:
            # Keep other recipients' unsaved text for fields the batch didn't edit.
            for number in finalized.intersection(drafts):
                subject, body = drafts[number]
                drafts[number] = (saved.get(2, subject), saved.get(3, body))
            if editor_number in finalized:
                # After undo the editor should show the previous saved text.
                before.drafts.pop(editor_number, None)
                drafts.pop(editor_number, None)
        after = ReviewState(entries, drafts, before.checked.difference(removed),
                            before.selected if selected is None else selected)

        def commit():
            self.undo_stack.append(before)
            self.redo_stack.clear()

        self.load_state(after, status, commit)

    def load_state(self, state, status, commit):
        window = self.window

        def work():
            return restore_rows(window.source, getattr(window, "import_mapping", None), state.entries)

        def done(rows):
            commit()
            self.restore_state(state, rows)
            window.banner.configure(text=status)

        window.run("กำลังตรวจรายการอีเมล…", work, done, "ปรับรายการไม่ได้")


    def restore_state(self, state, rows):
        window = self.window
        self.drafts = state.drafts.copy()
        self.checked = state.checked.copy()
        self.editing = None
        window.loaded(rows)
        table = window.table
        item = str(state.selected)
        if state.selected is not None and table.exists(item):
            table.selection_set(item)
            table.focus(item)
            table.see(item)
            window.preview()


def detail_dialog(owner, center, title, text, confirmed=None):
    dialog = tk.Toplevel(owner)
    dialog.withdraw()
    dialog.title(title)
    dialog.transient(owner)
    dialog.bind("<Escape>", lambda _event: dialog.destroy())
    font = dialog_styles(dialog)
    panel = ttk.Frame(dialog, style="Import.TFrame", padding=16)
    panel.pack(fill="both", expand=True)
    panel.columnconfigure(0, weight=1)
    panel.rowconfigure(0, weight=1)
    body = tk.Text(panel, height=13, width=72, wrap="word", font=font, relief="flat", padx=8, pady=4)
    body.grid(row=0, column=0, sticky="nsew")
    scroll = ttk.Scrollbar(panel, command=body.yview)
    scroll.grid(row=0, column=1, sticky="ns")
    body.configure(yscrollcommand=scroll.set)
    body.insert("1.0", text)
    body.configure(state="disabled")
    actions = ttk.Frame(panel, style="Import.TFrame")
    actions.grid(row=1, columnspan=2, sticky="e", pady=(10, 0))
    cancel = ttk.Button(actions, text="ยกเลิก" if confirmed else "ปิด", command=dialog.destroy,
                        style="Import.TButton")
    cancel.pack(side="left")
    if confirmed:
        def send_now():
            dialog.destroy()
            confirmed()
        ttk.Button(actions, text="ยืนยันส่งอีเมล", command=send_now,
                   style="ImportPrimary.TButton").pack(side="left", padx=(8, 0))
    center(dialog, owner)
    cancel.focus_set()
    return dialog


def write_work(path, payload):
    def encode(value):
        if isinstance(value, Path):
            return str(value)
        return asdict(value)

    temporary = None
    try:
        with NamedTemporaryFile("w", delete=False, dir=path.parent, encoding="utf-8") as target:
            temporary = Path(target.name)
            json.dump(payload, target, ensure_ascii=False, default=encode)
        replace_file(temporary, path)
    finally:
        if temporary:
            temporary.unlink(missing_ok=True)


def read_work(path):
    def path_value(value):
        if value is None:
            return None
        if not isinstance(value, str) or not Path(value).is_absolute():
            raise ValueError("ตำแหน่งไฟล์ในงานไม่ถูกต้อง")
        return Path(value)

    with path.open(encoding="utf-8-sig") as file:
        data = json.load(file)
    if not isinstance(data, dict) or data.get("version") != 1:
        raise ValueError("รูปแบบไฟล์งานไม่รองรับ")
    source = path_value(data["source"])
    mapping = data["mapping"]
    if mapping is not None:
        mapping = Mapping(mapping["sheet"], mapping["header_row"], tuple(mapping["header"]),
                          tuple(mapping["columns"]), mapping["subject"], mapping["body"],
                          path_value(mapping["shared_pdf"]))
        if len(mapping.columns) != len(FIELDS) or type(mapping.header_row) is not int or mapping.header_row < 0:
            raise ValueError("ข้อมูลการนำเข้าไม่ถูกต้อง")
        if any(index is not None and (type(index) is not int or index < 0) for index in mapping.columns):
            raise ValueError("ตำแหน่งคอลัมน์ไม่ถูกต้อง")
    if bool(source) != bool(mapping):
        raise ValueError("ข้อมูลไฟล์ต้นทางไม่ครบ")

    entries = []
    used = set()
    if not isinstance(data["entries"], list) or len(data["entries"]) > 1000:
        raise ValueError("เปิดได้สูงสุด 1,000 รายการ")
    for item in data["entries"]:
        number, fields = item["number"], item["fields"]
        if (type(number) is not int or number < 1 or number in used or not isinstance(fields, list)
                or len(fields) != len(FIELDS) or type(item["manual"]) is not bool
                or not all(isinstance(value, str) for value in fields)):
            raise ValueError("ข้อมูลรายการไม่ถูกต้อง")
        pairs = item.get("variables", ())
        if any(len(pair) != 2 or not all(isinstance(value, str) for value in pair) for pair in pairs):
            raise ValueError("ข้อมูลคอลัมน์สำหรับแม่แบบไม่ถูกต้อง")
        used.add(number)
        entries.append(ReviewEntry(number, tuple(fields), item["manual"], path_value(item["attachment"]),
                                   tuple(tuple(pair) for pair in pairs)))
    drafts = {}
    for number, values in data.get("drafts", {}).items():
        if int(number) in used and len(values) == 2 and all(isinstance(value, str) for value in values):
            drafts[int(number)] = tuple(values)
    state = ReviewState(entries, drafts, used.intersection(data.get("checked", ())), data.get("selected"))
    batch = data.get("batch")
    if batch is not None and (
        not isinstance(batch, dict) or not isinstance(batch.get("sender"), str)
        or not isinstance(batch.get("refs"), list)
        or len(batch["refs"]) > 1000 or not all(isinstance(ref, str) for ref in batch["refs"])
    ):
        raise ValueError("ข้อมูลรอบการส่งไม่ถูกต้อง")
    document = path_value(data.get("document"))
    if document and document.suffix.lower() != ".maildesk":
        raise ValueError("ชื่อไฟล์งานไม่ถูกต้อง")
    return source, mapping, state, batch, document


class WorkFiles:
    def __init__(self, window):
        self.window = window
        root = window.root
        self.path = None
        self.recovery = Path(environ.get("LOCALAPPDATA", Path.home())) / "ExcelMailDesk" / "latest-work.json"
        self.last_saved = None
        self.last_recovered = None
        self.has_work = False
        # Insert the work actions between the title and the current workspace.
        for widget in sorted(root.grid_slaves(), key=lambda child: int(child.grid_info()["row"]), reverse=True):
            row = int(widget.grid_info()["row"])
            if row > 0:
                widget.grid_configure(row=row + 1)
        root.grid_rowconfigure(1, weight=0)
        root.grid_rowconfigure(2, weight=1)
        tools = ttk.Frame(root, padding=(14, 4))
        tools.grid(row=1, column=0, sticky="ew")
        self.toolbar = tools
        self.open_button = ttk.Button(tools, text="เปิดงาน", command=self.open)
        self.recover_button = ttk.Button(tools, text="เปิดงานล่าสุด", command=self.recover)
        self.save_button = ttk.Button(tools, text="บันทึก", command=self.save)
        self.save_as_button = ttk.Button(tools, text="บันทึกเป็น", command=self.save_as)
        for button in (self.open_button, self.recover_button, self.save_button, self.save_as_button):
            button.pack(side="left", padx=(0, 6))
        self.name = ttk.Label(tools, text="")
        self.name.pack(side="left", padx=8)
        root.bind("<Control-s>", lambda _event: self.save(), add="+")
        root.bind("<Control-Shift-S>", lambda _event: self.save_as(), add="+")
        self.autosave_timer = root.after(1200, self.autosave_tick)
        root.bind("<Destroy>", self.stop_autosave, add="+")

    def stop_autosave(self, event):
        if event.widget is self.window.root:
            self.window.root.after_cancel(self.autosave_timer)

    def snapshot(self):
        window = self.window
        state = window.review.snapshot()
        return {
            "version": 1,
            "source": str(window.source) if window.source else None,
            "mapping": window.import_mapping if window.source else None,
            "entries": state.entries,
            "drafts": state.drafts,
            "checked": sorted(state.checked),
            "selected": state.selected,
            "batch": window.delivery.last_batch,
        }

    def update_buttons(self):
        self.has_work = bool(self.has_work or self.window.source or self.window.rows)
        can_save = not self.window.busy and self.has_work
        for button in (self.save_button, self.save_as_button):
            button.state(["!disabled" if can_save else "disabled"])
        self.open_button.state(["disabled" if self.window.busy else "!disabled"])
        can_recover = not self.window.busy and self.recovery.is_file()
        self.recover_button.state(["!disabled" if can_recover else "disabled"])
        self.name.configure(text=self.path.name if self.path else ("งานยังไม่มีชื่อ" if self.has_work else ""))

    def save(self):
        if self.path:
            self.save_to(self.path)
        else:
            self.save_as()
        return "break"

    def save_as(self):
        if not self.window.busy and self.has_work:
            chosen = filedialog.asksaveasfilename(parent=self.window.root, title="บันทึกงาน MailDesk",
                                                  defaultextension=".maildesk",
                                                  filetypes=[("MailDesk", "*.maildesk")])
            if chosen:
                path = Path(chosen).resolve()
                if path.suffix.lower() == ".maildesk":
                    self.save_to(path)
                else:
                    messagebox.showerror("บันทึกงานไม่ได้", "ใช้ชื่อไฟล์ที่ลงท้ายด้วย .maildesk",
                                         parent=self.window.root)
        return "break"

    def save_to(self, path):
        if self.window.busy or not self.has_work:
            return
        try:
            payload = self.snapshot()
            write_work(path, payload)
        except OSError as exc:
            messagebox.showerror("บันทึกงานไม่ได้", str(exc), parent=self.window.root)
            return
        self.path, self.last_saved = path, payload
        self.update_buttons()
        self.autosave()
        self.window.banner.configure(text=f"บันทึกงานแล้ว  {path.name}")

    def autosave(self):
        if not self.has_work:
            return True
        payload = self.snapshot()
        payload["document"] = str(self.path) if self.path else None
        if payload != self.last_recovered:
            try:
                self.recovery.parent.mkdir(parents=True, exist_ok=True)
                write_work(self.recovery, payload)
                self.last_recovered = payload
            except OSError:
                return False
        self.update_buttons()
        return True

    def autosave_tick(self):
        if not self.window.busy and not self.autosave():
            self.window.banner.configure(text="บันทึกงานล่าสุดอัตโนมัติไม่ได้ ใช้ปุ่มบันทึกเป็นเพื่อเลือกที่เก็บ")
        self.autosave_timer = self.window.root.after(1200, self.autosave_tick)

    def approve_switch(self, title):
        if not self.has_work or self.snapshot() == self.last_saved:
            return True
        choice = messagebox.askyesnocancel(title, "บันทึกงานปัจจุบันก่อนเปิดงานอื่นหรือไม่",
                                           parent=self.window.root)
        if choice is None:
            return False
        if choice:
            self.save()
            return self.snapshot() == self.last_saved
        return True

    def open(self):
        if self.window.busy:
            return
        chosen = filedialog.askopenfilename(parent=self.window.root, title="เปิดงาน MailDesk",
                                             filetypes=[("MailDesk", "*.maildesk")])
        if chosen:
            self.load(Path(chosen), recovery=False)

    def recover(self):
        if not self.window.busy and self.recovery.is_file():
            try:
                prepared = read_work(self.recovery)
            except (OSError, ValueError, TypeError, KeyError, AttributeError) as exc:
                messagebox.showerror("เปิดงานล่าสุดไม่ได้", str(exc), parent=self.window.root)
                return
            self.load(self.recovery, recovery=True, prepared=prepared)

    def load(self, path, *, recovery, prepared=None):
        window = self.window
        if not self.approve_switch("เปิดงาน MailDesk"):
            return

        def work():
            source, mapping, state, batch, document = prepared if prepared is not None else read_work(path)
            return source, mapping, state, batch, document, restore_rows(source, mapping, state.entries)

        def done(result):
            source, mapping, state, batch, document, rows = result
            window.review.reset()
            window.source, window.import_mapping = source, mapping
            window.delivery.last_batch = batch
            self.path = document if recovery and document and document.is_file() else None
            if not recovery:
                self.path = path.resolve()
            self.has_work = True
            window.review.restore_state(state, rows)
            self.last_saved = None if recovery else self.snapshot()
            self.autosave()
            window.banner.configure(text="เปิดงานล่าสุดแล้ว" if recovery else f"เปิดงานแล้ว  {path.name}")

        window.run("กำลังเปิดงาน…", work, done, "เปิดงานไม่ได้")

    def new_import(self):
        self.path = None
        self.last_saved = None
        self.window.delivery.last_batch = None


BOT_PORT = 8765
BOT_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,79}")
VERSION = "1.0"
SETTINGS_PATH = Path(environ.get("LOCALAPPDATA", Path.home())) / "ExcelMailDesk" / "settings.json"
LANGUAGES = {
    "th": "ไทย", "en": "English", "ja": "日本語", "zh-CN": "简体中文", "ko": "한국어",
    "vi": "Tiếng Việt", "id": "Bahasa Indonesia", "es": "Español", "fr": "Français",
    "de": "Deutsch",
}


class Preferences:
    def __init__(self, resource):
        self.language = "th"
        self.port = BOT_PORT
        try:
            saved = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                language = saved.get("language")
                port = saved.get("bot_port")
                if isinstance(language, str) and language in LANGUAGES:
                    self.language = language
                if type(port) is int and 1024 <= port <= 65535:
                    self.port = port
        except (OSError, ValueError):
            pass
        self.catalog = {}
        self.labels = WeakKeyDictionary()
        self.titles = WeakKeyDictionary()
        self.headings = WeakKeyDictionary()
        catalog = resource / "maildesk_languages.tsv"
        if catalog.is_file():
            with catalog.open(encoding="utf-8-sig") as stream:
                rows = csv.reader(stream, delimiter="|")
                columns = next(rows)
                self.catalog = {row[0]: dict(zip(columns, row, strict=True)) for row in rows if row}

    def translate(self, text):
        if self.language == "th" or not isinstance(text, str):
            return text
        if " · MailDesk Flexible " in text:
            title, suffix = text.split(" · ", 1)
            return f"{self.translate(title)} · {suffix}"
        count = re.fullmatch(r"ส่ง ([\d,]+) ฉบับ", text)
        if count:
            return self.translate("ส่ง {count} ฉบับ").format(count=count[1])
        return self.catalog.get(text, {}).get(self.language, text)

    def save(self, **changes):
        data = {"language": self.language, "bot_port": self.port, **changes}
        if SETTINGS_PATH.exists():
            try:
                previous = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
                if isinstance(previous, dict):
                    data.update({key: previous[key] for key in data.keys() - changes.keys()
                                 if key in previous})
            except (OSError, ValueError):
                pass
        SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
        temporary = None
        try:
            with NamedTemporaryFile(mode="w", encoding="utf-8", dir=SETTINGS_PATH.parent,
                                    delete=False) as stream:
                temporary = Path(stream.name)
                json.dump(data, stream, ensure_ascii=False)
            replace_file(temporary, SETTINGS_PATH)
        finally:
            if temporary:
                temporary.unlink(missing_ok=True)

    def install_translations(self):
        original_options = tk.Misc._options
        original_title = tk.Wm.wm_title
        original_show = messagebox._show
        original_heading = ttk.Treeview.heading
        translate = self.translate

        def options(widget, cnf, kw=None):
            merged = tk._cnfmerge((cnf, kw)) if kw else tk._cnfmerge(cnf)
            if isinstance(merged.get("text"), str):
                self.labels[widget] = merged["text"]
            translated = {key: translate(value) if key in ("text", "label", "title") else value
                          for key, value in merged.items()}
            return original_options(widget, translated)

        def title(widget, text=None):
            if isinstance(text, str):
                self.titles[widget] = text
            return original_title(widget, translate(text))

        def show(title=None, message=None, *args, **kwargs):
            return original_show(translate(title), translate(message), *args, **kwargs)

        def heading(widget, column, option=None, **kwargs):
            if "text" in kwargs:
                self.headings.setdefault(widget, {})[column] = kwargs["text"]
                kwargs["text"] = translate(kwargs["text"])
            return original_heading(widget, column, option, **kwargs)

        tk.Misc._options = options
        tk.Wm.wm_title = tk.Wm.title = title
        messagebox._show = show
        ttk.Treeview.heading = heading

    def refresh_language(self):
        for widget, text in list(self.labels.items()):
            if widget.winfo_exists() and "text" in widget.keys():
                widget.configure(text=text)
        for widget, text in list(self.titles.items()):
            if widget.winfo_exists():
                widget.title(text)
        for widget, columns in list(self.headings.items()):
            if widget.winfo_exists():
                for column, text in columns.items():
                    widget.heading(column, text=text)

    def add_settings(self, window, center):
        root = window.root
        translate = self.translate
        selected = tk.StringVar(root, value=self.language)
        dialog = None

        family, _size = dialog_styles(root)
        style = ttk.Style(root)
        style.configure("MailSettings.TButton", font=(family, 14, "bold"), padding=(18, 9))
        style.configure("MailSettingsTitle.TLabel", font=(family, 22, "bold"),
                        background="#ffffff", foreground="#20344a")
        style.configure("MailSettingsHeading.TLabel", font=(family, 14, "bold"),
                        background="#ffffff", foreground="#20344a")
        style.configure("MailSettings.TRadiobutton", font=(family, 13), padding=(6, 5),
                        background="#ffffff")

        def change_language():
            try:
                self.save(language=selected.get())
            except OSError as exc:
                selected.set(self.language)
                messagebox.showerror("บันทึกการตั้งค่าไม่ได้", str(exc), parent=dialog)
                return
            self.language = selected.get()
            self.refresh_language()

        def change_port():
            if window.bot_delivery.server:
                messagebox.showinfo("ตั้งค่า API บอต", "ปิด API บอตก่อนเปลี่ยนพอร์ต", parent=dialog)
                return
            port = simpledialog.askinteger(translate("ตั้งค่า API บอต"), translate("พอร์ต API ในเครื่อง"),
                                           parent=dialog, initialvalue=self.port, minvalue=1024, maxvalue=65535)
            if port is not None:
                try:
                    self.save(bot_port=port)
                except OSError as exc:
                    messagebox.showerror("บันทึกการตั้งค่าไม่ได้", str(exc), parent=dialog)
                    return
                self.port = port
                endpoint.configure(text=f"127.0.0.1:{port}")

        def open_settings():
            nonlocal dialog, endpoint
            if dialog is not None and dialog.winfo_exists():
                dialog.lift()
                return
            dialog = tk.Toplevel(root)
            dialog.withdraw()
            dialog.title("ตั้งค่า")
            dialog.transient(root)
            dialog.bind("<Escape>", lambda _event: dialog.destroy())
            panel = ttk.Frame(dialog, style="Import.TFrame", padding=(26, 20))
            panel.pack(fill="both", expand=True)
            panel.columnconfigure(0, minsize=480, weight=1)
            ttk.Label(panel, text="ตั้งค่า", style="MailSettingsTitle.TLabel").grid(sticky="w")
            ttk.Label(panel, text="ภาษา", style="MailSettingsHeading.TLabel").grid(sticky="w", pady=(16, 5))
            choices = ttk.Frame(panel, style="Import.TFrame")
            choices.grid(sticky="ew")
            for column in range(2):
                choices.columnconfigure(column, weight=1, uniform="language")
            for index, (code, name) in enumerate(LANGUAGES.items()):
                ttk.Radiobutton(choices, text=name, variable=selected, value=code,
                                command=change_language, style="MailSettings.TRadiobutton").grid(
                    row=index // 2, column=index % 2, sticky="ew")
            ttk.Separator(panel).grid(sticky="ew", pady=14)
            api = ttk.Frame(panel, style="Import.TFrame")
            api.grid(sticky="ew")
            ttk.Button(api, text="ตั้งค่า API บอต", command=change_port,
                       style="Import.TButton").pack(side="left")
            endpoint = ttk.Label(api, text=f"127.0.0.1:{self.port}", style="Import.TLabel")
            endpoint.pack(side="left", padx=12)
            ttk.Separator(panel).grid(sticky="ew", pady=14)
            ttk.Label(panel, text="เกี่ยวกับ MailDesk", style="MailSettingsHeading.TLabel").grid(sticky="w")
            ttk.Label(panel, text=f"MailDesk Flexible v{VERSION} · Windows 64-bit",
                      style="Import.TLabel").grid(sticky="w", pady=(4, 0))
            ttk.Label(panel, text="ส่งอีเมลจากตาราง Excel หรือ CSV และรับคิวจากบอตในเครื่อง",
                      wraplength=460, style="Import.TLabel").grid(sticky="w")
            ttk.Label(panel, text="Gmail API · SMTP", style="ImportHint.TLabel").grid(sticky="w")
            close = ttk.Button(panel, text="ปิด", command=dialog.destroy, style="Import.TButton")
            close.grid(sticky="e", pady=(12, 0))
            center(dialog, root)
            close.focus_set()

        endpoint = None
        tools = window.workfiles.toolbar
        button = ttk.Button(tools, text="ตั้งค่า", command=open_settings, style="MailSettings.TButton")
        button.pack(side="right", before=window.delivery.queue_button, padx=(8, 0))


def gmail_retry_delay(header, attempts, now):
    if header:
        try:
            seconds = int(header)
        except ValueError:
            try:
                seconds = parsedate_to_datetime(header).timestamp() - now
            except (ValueError, TypeError, OverflowError, OSError):
                seconds = None
        if seconds is not None:
            return max(5, seconds)
    return min(3600, 60 * 2 ** min(attempts - 1, 6))


class GmailResponseCapture:
    """Observe the response on the worker thread while keeping native delivery handling."""

    def __init__(self, requests):
        self.requests = requests
        self.worker = local()

    def __getattr__(self, name):
        return getattr(self.requests, name)

    def post(self, url, *args, **kwargs):
        response = self.requests.post(url, *args, **kwargs)
        if getattr(self.worker, "capture", False) and response.status_code == 429:
            self.worker.limited = True
            self.worker.retry_after = response.headers.get("Retry-After")
        return response


class BotStore:
    def __init__(self, path):
        self.path = path
        with self.connect() as db:
            db.execute("""CREATE TABLE IF NOT EXISTS jobs (
                sender TEXT NOT NULL, id TEXT NOT NULL, payload TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'queued', attempts INTEGER NOT NULL DEFAULT 0,
                retry_at REAL NOT NULL DEFAULT 0, detail TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (sender, id)
            )""")

    @contextmanager
    def connect(self):
        with closing(sqlite3.connect(self.path)) as db, db:
            db.row_factory = sqlite3.Row
            yield db

    def recover(self):
        with self.connect() as db:
            db.execute("""UPDATE jobs SET status='check_history', detail='Interrupted during delivery'
                          WHERE status='sending'""")

    def enqueue(self, sender, job_id, payload):
        encoded = json.dumps(payload, sort_keys=True, ensure_ascii=False)
        with self.connect() as db:
            db.execute("BEGIN IMMEDIATE")
            existing = db.execute("SELECT * FROM jobs WHERE sender=? AND id=?",
                                  (sender, job_id)).fetchone()
            if existing:
                if existing["payload"] != encoded:
                    return 409, {"error": "Job ID already exists with different content"}
                return 200, self.public(existing)
            pending = db.execute("""SELECT count(*) FROM jobs WHERE sender=?
                                    AND status IN ('queued','paused','sending')""",
                                 (sender,)).fetchone()[0]
            if pending >= 1000:
                return 503, {"error": "Queue is full"}
            db.execute("INSERT INTO jobs (sender,id,payload) VALUES (?,?,?)",
                       (sender, job_id, encoded))
            return 202, {"id": job_id, "status": "queued"}

    @staticmethod
    def public(job):
        return {key: job[key] for key in ("id", "status", "attempts", "retry_at", "detail")}

    def status(self, sender, job_id):
        with self.connect() as db:
            job = db.execute("SELECT * FROM jobs WHERE sender=? AND id=?",
                             (sender, job_id)).fetchone()
        return (200, self.public(job)) if job else (404, {"error": "Job not found"})

    def claim(self, sender):
        with self.connect() as db:
            db.execute("BEGIN IMMEDIATE")
            job = db.execute("""SELECT rowid,* FROM jobs WHERE sender=?
                AND status IN ('queued','paused') ORDER BY rowid LIMIT 1""", (sender,)).fetchone()
            if not job or job["retry_at"] > time():
                return None
            db.execute("UPDATE jobs SET status='sending', attempts=attempts+1 WHERE rowid=?",
                       (job["rowid"],))
            return job

    def finish(self, job, status, detail="", retry_at=0):
        with self.connect() as db:
            db.execute("UPDATE jobs SET status=?, detail=?, retry_at=? WHERE rowid=?",
                       (status, detail, retry_at, job["rowid"]))


def bot_row(folder, job_id, payload):
    fields = ("bot-" + sha256(job_id.encode("ascii")).hexdigest(), payload["to"], payload["subject"], payload["body"],
              "", "", payload.get("url", ""))
    rows = review_rows(folder, [ReviewEntry(1, fields)], None, None)
    if len(rows) != 1 or rows[0].issue or bot_row.example_address(rows[0].address):
        raise ValueError(rows[0].issue if rows else "Invalid message")
    return rows[0]


class BotHandler(BaseHTTPRequestHandler):
    def setup(self):
        super().setup()
        self.connection.settimeout(5)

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
        actual = self.headers.get("Authorization", "").encode("utf-8")
        if not compare_digest(actual, self.server.authorization):
            self.reply(401, {"error": "Bearer token required"})
            return False
        return True

    def do_GET(self):
        if not self.authorized():
            return
        prefix = "/v1/jobs/"
        job_id = self.path[len(prefix):]
        if not self.path.startswith(prefix) or not BOT_ID.fullmatch(job_id):
            return self.reply(404, {"error": "Job not found"})
        self.reply(*self.server.store.status(self.server.sender, job_id))

    def do_POST(self):
        if not self.authorized():
            return
        if self.path != "/v1/jobs":
            return self.reply(404, {"error": "Endpoint not found"})
        if self.headers.get_content_type() != "application/json" or self.headers.get("Transfer-Encoding"):
            return self.reply(415, {"error": "Send a JSON request with Content-Length"})
        try:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= 131072:
                return self.reply(413, {"error": "Request must be 1–131072 bytes"})
            payload = json.loads(self.rfile.read(size))
            required = {"id", "to", "subject", "body"}
            if (not isinstance(payload, dict) or not required <= payload.keys()
                    or payload.keys() - required - {"url"}
                    or not all(isinstance(value, str) for value in payload.values())):
                raise ValueError("Provide id, to, subject and body strings; url is optional")
            job_id = payload.pop("id")
            if not BOT_ID.fullmatch(job_id):
                raise ValueError("Invalid job ID")
            bot_row(self.server.store.path.parent, job_id, payload)
        except (ValueError, UnicodeError, mail_core.InputError) as exc:
            return self.reply(400, {"error": str(exc)})
        self.reply(*self.server.store.enqueue(self.server.sender, job_id, payload))


class BotDelivery:
    def __init__(self, window, preferences):
        self.window = window
        self.preferences = preferences
        self.server = None
        self.token = ""
        self.button = ttk.Button(window.workfiles.toolbar, text="API บอต", command=self.settings)
        self.button.pack(side="right", padx=(0, 6))
        window.root.after(1500, self.tick)

    def settings(self):
        window = self.window
        if window.busy:
            return
        if self.server:
            if messagebox.askyesno("API บอต", "พัก API และการส่งอัตโนมัติหรือไม่?",
                                   parent=window.root):
                self.close()
            return
        if not isinstance(window.provider, mail_transport.Gmail):
            messagebox.showinfo("API บอต", "เชื่อม Gmail ก่อนเปิด API บอต", parent=window.root)
            return
        sender = window.provider.sender.casefold()
        folder = window.workfiles.recovery.parent
        server = None
        try:
            folder.mkdir(parents=True, exist_ok=True)
            store = BotStore(folder / "bot-queue.sqlite3")
            server = ThreadingHTTPServer(("127.0.0.1", self.preferences.port), BotHandler)
            store.recover()
        except (OSError, sqlite3.Error) as exc:
            if server:
                server.server_close()
            messagebox.showerror("เปิด API ไม่ได้", str(exc), parent=window.root)
            return
        self.token = urandom(32).hex()
        server.authorization = ("Bearer " + self.token).encode("ascii")
        server.store = store
        server.sender = sender
        self.server = server
        Thread(target=server.serve_forever, daemon=True).start()
        self.button.configure(text="พัก API บอต")
        window.root.clipboard_clear()
        window.root.clipboard_append(self.token)
        translate = self.preferences.translate
        messagebox.showinfo("เปิด API บอตแล้ว",
                            f"http://127.0.0.1:{self.preferences.port}/v1/jobs\n"
                            f"{translate('บัญชี')} {sender}\n"
                            f"{translate('คัดลอก Bearer token สำหรับรอบนี้แล้ว')}",
                            parent=window.root)

    def close(self):
        if self.server:
            server, self.server = self.server, None
            server.shutdown()
            server.server_close()
            self.token = ""
            self.button.configure(text="API บอต")

    def tick(self):
        window = self.window
        try:
            self.deliver_next()
        except (OSError, sqlite3.Error) as exc:
            self.close()
            messagebox.showerror("พักคิวบอต", str(exc), parent=window.root)
        finally:
            window.root.after(1500, self.tick)

    def deliver_next(self):
        window = self.window
        provider = window.provider
        if not self.server or window.busy:
            return
        if not isinstance(provider, mail_transport.Gmail) or provider.sender.casefold() != self.server.sender:
            return
        # Leave manual confirmation and editing dialogs in control while open.
        if any(isinstance(child, tk.Toplevel) and child.winfo_viewable()
               for child in window.root.winfo_children()):
            return
        store = self.server.store
        job = store.claim(self.server.sender)
        if job is None:
            return
        window.run("กำลังส่งอีเมลจากบอต…", lambda: self.deliver(store, job, provider),
                   self.delivered, "ส่งงานบอตไม่ได้", can_stop=True)

    def delivered(self, _result):
        self.window.refresh_history()
        if self.window.stop.is_set():
            self.close()

    def deliver(self, store, job, provider):
        window = self.window
        observer = mail_transport.requests.worker
        observer.capture = True
        observer.limited = False
        observer.retry_after = None
        try:
            row = bot_row(store.path.parent, job["id"], json.loads(job["payload"]))
            if window.stop.is_set():
                store.finish(job, "queued")
                return
            count, issue = window.delivery.submit_batch(
                window.journal, provider, [row], window.stop, lambda *_args: None)
            if count:
                store.finish(job, "accepted")
            elif observer.limited:
                now = time()
                delay = gmail_retry_delay(observer.retry_after, job["attempts"] + 1, now)
                store.finish(job, "paused", issue, now + delay)
            elif window.stop.is_set() and issue.startswith("หยุดตามที่ขอ"):
                store.finish(job, "queued")
            else:
                store.finish(job, "check_history", issue)
        except Exception:
            store.finish(job, "check_history", "Delivery interrupted; check the send history")
            raise
        finally:
            observer.capture = False


class DeliveryQueue:
    def __init__(self, window, app):
        self.window = window
        self.center = app["show_centered_window"]
        self.submit_batch = app["submit_batch"]
        self.last_batch = None
        tools = window.workfiles.toolbar
        self.resume_button = ttk.Button(tools, text="ส่งต่อ", command=lambda: self.send(resume=True))
        self.queue_button = ttk.Button(tools, text="ดูคิวส่ง", command=self.show_queue)
        self.queue_button.pack(side="right")
        self.resume_button.pack(side="right", padx=(0, 6))

    def scope(self, resume):
        window = self.window
        if resume:
            batch = self.last_batch
            if not (batch and window.provider and batch["sender"].casefold() == window.provider.sender.casefold()):
                return []
            refs = set(batch["refs"])
            return [row for row in window.rows if row.ref in refs]
        selected = window.review.checked
        return [row for row in window.rows if not selected or row.number in selected]

    def update_buttons(self):
        window = self.window
        enabled = not window.busy
        count = sum(window.can_send(row) for row in self.scope(resume=False))
        if window.rows:
            label = "ส่งที่ติ๊ก" if window.review.checked else "ส่งที่พร้อม"
            window.send_btn.configure(text=f"{label} {count} ฉบับ" if count else label)
            window.send_btn.state(["!disabled" if enabled and count else "disabled"])
        resumable = enabled and any(window.can_send(row) for row in self.scope(resume=True))
        self.resume_button.state(["!disabled" if resumable else "disabled"])
        self.queue_button.state(["!disabled" if enabled and window.rows else "disabled"])

    def show_queue(self):
        window = self.window
        window.refresh_history()
        history = window.history
        last_sender = self.last_batch["sender"] if self.last_batch else None
        if window.provider is None and last_sender:
            history = window.journal.lookup(last_sender)
        groups = {"ระบบรับแล้ว": [], "ยังไม่ส่ง": [], "ส่งไม่สำเร็จ · ส่งใหม่ได้": [],
                  "ต้องตรวจประวัติในบัญชีผู้ส่ง": [], "ต้องแก้ไข": []}
        for row in window.rows:
            status = history.get(row.key, ("",))[0]
            if status == "accepted":
                label = "ระบบรับแล้ว"
            elif status in ("uncertain", "submitting"):
                label = "ต้องตรวจประวัติในบัญชีผู้ส่ง"
            elif not window.can_send(row):
                label = "ต้องแก้ไข"
            elif status == "failed":
                label = "ส่งไม่สำเร็จ · ส่งใหม่ได้"
            else:
                label = "ยังไม่ส่ง"
            groups[label].append(f"{row.address}   ·   {row.subject}")
        sender = window.provider.sender if window.provider else (
            f"บัญชีของรอบล่าสุด  {last_sender}" if last_sender else "ยังไม่ได้เชื่อมบัญชี"
        )
        text = sender + "\n\n" + "\n\n".join(
            f"{label}  ({len(lines)})\n" + "\n".join(lines) for label, lines in groups.items()
        )
        detail_dialog(window.root, self.center, "คิวส่งอีเมล", text)

    def send(self, resume=False):
        window = self.window
        if window.busy or window.provider is None:
            return
        window.refresh_history()
        scope = self.scope(resume)
        rows = [row for row in scope if window.can_send(row)]
        if not rows:
            return
        window.review.capture_draft()
        if any(row.number in window.review.drafts for row in rows):
            messagebox.showwarning("ยังบันทึกการแก้ไขไม่ครบ",
                                   "บันทึกหัวข้อหรือเนื้อหาที่แก้ไว้ในรายการที่จะส่งก่อน",
                                   parent=window.root)
            return
        provider = window.provider
        caption = "ส่งต่อจากรอบเดิม" if resume else ("ส่งเฉพาะรายการที่ติ๊ก" if window.review.checked
                                                      else "ส่งทุกรายการที่พร้อม")
        omitted = len(scope) - len(rows)
        text = f"{caption}  {len(rows)} ฉบับ\nจาก  {provider.sender}\n"
        if omitted:
            text += f"ข้าม {omitted} รายการที่ระบบรับแล้วหรือยังต้องตรวจสอบ\n"
        text += "\n" + "\n".join(f"{row.address}   ·   {row.subject}"
                                    + (f"   ·   {row.pdf_file}" if row.pdf_file else "") for row in rows)

        def confirmed():
            if window.busy or window.provider is not provider:
                return
            if not resume:
                self.last_batch = {"sender": provider.sender, "refs": [row.ref for row in rows]}
            window.workfiles.autosave()

            def work():
                def notify(row, status):
                    window.tasks.put(("progress", (row.number, status)))
                try:
                    return self.submit_batch(window.journal, provider, rows, window.stop, notify)
                finally:
                    if isinstance(provider, mail_transport.Smtp):
                        provider.close()
                        provider.server = None

            def done(result):
                count, issue = result
                window.refresh_history()
                details = f"รอบนี้ระบบอีเมลรับแล้ว {count} ฉบับ"
                if issue:
                    messagebox.showwarning("ผลการส่ง", details + "\n\n" + issue, parent=window.root)
                else:
                    messagebox.showinfo("ผลการส่ง", details, parent=window.root)

            window.run("กำลังส่งอีเมล…", work, done, "รอบส่งหยุดลง", can_stop=True)

        detail_dialog(window.root, self.center, "ตรวจผู้รับและยืนยันการส่ง", text, confirmed)


def install_review(app):
    window = app["Window"]
    original_sync = window.sync
    original_preview = window.preview
    original_close = window.on_close
    original_report = window.save_report

    def preview(self, event=None):
        original_preview(self, event)
        self.review.display(self.previewed[0] if self.previewed else None)

    def sync(self, *, rebuild=True):
        original_sync(self, rebuild=rebuild)
        has_manual_session = self.source is None and bool(
            self.rows or self.review.undo_stack or self.review.redo_stack
        )
        if has_manual_session or (self.source is not None and not self.rows):
            self.inbox.grid_remove()
            for widget in (self.source_panel, self.metrics, self.workspace):
                widget.grid()
        if has_manual_session:
            self.file_name.configure(text="เพิ่มอีเมลด้วยตนเอง")
            self.reload_btn.state(["disabled"])
        self.open_btn.configure(text="เปิดไฟล์ Excel" if self.source is None else "เปลี่ยนไฟล์")
        self.review.sync_checks()
        self.workfiles.update_buttons()

    def save_report(self):
        if self.source is not None:
            return original_report(self)
        path = filedialog.asksaveasfilename(parent=self.root, title="บันทึกผลเป็น CSV",
                                           defaultextension=".csv", initialfile="maildesk-report.csv",
                                           filetypes=[("CSV", "*.csv")])
        if path:
            try:
                self.refresh_history()
                app["export_report"](Path(path), self.rows, self.history)
                self.banner.configure(text="บันทึกผลเรียบร้อยแล้ว")
            except (OSError, mail_core.InputError) as exc:
                messagebox.showerror("บันทึกผลไม่ได้", str(exc), parent=self.root)

    def close(self):
        if self.busy or self.workfiles.autosave() or self.review.confirm_discard("ปิด MailDesk"):
            original_close(self)

    def send(self):
        self.delivery.send()

    window.preview = preview
    window.sync = sync
    window.on_close = close
    window.save_report = save_report
    window.send = send


def install_import(app, preferences):
    window = app["Window"]
    original_layout = window.layout
    original_drop = window.drop_file

    def layout(self):
        original_layout(self)
        self.review = MessageReview(self, app)
        self.editor_shortcuts = EditorShortcuts(self.root, self.review)
        self.drop_feedback = DropFeedback(self, app["COPY"], app["REFUSE_DROP"])
        self.workfiles = WorkFiles(self)
        self.delivery = DeliveryQueue(self, app)
        self.bot_delivery = BotDelivery(self, preferences)
        preferences.add_settings(self, app["show_centered_window"])

    def drop_file(self, event):
        self.drop_feedback.clear()
        return original_drop(self, event)

    def load(window, path, mapping, *, reload=False):
        if not window.workfiles.approve_switch("อ่านไฟล์"):
            return

        def loaded(rows):
            window.review.reset()
            if not reload:
                window.workfiles.new_import()
            window.source = path
            window.import_mapping = mapping
            window.loaded(rows)

        window.run("กำลังตรวจรายการจากไฟล์…", lambda: mapped_rows(path, mapping),
                   loaded, "เปิดรายการไม่ได้")

    def open_path(self, path):
        if self.busy:
            return
        path = path.resolve()

        def inspected(tables):
            ImportDialog(self.root, path, tables, lambda mapping: load(self, path, mapping),
                         app["show_centered_window"])

        self.run("กำลังอ่านชีตและหัวตาราง…", lambda: sample_tables(path), inspected, "เปิดรายการไม่ได้")

    def reload(self):
        if self.source and not self.busy:
            load(self, self.source, self.import_mapping, reload=True)

    window.open_path = open_path
    window.reload = reload
    window.layout = layout
    window.drop_file = drop_file


def load_application():
    mail_core.validate_row = validate_row
    mail_core.compose = compose
    mail_transport.compose = compose
    mail_transport.requests = GmailResponseCapture(mail_transport.requests)
    resource = Path(sys._MEIPASS)
    preferences = Preferences(resource)
    preferences.install_translations()
    original = marshal.loads((resource / "maildesk_original.mar").read_bytes())
    app = {"__name__": "maildesk_app", "__file__": str(resource / "app.py")}
    exec(original, app)
    app["APP"] += f" · MailDesk Flexible v{VERSION}"
    bot_row.example_address = app["example_address"]
    install_import(app, preferences)
    install_review(app)
    return app


if __name__ == "__main__":
    load_application()["main"]()
