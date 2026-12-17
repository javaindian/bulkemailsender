"""Bulk Mailer - send personalised emails from an Excel list.

Features: SMTP settings, To/Cc/Bcc from Excel (column mapping), {{Column}}
variables in the subject and message, attachments from a local folder
(named in Excel), delay between emails, scheduled sending, a test email,
a send log, and save/load of the whole setup as a configuration file.
"""
import csv
import datetime as dt
import html
import json
import mimetypes
import os
import queue
import re
import smtplib
import socket
import ssl
import sys
import threading
import time
import tkinter as tk
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from tkinter import filedialog, ttk

from openpyxl import load_workbook

APP_DIR = (os.path.dirname(sys.executable) if getattr(sys, "frozen", False)
           else os.path.dirname(os.path.abspath(__file__)))
SETTINGS_FILE = os.path.join(APP_DIR, "bulk_mailer_settings.json")
LOG_DIR = os.path.join(APP_DIR, "logs")
CONFIG_VERSION = 1

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
VAR_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
ADDRESS_SPLIT_RE = re.compile(r"[;,]")
LOG_HEADER = ["Time", "Row", "To", "Cc", "Bcc", "Subject", "Status", "Message"]
NONE_LABEL = "(none)"

# Items the program needs from the Excel list: key, name shown, and column
# names it will suggest when the list is chosen.
MAP_FIELDS = [
    ("to", "To", ["To", "Email", "E-mail", "Email address", "Recipient"]),
    ("cc", "Cc", ["Cc", "CC", "Copy"]),
    ("bcc", "Bcc", ["Bcc", "BCC", "Hidden copy"]),
    ("attachment", "Attachment file names", ["Attachment", "Attachments", "Files", "File", "File name"]),
]


# ---------------------------------------------------------------- Excel

def cell_text(value):
    """Turn an Excel cell into the text used in emails."""
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        if (value.hour, value.minute, value.second) == (0, 0, 0):
            return value.strftime("%d/%m/%Y")
        return value.strftime("%d/%m/%Y %H:%M")
    if isinstance(value, dt.date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_headers(path):
    """Return the column names from the first row of the first sheet."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        first = next(wb.worksheets[0].iter_rows(values_only=True), ())
        return [h for h in (cell_text(v) for v in first) if h]
    finally:
        wb.close()


def load_rows(path):
    """Return (column names, [(excel row number, {column: text}), ...])."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        iterator = ws.iter_rows(values_only=True)
        try:
            header_values = next(iterator)
        except StopIteration:
            raise ValueError("The Excel sheet is empty. The first row must hold the column names.")
        headers = [cell_text(h) for h in header_values]
        headers = [h for h in headers if h]
        if not headers:
            raise ValueError("The first row must hold the column names.")
        rows = []
        for number, values in enumerate(iterator, start=2):
            record = {}
            for index, header in enumerate(header_values):
                name = cell_text(header)
                if not name:
                    continue
                value = values[index] if index < len(values) else None
                record[name] = cell_text(value)
            if any(record.values()):
                rows.append((number, record))
        return headers, rows
    finally:
        wb.close()


def guess_mapping(headers):
    """Suggest the column for each item by matching common names."""
    lookup = {h.lower(): h for h in headers}
    mapping = {}
    for key, _, names in MAP_FIELDS:
        mapping[key] = next((lookup[n.lower()] for n in names if n.lower() in lookup), "")
    return mapping


def check_mapping(headers, mapping):
    if not mapping.get("to"):
        raise ValueError("Choose the Excel column that holds the email addresses (To) "
                         "in the column mapping.")
    for key, name, _ in MAP_FIELDS:
        column = mapping.get(key, "")
        if column and column not in headers:
            raise ValueError(f'The column chosen for {name} ("{column}") is not in the Excel sheet. '
                             f'Choose it again.')


def split_addresses(text):
    return [a.strip() for a in ADDRESS_SPLIT_RE.split(text or "") if a.strip()]


def split_file_names(text):
    return [a.strip() for a in (text or "").split(";") if a.strip()]


def find_variables(text):
    return {m.group(1).strip().lower() for m in VAR_RE.finditer(text or "")}


def render(template, record, html_mode=False):
    lookup = {k.lower(): v for k, v in record.items()}

    def replace(match):
        value = lookup.get(match.group(1).strip().lower(), "")
        return html.escape(value) if html_mode else value

    return VAR_RE.sub(replace, template)


# ---------------------------------------------------------------- Plan

def build_plan(rows, headers, subject_template, body_template, html_mode, attach_dir, mapping,
               shared_attachment=""):
    """Work out every email before anything is sent. Returns a list of items.
    Each item has a list of problems; items with problems are skipped.
    shared_attachment (optional) is one file added to every email."""
    check_mapping(headers, mapping)
    to_col = mapping["to"]
    cc_col = mapping.get("cc") or None
    bcc_col = mapping.get("bcc") or None
    att_col = mapping.get("attachment") or None

    lower_headers = {h.lower() for h in headers}
    unknown = (find_variables(subject_template) | find_variables(body_template)) - lower_headers
    if unknown:
        names = ", ".join(sorted("{{" + n + "}}" for n in unknown))
        raise ValueError(f"The message uses {names}, but the Excel sheet has no such column.")

    plan = []
    for number, record in rows:
        problems = []
        to_list = split_addresses(record.get(to_col, ""))
        cc_list = split_addresses(record.get(cc_col, "")) if cc_col else []
        bcc_list = split_addresses(record.get(bcc_col, "")) if bcc_col else []
        if not to_list:
            problems.append('No "To" address.')
        bad = [a for a in to_list + cc_list + bcc_list if not EMAIL_RE.match(a)]
        if bad:
            problems.append("Not a valid email address: " + ", ".join(bad) + ".")

        attachments = [shared_attachment] if shared_attachment else []
        for name in split_file_names(record.get(att_col, "") if att_col else ""):
            if not attach_dir:
                problems.append("Choose the attachment folder.")
                break
            path = os.path.join(attach_dir, name)
            if os.path.isfile(path):
                attachments.append(path)
            else:
                problems.append(f"Attachment not found in the folder: {name}.")

        subject = render(subject_template, record)
        body = render(body_template, record, html_mode)
        if not subject.strip():
            problems.append("The subject is empty for this row.")

        plan.append({
            "row": number, "to": to_list, "cc": cc_list, "bcc": bcc_list,
            "subject": subject, "body": body, "html": html_mode,
            "attachments": attachments,
            "attachment_names": [os.path.basename(p) for p in attachments],
            "problems": problems,
        })
    return plan


# ---------------------------------------------------------------- Sending

def build_message(settings, item):
    msg = EmailMessage()
    name = settings.get("from_name", "").strip()
    msg["From"] = formataddr((name, settings["from_address"])) if name else settings["from_address"]
    msg["To"] = ", ".join(item["to"])
    if item["cc"]:
        msg["Cc"] = ", ".join(item["cc"])
    msg["Subject"] = item["subject"]
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=settings["from_address"].split("@")[-1])
    if item["html"]:
        msg.set_content(item["body"], subtype="html")
    else:
        msg.set_content(item["body"])
    for path in item["attachments"]:
        ctype, _ = mimetypes.guess_type(path)
        maintype, subtype = (ctype or "application/octet-stream").split("/", 1)
        with open(path, "rb") as fh:
            data = fh.read()
        msg.add_attachment(data, maintype=maintype, subtype=subtype,
                           filename=os.path.basename(path))
    return msg


def open_connection(settings, password, timeout=30):
    host, port, security = settings["smtp_host"], settings["smtp_port"], settings["security"]
    context = ssl.create_default_context()
    if security == "SSL/TLS":
        server = smtplib.SMTP_SSL(host, port, timeout=timeout, context=context)
    else:
        server = smtplib.SMTP(host, port, timeout=timeout)
        server.ehlo()
        if security == "STARTTLS":
            server.starttls(context=context)
            server.ehlo()
    if settings.get("username"):
        server.login(settings["username"], password)
    return server


def close_quietly(server):
    if server is None:
        return
    try:
        server.quit()
    except Exception:
        try:
            server.close()
        except Exception:
            pass


def plain_error(ex):
    if isinstance(ex, smtplib.SMTPAuthenticationError):
        return "The mail server rejected the user name or password."
    if isinstance(ex, smtplib.SMTPRecipientsRefused):
        return "The mail server refused the address."
    if isinstance(ex, (socket.timeout, TimeoutError)):
        return "The mail server did not answer in time. Check the server name and port."
    if isinstance(ex, (OSError, smtplib.SMTPException)):
        return f"Could not reach or use the mail server: {ex}"
    return f"Could not send: {ex}"


def send_items(settings, password, items, delay, emit, stop, log_dir=None):
    """Send each item in turn, waiting `delay` seconds between emails.
    emit(kind, payload) reports progress; kinds: progress, result, done."""
    log_handle = writer = None
    log_path = None
    if log_dir:
        os.makedirs(log_dir, exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        log_path = os.path.join(log_dir, f"send_log_{stamp}.csv")
        log_handle = open(log_path, "w", newline="", encoding="utf-8-sig")
        writer = csv.writer(log_handle)
        writer.writerow(LOG_HEADER)

    counts = {"Sent": 0, "Failed": 0, "Skipped": 0}
    server = None
    total = len(items)
    try:
        for n, item in enumerate(items, start=1):
            if stop.is_set():
                break
            emit("progress", f"Sending {n} of {total}...")
            if item["problems"]:
                status, message = "Skipped", " ".join(item["problems"])
            else:
                try:
                    if server is None:
                        server = open_connection(settings, password)
                    recipients = item["to"] + item["cc"] + item["bcc"]
                    server.send_message(build_message(settings, item),
                                        from_addr=settings["from_address"],
                                        to_addrs=recipients)
                    status, message = "Sent", ""
                except Exception as ex:
                    status, message = "Failed", plain_error(ex)
                    close_quietly(server)
                    server = None
            counts[status] += 1
            when = dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            record = {"time": when, "row": item["row"], "to": ", ".join(item["to"]),
                      "cc": ", ".join(item["cc"]), "bcc": ", ".join(item["bcc"]),
                      "subject": item["subject"], "status": status, "message": message}
            emit("result", record)
            if writer:
                writer.writerow([when, item["row"], record["to"], record["cc"],
                                 record["bcc"], item["subject"], status, message])
                log_handle.flush()
            if status != "Skipped" and n < total and delay > 0:
                waited = 0.0
                while waited < delay and not stop.is_set():
                    time.sleep(0.2)
                    waited += 0.2
    finally:
        close_quietly(server)
        if log_handle:
            log_handle.close()
    emit("done", {"counts": counts, "cancelled": stop.is_set(), "log": log_path})


# ---------------------------------------------------------------- Window

HELP_TEXT = """HOW TO USE BULK MAILER

1. Settings
Enter your mail server details (ask your IT contact or mail provider).
Connection security is usually STARTTLS (port 587) or SSL/TLS (port 465).
The password is never saved; type it each time you open the program.
Click Test connection to check the settings.

2. Excel list and column mapping
The first row holds the column names. Each following row is one email.
After you choose the Excel list, the column mapping lists its columns.
Pick the column that holds each item:
  To            (required) the recipient(s). Separate several with ; or ,
  Cc            (optional) copy recipients
  Bcc           (optional) hidden copy recipients
  Attachment    (optional) file name(s) in the attachment folder, separated by ;
The program suggests columns by their names (for example "Email" for To).
Choose (none) for an item you do not use.
Any other column can be used in the subject or message as {{Column Name}}.
For example, a column named First Name is written as {{First Name}}.
Dates are written as dd/mm/yyyy.

3. Attachments
Attachment to send to everyone (optional): one file, chosen once. It is
attached to every email, so use it for a file that is the same for all
recipients, such as a price list or a brochure.
Attachment folder (optional): the folder that holds personal files. Each
file name in the Attachment column must match a file in that folder exactly,
including its extension. Leave the Attachment column set to (none) if you
only want the shared file.

4. Message
Type the subject and message. Use {{Column Name}} wherever a value from
Excel should go. Tick "HTML" only if the message uses HTML tags.

5. Save or load a configuration
Save config saves the settings, the Excel list, the column mapping, the
attachment folder, the subject, the message and the delay to a file, so a
campaign can be set up again later. The password is never saved.
Load config restores them from that file.

6. Check list, then send
Click Check list first. The table shows every email. Rows with a problem
are skipped and the reason is shown; fix them in Excel and check again.
Send now starts at once. Schedule sends at the time you enter
(format 2026-12-01 09:00). The program must stay open and the computer
must stay on for a scheduled send to go out.

Delay between emails: the pause after each email, in seconds. A delay
of 10 to 60 seconds helps avoid being marked as spam.

Test email: sends the first ready email to the address you enter, with
[TEST] in front of the subject. Nothing is sent to the list.

Results: each email's outcome is shown on the Results tab and saved in a
send log (CSV) in the logs folder next to this program.
"""


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Bulk Mailer")
        self.geometry("1040x800")
        self.minsize(900, 680)
        self.events = queue.Queue()
        self.stop_event = threading.Event()
        self.busy = False
        self.checked_signature = None
        self.checked_plan = None
        self.settings_vars = {}
        self.map_vars = {}
        self.map_boxes = {}
        self._build_ui()
        self._load_settings()
        self.after(150, self._poll_events)

    # ----- layout
    def _build_ui(self):
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)
        tabs = {}
        for name in ("Settings", "Send", "Results", "Help"):
            frame = ttk.Frame(notebook, padding=12)
            notebook.add(frame, text=name)
            tabs[name] = frame
        self._build_settings(tabs["Settings"])
        self._build_send(tabs["Send"])
        self._build_results(tabs["Results"])
        help_text = tk.Text(tabs["Help"], wrap="word", font=("Segoe UI", 10))
        help_text.pack(fill="both", expand=True)
        help_text.insert("1.0", HELP_TEXT)
        help_text.configure(state="disabled")

    def _build_settings(self, f):
        f.columnconfigure(1, weight=1)
        fields = [("Mail server (SMTP host)", "smtp_host"),
                  ("Port", "smtp_port"),
                  ("Connection security", "security"),
                  ("User name", "username"),
                  ("Password (not saved)", "password"),
                  ("From email address", "from_address"),
                  ("From name (optional)", "from_name")]
        for row, (label, key) in enumerate(fields):
            ttk.Label(f, text=label).grid(row=row, column=0, sticky="w", pady=4, padx=(0, 12))
            var = tk.StringVar()
            if key == "security":
                widget = ttk.Combobox(f, textvariable=var, state="readonly",
                                      values=["STARTTLS", "SSL/TLS", "None"])
            else:
                widget = ttk.Entry(f, textvariable=var, show="*" if key == "password" else "")
            widget.grid(row=row, column=1, sticky="ew", pady=4)
            self.settings_vars[key] = var
        buttons = ttk.Frame(f)
        buttons.grid(row=len(fields), column=1, sticky="w", pady=12)
        ttk.Button(buttons, text="Save settings", command=self.save_settings).pack(side="left")
        ttk.Button(buttons, text="Test connection", command=self.test_connection).pack(side="left", padx=8)
        self.settings_status = ttk.Label(f, text="")
        self.settings_status.grid(row=len(fields) + 1, column=1, sticky="w")

    def _build_send(self, f):
        f.columnconfigure(1, weight=1)
        self.excel_var = tk.StringVar()
        self.folder_var = tk.StringVar()
        self.subject_var = tk.StringVar()
        self.delay_var = tk.StringVar(value="10")
        self.html_var = tk.BooleanVar(value=False)
        self.when_var = tk.StringVar()
        self.test_var = tk.StringVar()
        self.shared_var = tk.StringVar()
        for key, _, _ in MAP_FIELDS:
            self.map_vars[key] = tk.StringVar(value="")

        r = 0
        ttk.Label(f, text="Excel list").grid(row=r, column=0, sticky="w", pady=3, padx=(0, 10))
        excel_entry = ttk.Entry(f, textvariable=self.excel_var)
        excel_entry.grid(row=r, column=1, sticky="ew", pady=3)
        excel_entry.bind("<Return>", lambda e: self.read_excel_columns())
        excel_entry.bind("<FocusOut>", lambda e: self.read_excel_columns())
        ttk.Button(f, text="Browse...", command=self.browse_excel).grid(row=r, column=2, padx=(8, 0))
        r += 1

        mapping = ttk.LabelFrame(f, text="Excel column mapping", padding=8)
        mapping.grid(row=r, column=0, columnspan=3, sticky="ew", pady=6)
        mapping.columnconfigure(1, weight=1)
        for i, (key, name, _) in enumerate(MAP_FIELDS):
            text = name + (" (required)" if key == "to" else " (optional)")
            ttk.Label(mapping, text=text).grid(row=i, column=0, sticky="w", pady=2, padx=(0, 10))
            box = ttk.Combobox(mapping, textvariable=self.map_vars[key], state="readonly", width=44)
            box.grid(row=i, column=1, sticky="ew", pady=2)
            self.map_boxes[key] = box
        ttk.Label(mapping, text="Choose the Excel column for each item. Columns are suggested "
                                "when the list is chosen. Choose (none) for an item you do not use.").grid(
            row=len(MAP_FIELDS), column=0, columnspan=2, sticky="w", pady=(4, 0))
        r += 1

        ttk.Label(f, text="Attachment to send to everyone (optional)").grid(
            row=r, column=0, sticky="w", pady=3, padx=(0, 10))
        ttk.Entry(f, textvariable=self.shared_var).grid(row=r, column=1, sticky="ew", pady=3)
        ttk.Button(f, text="Browse...", command=self.browse_shared_file).grid(row=r, column=2, padx=(8, 0))
        r += 1

        ttk.Label(f, text="Attachment folder (for per-email files)").grid(
            row=r, column=0, sticky="w", pady=3, padx=(0, 10))
        ttk.Entry(f, textvariable=self.folder_var).grid(row=r, column=1, sticky="ew", pady=3)
        ttk.Button(f, text="Browse...", command=self.browse_folder).grid(row=r, column=2, padx=(8, 0))
        r += 1

        ttk.Label(f, text="Subject").grid(row=r, column=0, sticky="w", pady=3, padx=(0, 10))
        ttk.Entry(f, textvariable=self.subject_var).grid(row=r, column=1, columnspan=2, sticky="ew", pady=3)
        r += 1

        ttk.Label(f, text="Message").grid(row=r, column=0, sticky="nw", pady=3, padx=(0, 10))
        self.body = tk.Text(f, height=8, wrap="word", font=("Segoe UI", 10))
        self.body.grid(row=r, column=1, columnspan=2, sticky="ew", pady=3)
        r += 1
        ttk.Checkbutton(f, text="The message is HTML", variable=self.html_var).grid(
            row=r, column=1, sticky="w", pady=2)
        r += 1
        ttk.Label(f, text="Use {{Column Name}} to insert a value from the Excel list.").grid(
            row=r, column=1, columnspan=2, sticky="w")
        r += 1

        ttk.Label(f, text="Delay between emails (seconds)").grid(row=r, column=0, sticky="w", pady=3, padx=(0, 10))
        ttk.Spinbox(f, from_=0, to=3600, textvariable=self.delay_var, width=8).grid(
            row=r, column=1, sticky="w", pady=3)
        r += 1

        ttk.Label(f, text="Send at (optional)").grid(row=r, column=0, sticky="w", pady=3, padx=(0, 10))
        ttk.Entry(f, textvariable=self.when_var, width=20).grid(row=r, column=1, sticky="w", pady=3)
        ttk.Label(f, text="Leave empty to send now. Format: 2026-12-01 09:00").grid(
            row=r, column=2, sticky="w", padx=8)
        r += 1

        buttons = ttk.Frame(f)
        buttons.grid(row=r, column=0, columnspan=3, sticky="w", pady=8)
        ttk.Button(buttons, text="1. Check list", command=self.check_list).pack(side="left")
        ttk.Button(buttons, text="2. Send now", command=self.send_now).pack(side="left", padx=6)
        ttk.Button(buttons, text="Schedule", command=self.schedule).pack(side="left")
        ttk.Button(buttons, text="Cancel scheduled or running send", command=self.cancel_send).pack(side="left", padx=6)
        r += 1

        ttk.Label(f, text="Test email to").grid(row=r, column=0, sticky="w", pady=3, padx=(0, 10))
        test_row = ttk.Frame(f)
        test_row.grid(row=r, column=1, columnspan=2, sticky="w", pady=3)
        ttk.Entry(test_row, textvariable=self.test_var, width=36).pack(side="left")
        ttk.Button(test_row, text="Send test", command=self.send_test).pack(side="left", padx=8)
        r += 1

        config_row = ttk.Frame(f)
        config_row.grid(row=r, column=0, columnspan=3, sticky="w", pady=(4, 0))
        ttk.Label(config_row, text="Configuration:").pack(side="left", padx=(0, 8))
        ttk.Button(config_row, text="Save config...", command=self.save_config).pack(side="left")
        ttk.Button(config_row, text="Load config...", command=self.load_config).pack(side="left", padx=8)
        r += 1

        self.status = ttk.Label(f, text="Choose the Excel list and fill in the message, then click Check list.",
                                wraplength=900, justify="left")
        self.status.grid(row=r, column=0, columnspan=3, sticky="new", pady=(6, 2))
        r += 1

        tree_frame = ttk.Frame(f)
        tree_frame.grid(row=r, column=0, columnspan=3, sticky="nsew")
        f.rowconfigure(r, weight=1)
        cols = ("row", "to", "cc", "bcc", "subject", "attachments", "check")
        self.preview = ttk.Treeview(tree_frame, columns=cols, show="headings", height=6)
        widths = {"row": 50, "to": 200, "cc": 130, "bcc": 130, "subject": 220, "attachments": 160, "check": 260}
        heads = {"row": "Excel row", "to": "To", "cc": "Cc", "bcc": "Bcc", "subject": "Subject",
                 "attachments": "Attachments", "check": "Check"}
        for c in cols:
            self.preview.heading(c, text=heads[c], anchor="w")
            self.preview.column(c, width=widths[c], anchor="w")
        self.preview.tag_configure("problem", foreground="#b00020")
        scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=self.preview.yview)
        self.preview.configure(yscrollcommand=scroll.set)
        self.preview.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def _build_results(self, f):
        f.rowconfigure(1, weight=1)
        f.columnconfigure(0, weight=1)
        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Button(top, text="Open logs folder", command=self.open_logs).pack(side="left")
        self.counts_label = ttk.Label(top, text="No emails sent in this session yet.")
        self.counts_label.pack(side="left", padx=12)
        frame = ttk.Frame(f)
        frame.grid(row=1, column=0, sticky="nsew")
        cols = ("row", "to", "subject", "status", "message")
        self.results = ttk.Treeview(frame, columns=cols, show="headings")
        heads = {"row": "Excel row", "to": "To", "subject": "Subject", "status": "Status", "message": "Detail"}
        widths = {"row": 70, "to": 240, "subject": 260, "status": 90, "message": 380}
        for c in cols:
            self.results.heading(c, text=heads[c], anchor="w")
            self.results.column(c, width=widths[c], anchor="w")
        self.results.tag_configure("Failed", foreground="#b00020")
        self.results.tag_configure("Skipped", foreground="#7a5b00")
        scroll = ttk.Scrollbar(frame, orient="vertical", command=self.results.yview)
        self.results.configure(yscrollcommand=scroll.set)
        self.results.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    # ----- helpers
    def set_status(self, text, error=False):
        self.status.configure(text=text, foreground="#b00020" if error else "")

    def browse_excel(self):
        path = filedialog.askopenfilename(title="Choose the Excel list",
                                          filetypes=[("Excel files", "*.xlsx *.xlsm")])
        if path:
            self.excel_var.set(path)
            self.read_excel_columns()

    def browse_folder(self):
        path = filedialog.askdirectory(title="Choose the attachment folder")
        if path:
            self.folder_var.set(path)

    def browse_shared_file(self):
        path = filedialog.askopenfilename(title="Choose the file to send to everyone")
        if path:
            self.shared_var.set(path)

    def read_excel_columns(self):
        """Fill the column mapping choices from the Excel list's first row.
        Keeps a mapping that is still valid; suggests one otherwise.
        Returns the items whose saved column was not found."""
        path = self.excel_var.get().strip()
        if not os.path.isfile(path):
            return []
        try:
            headers = read_headers(path)
        except Exception as ex:
            self.set_status(f"Could not read the Excel list: {ex}", error=True)
            return []
        guessed = guess_mapping(headers)
        missing = []
        for key, name, _ in MAP_FIELDS:
            self.map_boxes[key]["values"] = [NONE_LABEL] + headers
            current = self.map_vars[key].get()
            if current == NONE_LABEL:
                continue
            if current and current not in headers:
                missing.append(name)
            if not current or current not in headers:
                self.map_vars[key].set(guessed[key] or NONE_LABEL)
        self.set_status(f"The list has {len(headers)} columns. Check the column mapping, "
                        f"then click 1. Check list.")
        return missing

    def _get_mapping(self):
        mapping = {}
        for key, _, _ in MAP_FIELDS:
            value = self.map_vars[key].get().strip()
            mapping[key] = "" if value in ("", NONE_LABEL) else value
        return mapping

    def _set_mapping(self, mapping):
        for key, _, _ in MAP_FIELDS:
            self.map_vars[key].set((mapping or {}).get(key) or NONE_LABEL)

    def _collect(self):
        excel = self.excel_var.get().strip()
        if not os.path.isfile(excel):
            raise ValueError("Choose the Excel list first.")
        folder = self.folder_var.get().strip()
        if folder and not os.path.isdir(folder):
            raise ValueError("The attachment folder does not exist. Choose it again.")
        shared = self.shared_var.get().strip()
        if shared and not os.path.isfile(shared):
            raise ValueError("The attachment to send to everyone was not found. Choose it again.")
        subject = self.subject_var.get().strip()
        body = self.body.get("1.0", "end").rstrip()
        if not subject:
            raise ValueError("Enter a subject.")
        if not body:
            raise ValueError("Enter the message.")
        mapping = self._get_mapping()
        return {"excel": excel, "folder": folder, "shared": shared, "subject": subject, "body": body,
                "html": bool(self.html_var.get()),
                "mapping": tuple(sorted(mapping.items()))}

    @staticmethod
    def _signature(inputs):
        return tuple(sorted(inputs.items()))

    def _delay(self):
        try:
            value = float(self.delay_var.get())
        except ValueError:
            raise ValueError("The delay must be a number of seconds.")
        if value < 0:
            raise ValueError("The delay cannot be negative.")
        return value

    def _settings_from_form(self):
        host = self.settings_vars["smtp_host"].get().strip()
        if not host:
            raise ValueError("Enter the mail server (SMTP host) on the Settings tab.")
        try:
            port = int(self.settings_vars["smtp_port"].get().strip())
        except ValueError:
            raise ValueError("The port must be a number, for example 587.")
        from_address = self.settings_vars["from_address"].get().strip()
        if not EMAIL_RE.match(from_address):
            raise ValueError("Enter a valid From email address on the Settings tab.")
        return {"smtp_host": host, "smtp_port": port,
                "security": self.settings_vars["security"].get() or "STARTTLS",
                "username": self.settings_vars["username"].get().strip(),
                "from_address": from_address,
                "from_name": self.settings_vars["from_name"].get().strip()}

    # ----- settings
    def save_settings(self):
        data = {k: v.get() for k, v in self.settings_vars.items() if k != "password"}
        try:
            with open(SETTINGS_FILE, "w", encoding="utf-8") as fh:
                json.dump(data, fh, indent=2)
            self.settings_status.configure(text=f"Settings saved in {SETTINGS_FILE}", foreground="")
        except OSError as ex:
            self.settings_status.configure(text=f"Could not save settings: {ex}", foreground="#b00020")

    def _load_settings(self):
        if not os.path.isfile(SETTINGS_FILE):
            self.settings_vars["security"].set("STARTTLS")
            return
        try:
            with open(SETTINGS_FILE, encoding="utf-8") as fh:
                data = json.load(fh)
        except (OSError, ValueError):
            data = {}
        for key, var in self.settings_vars.items():
            if key in data:
                var.set(str(data[key]))
        if not self.settings_vars["security"].get():
            self.settings_vars["security"].set("STARTTLS")
        if not self.settings_vars["smtp_port"].get():
            self.settings_vars["smtp_port"].set("587")

    def test_connection(self):
        try:
            settings = self._settings_from_form()
        except ValueError as ex:
            self.settings_status.configure(text=str(ex), foreground="#b00020")
            return
        password = self.settings_vars["password"].get()
        self.settings_status.configure(text="Connecting...", foreground="")

        def work():
            try:
                server = open_connection(settings, password)
                close_quietly(server)
                self.events.put(("settings", ("The connection works.", False)))
            except Exception as ex:
                self.events.put(("settings", (plain_error(ex), True)))

        threading.Thread(target=work, daemon=True).start()

    # ----- configuration file
    def save_config(self):
        path = filedialog.asksaveasfilename(title="Save configuration", defaultextension=".json",
                                            initialfile="bulk_mailer_config.json",
                                            filetypes=[("Configuration files", "*.json")])
        if not path:
            return
        data = {
            "version": CONFIG_VERSION,
            "smtp": {k: v.get() for k, v in self.settings_vars.items() if k != "password"},
            "excel_file": self.excel_var.get().strip(),
            "column_mapping": self._get_mapping(),
            "shared_attachment": self.shared_var.get().strip(),
            "attachment_folder": self.folder_var.get().strip(),
            "subject": self.subject_var.get(),
            "message": self.body.get("1.0", "end").rstrip(),
            "message_is_html": bool(self.html_var.get()),
            "delay_seconds": self.delay_var.get(),
        }
        try:
            with open(path, "w", encoding="utf-8") as fh:
                json.dump(data, fh, indent=2)
        except OSError as ex:
            self.set_status(f"Could not save the configuration: {ex}", error=True)
            return
        self.set_status(f"Configuration saved to {path}. The password is not included.")

    def load_config(self):
        path = filedialog.askopenfilename(title="Load configuration",
                                          filetypes=[("Configuration files", "*.json")])
        if not path:
            return
        try:
            with open(path, encoding="utf-8") as fh:
                data = json.load(fh)
        except (OSError, ValueError):
            self.set_status("That file could not be read as a configuration.", error=True)
            return
        if not isinstance(data, dict) or data.get("version") != CONFIG_VERSION:
            self.set_status("That file is not a Bulk Mailer configuration.", error=True)
            return

        smtp = data.get("smtp") or {}
        for key, var in self.settings_vars.items():
            if key != "password" and key in smtp:
                var.set(str(smtp[key]))
        self.excel_var.set(str(data.get("excel_file", "")))
        self.shared_var.set(str(data.get("shared_attachment", "")))
        self.folder_var.set(str(data.get("attachment_folder", "")))
        self.subject_var.set(str(data.get("subject", "")))
        self.body.delete("1.0", "end")
        self.body.insert("1.0", str(data.get("message", "")))
        self.html_var.set(bool(data.get("message_is_html", False)))
        self.delay_var.set(str(data.get("delay_seconds", "10")))
        self._set_mapping(data.get("column_mapping") or {})
        self.checked_plan = None

        if not os.path.isfile(self.excel_var.get()):
            self.set_status("Configuration loaded. The Excel list was not found at its saved "
                            "place: choose it again.", error=True)
            return
        missing = self.read_excel_columns()
        if missing:
            self.set_status("Configuration loaded. The saved column for " + ", ".join(missing) +
                            " is not in this Excel list: choose the column again.", error=True)
        else:
            self.set_status("Configuration loaded. Check the list, then send.")

    # ----- list and checking
    def check_list(self):
        try:
            inputs = self._collect()
            headers, rows = load_rows(inputs["excel"])
            plan = build_plan(rows, headers, inputs["subject"], inputs["body"],
                              inputs["html"], inputs["folder"], dict(inputs["mapping"]),
                              inputs["shared"])
        except Exception as ex:
            self.set_status(str(ex), error=True)
            return False
        self.checked_plan = plan
        self.checked_signature = self._signature(inputs)
        self.preview.delete(*self.preview.get_children())
        for item in plan:
            problems = " ".join(item["problems"])
            self.preview.insert("", "end", values=(
                item["row"], ", ".join(item["to"]), ", ".join(item["cc"]),
                ", ".join(item["bcc"]), item["subject"],
                ", ".join(item["attachment_names"]), problems or "OK"),
                tags=("problem",) if problems else ())
        ready = sum(1 for i in plan if not i["problems"])
        if not plan:
            self.set_status("The Excel list has no rows to send.", error=True)
        else:
            self.set_status(f"{ready} email(s) ready, {len(plan) - ready} row(s) with a problem "
                            f"(these will be skipped). Check the table, then send.",
                            error=ready == 0)
        return True

    def _ready_plan(self):
        """Return the checked plan if the inputs have not changed since the check."""
        try:
            inputs = self._collect()
        except ValueError as ex:
            self.set_status(str(ex), error=True)
            return None
        if self.checked_plan is None or self._signature(inputs) != self.checked_signature:
            self.set_status("The list, mapping or message has changed since the last check. "
                            "Click 1. Check list first.", error=True)
            return None
        if not any(not i["problems"] for i in self.checked_plan):
            self.set_status("No email is ready to send. Fix the problems shown in the table.", error=True)
            return None
        return self.checked_plan

    # ----- sending
    def send_now(self):
        plan = self._ready_plan()
        if plan is not None:
            self._start(plan, when=None)

    def schedule(self):
        text = self.when_var.get().strip()
        try:
            when = dt.datetime.strptime(text, "%Y-%m-%d %H:%M")
        except ValueError:
            self.set_status("Enter the time as 2026-12-01 09:00 (year-month-day hour:minute).", error=True)
            return
        if when <= dt.datetime.now():
            self.set_status("That time has already passed. Enter a later time.", error=True)
            return
        plan = self._ready_plan()
        if plan is not None:
            self._start(plan, when=when)

    def send_test(self):
        address = self.test_var.get().strip()
        if not EMAIL_RE.match(address):
            self.set_status("Enter a valid address for the test email.", error=True)
            return
        plan = self._ready_plan()
        if plan is None:
            return
        first = next(i for i in plan if not i["problems"])
        test = dict(first, to=[address], cc=[], bcc=[], subject="[TEST] " + first["subject"])
        self._start([test], when=None, log=False)

    def _start(self, plan, when, log=True):
        if self.busy:
            self.set_status("A send is already running. Wait for it to finish or cancel it.", error=True)
            return
        try:
            settings = self._settings_from_form()
            delay = self._delay()
        except ValueError as ex:
            self.set_status(str(ex), error=True)
            return
        password = self.settings_vars["password"].get()
        self.stop_event = threading.Event()
        self.busy = True
        self.results.delete(*self.results.get_children())
        self.counts_label.configure(text="Sending...")
        self.set_status("Starting...")
        threading.Thread(target=self._run, daemon=True,
                         args=(settings, password, plan, delay, when, self.stop_event, log)).start()

    def _run(self, settings, password, plan, delay, when, stop, log):
        emit = lambda kind, payload: self.events.put((kind, payload))
        try:
            if when:
                emit("progress", f"Scheduled for {when:%d/%m/%Y %H:%M}. Keep this window open. "
                                 f"Cancel it with the Cancel button.")
                while dt.datetime.now() < when:
                    if stop.wait(1):
                        emit("done", {"counts": {"Sent": 0, "Failed": 0, "Skipped": 0},
                                      "cancelled": True, "log": None})
                        return
            send_items(settings, password, plan, delay, emit, stop,
                       log_dir=LOG_DIR if log else None)
        except Exception as ex:
            emit("error", f"The send stopped unexpectedly: {ex}")

    def cancel_send(self):
        if self.busy:
            self.stop_event.set()
            self.set_status("Cancelling. Emails already sent cannot be recalled.")
        else:
            self.set_status("Nothing is scheduled or running.")

    # ----- results
    def open_logs(self):
        os.makedirs(LOG_DIR, exist_ok=True)
        try:
            os.startfile(LOG_DIR)
        except AttributeError:
            self.set_status(f"The logs are in {LOG_DIR}")

    def _add_result(self, rec):
        self.results.insert("", "end", values=(rec["row"], rec["to"], rec["subject"],
                                               rec["status"], rec["message"]),
                            tags=(rec["status"],))
        self.results.yview_moveto(1.0)

    def _finish(self, summary):
        self.busy = False
        c = summary["counts"]
        if summary["cancelled"]:
            text = "Cancelled."
        else:
            text = "Finished."
        text += f" Sent {c['Sent']}, failed {c['Failed']}, skipped {c['Skipped']}."
        if summary.get("log"):
            text += f" Send log: {summary['log']}"
        self.counts_label.configure(text=f"Sent {c['Sent']}, failed {c['Failed']}, skipped {c['Skipped']}")
        self.set_status(text, error=c["Failed"] > 0)

    def _poll_events(self):
        try:
            while True:
                kind, payload = self.events.get_nowait()
                if kind == "progress":
                    self.set_status(payload)
                elif kind == "result":
                    self._add_result(payload)
                elif kind == "done":
                    self._finish(payload)
                elif kind == "error":
                    self.busy = False
                    self.set_status(payload, error=True)
                elif kind == "settings":
                    message, is_error = payload
                    self.settings_status.configure(text=message,
                                                   foreground="#b00020" if is_error else "")
        except queue.Empty:
            pass
        self.after(150, self._poll_events)


if __name__ == "__main__":
    App().mainloop()
