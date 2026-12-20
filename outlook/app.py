"""Local, read-only Outlook exporter and searchable AI mail archive."""
from __future__ import annotations

import argparse
from contextlib import contextmanager
from datetime import datetime, timezone
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import webbrowser

from active_job import find_active_job, monitor_active_job
from archive_core import Archive
from setup_graph import ensure_graph_module

APP_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
DEFAULT_DATA = APP_DIR.parent / "MailArchive"
CONFIG = APP_DIR / "settings.json"


def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def powershell_host():
    runtime_config = APP_DIR / "runtime.json"
    if runtime_config.is_file():
        config = read_json(runtime_config)
        candidate = (APP_DIR / config["powershell7"]).resolve()
        if candidate.is_file():
            return str(candidate)
        raise RuntimeError(
            "Configured PowerShell 7 runtime in runtime.json is missing: " + str(candidate)
        )
    system_pwsh = shutil.which("pwsh")
    if system_pwsh:
        return str(Path(system_pwsh).resolve())
    raise RuntimeError(
        "PowerShell 7 (pwsh) was not found. Install PowerShell 7 (e.g., winget install Microsoft.PowerShell) "
        "or configure a portable path in outlook/runtime.json."
    )


def inside_file(path, root):
    result = Path(path).resolve()
    if not result.is_relative_to(Path(root).resolve()) or not result.is_file():
        raise ValueError("Export record references a file outside the archive spool directory.")
    return result


@contextmanager
def export_lock(data_dir):
    import msvcrt

    Path(data_dir).mkdir(parents=True, exist_ok=True)
    with (Path(data_dir) / ".export.lock").open("a+b") as lock:
        lock.seek(0, 2)
        if lock.tell() == 0:
            lock.write(b"0")
            lock.flush()
        lock.seek(0)
        try:
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError as exc:
            raise RuntimeError(
                "An export task is already running for this archive directory. Wait for it to finish."
            ) from exc
        try:
            yield
        finally:
            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_UNLCK, 1)


def ingest_spool(spool, data_dir, log=print, interrupted=False):
    """Normalize exporter records. Never treat an interrupted run as complete."""
    spool, data_dir = Path(spool).resolve(), Path(data_dir).resolve()
    source_manifest = spool / "manifest.json"
    manifest = (
        read_json(source_manifest)
        if source_manifest.exists()
        else {
            "status": "in_progress",
            "accounts": [],
            "folders": [],
            "errors": [],
            "source": "Outlook",
            "limitations": [
                "Export is still running or has not written its final manifest; "
                "this snapshot covers only items downloaded so far."
            ],
        }
    )
    live_sync = manifest.get("scope") == "new_messages_watch" or spool == data_dir / "_spool" / "watch"
    if live_sync:
        manifest["scope"] = "new_messages_watch"
    keys = manifest.get("record_keys")
    if keys is not None:
        record_paths = [
            spool / "messages" / key / "record.json"
            for key in keys
            if isinstance(key, str) and len(key) == 64 and all(c in "0123456789abcdef" for c in key)
        ]
    else:
        record_paths = sorted((spool / "messages").glob("*/record.json"))
    accounts = {str(a.get("id") or a.get("email")): a for a in manifest.get("accounts", [])}
    errors = list(manifest.get("errors") or [])
    imported = 0
    archive = Archive(data_dir)
    try:
        for record_path in record_paths:
            try:
                record = read_json(inside_file(record_path, spool))
                account = record["account"]
                account_key = str(account.get("id") or account.get("email"))
                accounts[account_key] = account
                attachments = []
                for item in record.get("attachment_files") or []:
                    attachment = {k: v for k, v in item.items() if k != "path"}
                    if item.get("path"):
                        attachment["content"] = inside_file(item["path"], spool).read_bytes()
                    attachments.append(attachment)
                mime = inside_file(record["mime_path"], spool).read_bytes() if record.get("mime_path") else None
                original = (
                    inside_file(record["original_path"], spool).read_bytes() if record.get("original_path") else None
                )
                message = dict(record["message"])
                if record.get("errors"):
                    message["exportErrors"] = record["errors"]
                indexed = archive.ingest_message(
                    account,
                    record["folder"],
                    message,
                    mime_bytes=mime,
                    attachments=attachments,
                    original_bytes=original,
                    original_format="msg",
                )
                if not indexed.get("attachments_complete") or not indexed.get("original_complete"):
                    errors.append(
                        {
                            "stage": "local_incomplete",
                            "message_id": message.get("id"),
                            "attachments_complete": indexed.get("attachments_complete"),
                            "original_complete": indexed.get("original_complete"),
                        }
                    )
                errors.extend(record.get("errors") or [])
                imported += 1
                if imported % 50 == 0:
                    log(f"Indexed {imported} messages into the local AI archive...")
            except Exception as exc:
                errors.append({"stage": "local_index", "record": str(record_path.relative_to(spool)), "error": str(exc)})
                log(f"Failed to index record: {exc}")
        errors = list({json.dumps(e, ensure_ascii=False, sort_keys=True): e for e in errors}.values())
        status = "complete" if manifest.get("status") == "complete" and not errors and not interrupted else "partial"
        for account in accounts.values():
            folders = [
                f
                for f in manifest.get("folders", [])
                if not f.get("account_id") or str(f.get("account_id")) in (str(account.get("id")), str(account.get("email")))
            ]
            account_manifest = archive.finalize(
                account,
                folders,
                status=status,
                errors=errors,
                source=manifest.get("source", "Outlook"),
                source_counts=manifest.get("counts", {}),
                limitations=manifest.get("limitations", []),
                scope=manifest.get("scope"),
                refresh_indexes_only=live_sync and (archive.account_path(account) / "manifest.json").exists(),
                source_manifest=str(source_manifest),
                messages_indexed_this_run=imported,
            )
            if account_manifest.get("status") != "complete":
                status = "partial"
        report = {
            "status": status if accounts else manifest.get("status", "partial"),
            "messages_indexed_this_run": imported,
            "accounts": list(accounts.values()),
            "error_count": len(errors),
            "errors": errors,
            "source": manifest.get("source"),
            "live_sync": live_sync,
            "scope": manifest.get("scope"),
            "limitations": manifest.get("limitations", []),
            "source_counts": manifest.get("counts", {}),
            "finished_at": datetime.now(timezone.utc).isoformat(),
        }
        data_dir.mkdir(parents=True, exist_ok=True)
        report_file = "last-live-run.json" if live_sync else "last-run.json"
        (data_dir / report_file).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        run_label = "Live mail sync" if live_sync else "Archive export"
        log(f"{run_label} indexed {imported} messages; status: {report['status']}. See {report_file}.")
        return report
    finally:
        archive.close()


def format_event(line):
    try:
        event = json.loads(line)
        return str(event.get("text") or event.get("message") or line)
    except (ValueError, TypeError):
        return line


def run_export(
    source,
    data_dir,
    log=print,
    cancel=None,
    client_id="",
    tenant_id="",
    on_sync=None,
    watch_after_export=False,
    remember_login=True,
    require_silent=False,
):
    with export_lock(data_dir):
        return _run_export(
            source,
            data_dir,
            log,
            cancel,
            client_id,
            tenant_id,
            on_sync,
            watch_after_export,
            remember_login,
            require_silent,
        )


def _run_export(
    source,
    data_dir,
    log=print,
    cancel=None,
    client_id="",
    tenant_id="",
    on_sync=None,
    watch_after_export=False,
    remember_login=True,
    require_silent=False,
):
    data_dir = Path(data_dir).resolve()
    spool = data_dir / "_spool" / source
    spool.mkdir(parents=True, exist_ok=True)
    watch_resume = None
    if source == "watch" and (spool / "manifest.json").exists():
        try:
            watch_resume = read_json(spool / "manifest.json").get("next_received_since_utc")
            if watch_resume:
                datetime.fromisoformat(str(watch_resume).replace("Z", "+00:00"))
        except (OSError, ValueError, TypeError):
            watch_resume = None
    for name in ("manifest.json", "cancel.flag"):
        old = spool / name
        if old.exists():
            history = spool / "history"
            history.mkdir(exist_ok=True)
            old.replace(history / (datetime.now().strftime("%Y%m%d-%H%M%S-%f-") + name))
    if source in ("graph", "watch"):
        ensure_graph_module(APP_DIR, log)
    script = APP_DIR / {
        "graph": "export_graph.ps1",
        "com": "export_outlook_com.ps1",
        "watch": "watch_graph.ps1",
    }[source]
    powershell = powershell_host()
    command = [
        str(powershell),
        "-NoProfile",
        "-STA",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script),
        "-SpoolRoot",
        str(spool),
    ]
    if source == "watch" and watch_resume:
        command += ["-StartUtc", str(watch_resume)]
    if source == "graph" and watch_after_export:
        command += ["-WatchAfterExport"]
    if source in ("graph", "watch"):
        if not remember_login:
            command += ["-NoRememberLogin"]
        if require_silent:
            command += ["-RequireSilent"]
        if client_id.strip():
            command += ["-ClientId", client_id.strip()]
        if tenant_id.strip():
            command += ["-TenantId", tenant_id.strip()]
        log("Restoring Microsoft sign-in; if verification is needed, a device code will appear below.")
    log_path = spool / "console.log"
    event_queue = queue.Queue()
    raw_log = logging.getLogger("outlook-spool:" + str(log_path))
    raw_log.setLevel(logging.INFO)
    raw_log.propagate = False
    for previous_handler in list(raw_log.handlers):
        previous_handler.close()
        raw_log.removeHandler(previous_handler)
    handler = RotatingFileHandler(log_path, maxBytes=4 * 1024 * 1024, backupCount=3, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(message)s"))
    raw_log.addHandler(handler)
    creation_flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    process = subprocess.Popen(
        command,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        encoding="utf-8",
        errors="replace",
        creationflags=creation_flags,
    )

    def incoming_events():
        try:
            for line in process.stdout:
                raw_log.info(line.rstrip("\r\n"))
                event_queue.put(line)
        finally:
            process.stdout.close()
            event_queue.put(None)

    reader = threading.Thread(target=incoming_events, daemon=True)
    reader.start()
    (spool / "process.pid").write_text(str(process.pid), encoding="ascii")
    cancelled_at = None
    active_spool = spool
    baseline_report = None

    def receive_line(line):
        nonlocal active_spool, baseline_report
        if not line.strip():
            return
        log(format_event(line.strip()))
        try:
            event = json.loads(line)
        except (ValueError, TypeError):
            return
        if not isinstance(event, dict):
            return
        kind, details = event.get("type"), event.get("details") or {}
        if kind == "baseline_complete" and source == "graph":
            baseline_report = ingest_spool(spool, data_dir, log)
            if on_sync:
                on_sync(dict(baseline_report, phase="baseline"))
        elif kind == "watch_started" and source == "graph":
            proposed = Path(details.get("spool", "")).resolve()
            if proposed != data_dir / "_spool" / "watch":
                raise RuntimeError("Sync worker reported an unexpected local spool directory.")
            active_spool = proposed
            if cancel and cancel.is_set():
                active_spool.mkdir(parents=True, exist_ok=True)
                (active_spool / "cancel.flag").touch()
        elif kind == "sync":
            proposed = Path(details.get("spool") or active_spool).resolve()
            if proposed != data_dir / "_spool" / "watch":
                raise RuntimeError("Sync event referenced an unexpected local spool directory.")
            active_spool = proposed
            report = ingest_spool(proposed, data_dir, log)
            if on_sync:
                on_sync(report)

    stream_ended = False
    while True:
        try:
            line = event_queue.get(timeout=0.4)
            if line is None:
                stream_ended = True
            else:
                receive_line(line)
            while not event_queue.empty():
                line = event_queue.get_nowait()
                if line is None:
                    stream_ended = True
                else:
                    receive_line(line)
        except queue.Empty:
            pass
        if cancel and cancel.is_set():
            if cancelled_at is None:
                (active_spool / "cancel.flag").touch()
                cancelled_at = time.monotonic()
                log("Stopping sync; already exported messages will be preserved.")
            elif time.monotonic() - cancelled_at > 8 and process.poll() is None:
                process.terminate()
        if process.poll() is not None and stream_ended:
            break
    handler.close()
    raw_log.removeHandler(handler)
    log("Updating local archive files and full-text search index...")
    if baseline_report is not None:
        if active_spool != spool and (active_spool / "manifest.json").exists():
            live_report = ingest_spool(active_spool, data_dir, log, interrupted=process.returncode != 0)
            baseline_report["watch_status"] = live_report["status"]
        baseline_report["worker_exit_code"] = process.returncode
        return baseline_report
    report = ingest_spool(spool, data_dir, log, interrupted=process.returncode != 0)
    report["worker_exit_code"] = process.returncode
    return report


class MailArchiveApp:
    def __init__(self, root):
        self.root = root
        root.title("Outlook Mail Archive - Local AI Knowledge Base")
        root.geometry("1060x760")
        root.minsize(860, 640)
        self.events = queue.Queue()
        self.busy = False
        self.cancel_event = threading.Event()
        self.settings = read_json(CONFIG) if CONFIG.exists() else {}
        self.output = tk.StringVar(value=str((APP_DIR / self.settings.get("output", "../MailArchive")).resolve()))
        self.status = tk.StringVar(value="Ready - no mail exported yet")
        self.client_id = tk.StringVar(value=self.settings.get("client_id", ""))
        self.tenant_id = tk.StringVar(value=self.settings.get("tenant_id", ""))
        self.remember_login = tk.BooleanVar(value=self.settings.get("remember_login", True))
        self.device_code = tk.StringVar(value="Waiting for device code")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TButton", font=("Segoe UI", 10), padding=7)
        style.configure("TLabel", font=("Segoe UI", 10))
        main = ttk.Frame(root, padding=22)
        main.pack(fill="both", expand=True)
        ttk.Label(main, text="Sync Outlook Mail into a Local AI-Readable Archive", font=("Segoe UI", 18, "bold")).pack(
            anchor="w"
        )
        ttk.Label(
            main,
            text="Saves plain text, raw MIME/MSG originals, and attachments by account/year/month while preserving folder structure.",
            foreground="#4b5969",
        ).pack(anchor="w", pady=(5, 15))
        location = ttk.Frame(main)
        location.pack(fill="x")
        ttk.Label(location, text="Archive folder").pack(side="left", padx=(0, 10))
        ttk.Entry(location, textvariable=self.output).pack(side="left", fill="x", expand=True)
        self.browse_button = ttk.Button(location, text="Browse...", command=self.choose_folder)
        self.browse_button.pack(side="left", padx=(8, 0))
        self.tabs = ttk.Notebook(main)
        self.tabs.pack(fill="both", expand=True, pady=(17, 10))
        export_tab, search_tab = ttk.Frame(self.tabs, padding=15), ttk.Frame(self.tabs, padding=15)
        self.tabs.add(export_tab, text="Export & Sync")
        self.tabs.add(search_tab, text="Search Archive")
        ttk.Label(
            export_tab,
            text="Outlook Web / Microsoft 365: Official Read-Only Sign-In",
            font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            export_tab,
            text="Requests only User.Read and Mail.Read (read-only). Institutional tenants may require admin consent; passwords are never saved.",
            wraplength=930,
        ).pack(anchor="w", pady=(4, 10))
        actions = ttk.Frame(export_tab)
        actions.pack(fill="x")
        self.graph_button = ttk.Button(actions, text="Full Export + Continuous Sync", command=lambda: self.start("graph"))
        self.graph_button.pack(side="left")
        self.com_button = ttk.Button(actions, text="Export Classic Outlook (COM)", command=lambda: self.start("com"))
        self.com_button.pack(side="left", padx=9)
        self.watch_button = ttk.Button(actions, text="Watch New Mail (30s)", command=lambda: self.start("watch"))
        self.watch_button.pack(side="left")
        self.cancel_button = ttk.Button(actions, text="Stop", command=self.cancel_event.set, state="disabled")
        self.cancel_button.pack(side="right")
        ttk.Label(
            export_tab,
            text="Classic Outlook COM requires a locally configured classic Outlook profile. New Outlook web sessions cannot be read via COM.",
            foreground="#526376",
        ).pack(anchor="w", pady=(7, 4))
        login = ttk.Frame(export_tab)
        login.pack(fill="x", pady=(1, 6))
        ttk.Label(login, textvariable=self.device_code, font=("Consolas", 13, "bold"), foreground="#165bb4").pack(
            side="left"
        )
        ttk.Button(login, text="Open Microsoft Sign-In", command=self.open_microsoft).pack(side="left", padx=10)
        ttk.Button(login, text="Copy Code", command=self.copy_code).pack(side="left")
        ttk.Checkbutton(
            export_tab,
            text="Remember sign-in (encrypted local Windows SDK token cache)",
            variable=self.remember_login,
            command=self.save_preferences,
        ).pack(anchor="w", pady=(0, 6))
        advanced = ttk.LabelFrame(export_tab, text="Optional: Organization-Approved App Registration (leave blank by default)", padding=8)
        advanced.pack(fill="x", pady=(4, 9))
        ttk.Label(advanced, text="Client ID").grid(row=0, column=0, padx=5)
        ttk.Entry(advanced, textvariable=self.client_id, width=37).grid(row=0, column=1, sticky="ew")
        ttk.Label(advanced, text="Tenant ID").grid(row=0, column=2, padx=5)
        ttk.Entry(advanced, textvariable=self.tenant_id, width=28).grid(row=0, column=3, sticky="ew")
        advanced.columnconfigure(1, weight=1)
        advanced.columnconfigure(3, weight=1)
        self.log_text = tk.Text(
            export_tab,
            wrap="word",
            font=("Consolas", 10),
            height=12,
            bg="#f3f6fa",
            relief="flat",
            padx=9,
            pady=8,
        )
        self.log_text.pack(fill="both", expand=True)
        self.log_text.configure(state="disabled")
        self.search_query = tk.StringVar()
        bar = ttk.Frame(search_tab)
        bar.pack(fill="x")
        query = ttk.Entry(bar, textvariable=self.search_query)
        query.pack(side="left", fill="x", expand=True)
        query.bind("<Return>", lambda _: self.search())
        ttk.Button(bar, text="Search", command=self.search).pack(side="left", padx=(8, 0))
        ttk.Label(
            search_tab,
            text="Search subjects, addresses, folders, and bodies. Double-click a result to open its Markdown file.",
            foreground="#526376",
        ).pack(anchor="w", pady=8)
        self.results = ttk.Treeview(search_tab, columns=("date", "subject", "folder"), show="headings")
        for key, label, width in (("date", "Date (UTC)", 170), ("subject", "Subject", 520), ("folder", "Folder", 180)):
            self.results.heading(key, text=label)
            self.results.column(key, width=width)
        self.results.pack(fill="both", expand=True)
        self.results.bind("<Double-1>", self.open_result)
        self.result_paths = {}
        footer = ttk.Frame(main)
        footer.pack(fill="x")
        ttk.Label(footer, textvariable=self.status, wraplength=690).pack(side="left")
        ttk.Button(footer, text="Open Archive", command=self.open_output).pack(side="right")
        ttk.Button(footer, text="Documentation", command=self.open_readme).pack(side="right", padx=8)
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.after(150, self.poll)
        root.after(300, self.attach_existing_job)
        previous = Path(self.output.get()) / "last-run.json"
        if previous.exists():
            try:
                last = read_json(previous)
                self.status.set(f"Last run: {last['status']} | indexed {last['messages_indexed_this_run']} messages")
            except (ValueError, KeyError):
                pass

    def open_readme(self):
        for candidate in (APP_DIR.parent / "README.md", APP_DIR / "README.md"):
            if candidate.is_file():
                os.startfile(str(candidate))
                return
        messagebox.showinfo("Documentation", "See README.md in the project root directory.", parent=self.root)

    def choose_folder(self):
        folder = filedialog.askdirectory(initialdir=self.output.get())
        if folder:
            self.output.set(folder)
            self.attach_existing_job()

    def save_preferences(self):
        self.settings = {
            "output": self.output.get(),
            "client_id": self.client_id.get(),
            "tenant_id": self.tenant_id.get(),
            "remember_login": self.remember_login.get(),
        }
        CONFIG.write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def append_log(self, value):
        found = re.search(r"enter the code\s+([A-Z0-9]{8,12})", str(value), re.I)
        if found:
            self.device_code.set(found.group(1).upper())
            self.status.set("Enter the device code above on the Microsoft sign-in page and choose your mailbox.")
        if str(value).startswith(("Connected:", "Watching recent mail using", "Exporting folder:", "Enumerated ")):
            self.device_code.set("Signed in")
            self.status.set("Mailbox connected - archiving or watching messages")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", time.strftime("%H:%M:%S  ") + str(value) + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def start(self, source):
        if self.busy:
            return
        if self.attach_existing_job():
            return
        destination = Path(self.output.get()).expanduser().resolve()
        destination.mkdir(parents=True, exist_ok=True)
        self.save_preferences()
        self.busy = True
        self.cancel_event.clear()
        self.device_code.set("Restoring sign-in" if self.remember_login.get() else "Waiting for device code")
        self.status.set(
            "Restoring saved Microsoft sign-in..."
            if self.remember_login.get()
            else "Complete sign-in on the Microsoft page when the device code appears."
        )
        for button in (self.graph_button, self.com_button, self.watch_button, self.browse_button):
            button.configure(state="disabled")
        self.cancel_button.configure(state="normal")
        client, tenant = self.client_id.get(), self.tenant_id.get()
        remember = self.remember_login.get()

        def work():
            try:
                report = run_export(
                    source,
                    destination,
                    lambda text: self.events.put(("log", text)),
                    self.cancel_event,
                    client,
                    tenant,
                    on_sync=lambda report: self.events.put(("live", report)),
                    watch_after_export=source == "graph",
                    remember_login=remember,
                )
                self.events.put(("done", report))
            except Exception as exc:
                self.events.put(("error", str(exc)))

        threading.Thread(target=work, daemon=True).start()

    def attach_existing_job(self):
        if self.busy:
            return False
        destination = Path(self.output.get()).expanduser().resolve()
        try:
            job = find_active_job(destination)
        except (OSError, ValueError):
            return False
        if not job:
            return False
        self.busy = True
        self.cancel_event.clear()
        self.device_code.set("Attached to running job")
        self.status.set("Attached to active mail sync task - view live progress or click Stop")
        for button in (self.graph_button, self.com_button, self.watch_button, self.browse_button):
            button.configure(state="disabled")
        self.cancel_button.configure(state="normal")
        self.append_log("Attached to an already-running local export/sync task; no extra sign-in required.")

        def monitor():
            try:
                result = monitor_active_job(
                    job,
                    destination,
                    log=lambda text: self.events.put(("log", text)),
                    on_event=lambda event: self.events.put(("attached", event)),
                    cancel=self.cancel_event,
                )
                report = result.get("baseline_report") or result.get("live_report") or {
                    "status": "partial",
                    "messages_indexed_this_run": 0,
                    "error_count": 0,
                }
                self.events.put(("done", report))
            except Exception as exc:
                self.events.put(("error", str(exc)))

        threading.Thread(target=monitor, daemon=True).start()
        return True

    def poll(self):
        while not self.events.empty():
            kind, value = self.events.get()
            if kind == "log":
                self.append_log(value)
            elif kind == "attached":
                event_type = value.get("type")
                if event_type == "sync":
                    self.status.set("Live mail sync running (30s interval) - archive index updating automatically")
                elif event_type == "baseline_complete":
                    self.status.set("Historical enumeration finished - updating index and starting live sync")
                elif event_type == "watch_started":
                    self.status.set("Started live new-mail watcher using the current sign-in session")
            elif kind == "live":
                if value.get("phase") == "baseline":
                    self.status.set(
                        f"Historical archive: {value['status']} | {value['messages_indexed_this_run']} messages | starting live sync"
                    )
                else:
                    self.status.set(
                        f"Live sync active (30s interval) | indexed {value['messages_indexed_this_run']} recent messages"
                    )
            else:
                self.busy = False
                for button in (self.graph_button, self.com_button, self.watch_button, self.browse_button):
                    button.configure(state="normal")
                self.cancel_button.configure(state="disabled")
                if kind == "error":
                    self.status.set("Export did not finish - see log for details")
                    self.append_log(value)
                else:
                    state = value["status"]
                    count = value["messages_indexed_this_run"]
                    label = "Accessible scope exported" if state == "complete" else "Incomplete or partial export"
                    self.status.set(f"{label} | indexed {count} messages | errors: {value['error_count']}")
        self.root.after(150, self.poll)

    def search(self):
        try:
            archive = Archive(Path(self.output.get()))
            try:
                found = archive.search(self.search_query.get(), limit=200)
            finally:
                archive.close()
            self.results.delete(*self.results.get_children())
            self.result_paths.clear()
            for result in found:
                key = self.results.insert(
                    "",
                    "end",
                    values=(
                        result.get("date_utc", result.get("received_at", "")),
                        result.get("subject", ""),
                        result.get("folder_path", result.get("folder", "")),
                    ),
                )
                self.result_paths[key] = result.get("markdown_path") or result.get("path")
            self.status.set(f"Found {len(found)} messages (showing up to 200)")
        except Exception as exc:
            self.status.set(f"Search failed: {exc}")

    def open_result(self, event=None):
        for selected in self.results.selection():
            path = self.result_paths.get(selected)
            if path:
                target = Path(path)
                if not target.is_absolute():
                    target = Path(self.output.get()) / target
                if target.is_dir():
                    target = target / "message.md"
                if target.exists():
                    os.startfile(str(target))

    def open_output(self):
        folder = Path(self.output.get()).resolve()
        folder.mkdir(parents=True, exist_ok=True)
        os.startfile(str(folder))

    def open_microsoft(self):
        url = "https://microsoft.com/devicelogin"
        for environment in ("ProgramFiles(x86)", "ProgramFiles"):
            edge = Path(os.environ.get(environment, "C:\\Program Files")) / "Microsoft/Edge/Application/msedge.exe"
            if edge.is_file():
                subprocess.Popen([str(edge), url])
                return
        webbrowser.open(url)

    def copy_code(self):
        code = self.device_code.get()
        if re.fullmatch(r"[A-Z0-9]{8,12}", code):
            self.root.clipboard_clear()
            self.root.clipboard_append(code)

    def close(self):
        if self.busy:
            messagebox.showinfo(
                "Sync Still Running",
                "Click Stop first and wait for the export to finish before closing. Exported mail is preserved.",
            )
            return
        self.save_preferences()
        self.root.destroy()


def main():
    if sys.stdout is not None:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
    parser = argparse.ArgumentParser(description="Read-only local Outlook mail archive")
    parser.add_argument("--source", choices=["graph", "com", "watch"])
    parser.add_argument("--output", type=Path, default=DEFAULT_DATA)
    parser.add_argument("--import-spool", type=Path)
    parser.add_argument("--search")
    parser.add_argument("--autostart", choices=["graph", "com", "watch"])
    parser.add_argument("--watch-after-export", action="store_true")
    parser.add_argument("--no-remember-login", action="store_true")
    parser.add_argument("--require-silent", action="store_true")
    args = parser.parse_args()
    if args.import_spool:
        print(json.dumps(ingest_spool(args.import_spool, args.output), ensure_ascii=False))
    elif args.source:
        report = run_export(
            args.source,
            args.output,
            watch_after_export=args.watch_after_export,
            remember_login=not args.no_remember_login,
            require_silent=args.require_silent,
        )
        print(json.dumps(report, ensure_ascii=False))
        raise SystemExit(report.get("worker_exit_code", 0))
    elif args.search is not None:
        archive = Archive(args.output)
        try:
            print(json.dumps(archive.search(args.search, limit=100), ensure_ascii=False, indent=2))
        finally:
            archive.close()
    else:
        root = tk.Tk()
        app = MailArchiveApp(root)
        if args.autostart:
            root.after(500, lambda: app.start(args.autostart))
        root.mainloop()


if __name__ == "__main__":
    main()
