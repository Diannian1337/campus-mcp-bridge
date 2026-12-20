"""Windows Outlook mail sync host supervisor and control panel."""
from __future__ import annotations

import argparse
from contextlib import contextmanager
import ctypes
from ctypes import wintypes as wt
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

FROZEN = getattr(sys, "frozen", False)
SOURCE_BASE = Path(__file__).resolve().parent
ROOT = Path(sys.executable).resolve().parent if FROZEN else SOURCE_BASE.parent
HIDDEN = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0


def now():
    return datetime.now(timezone.utc).isoformat()


def read_json(path, default=None):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return {} if default is None else default


def atomic_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp, path)


def self_command(*args):
    return [sys.executable, *args] if FROZEN else [sys.executable, str(Path(__file__).resolve()), *args]


def resolve_powershell(root=ROOT):
    bundled = Path(root) / "runtime/powershell/pwsh.exe"
    if bundled.is_file():
        return str(bundled)
    system = shutil.which("pwsh")
    if system:
        return str(Path(system).resolve())
    raise FileNotFoundError(
        "PowerShell 7 (pwsh) was not found. Install PowerShell 7 or bundle it under runtime/powershell/pwsh.exe."
    )


def resolve_outlook_dir(root=ROOT):
    root = Path(root)
    for name in ("outlook", "Outlook"):
        candidate = root / name
        if candidate.is_dir():
            return candidate
    return root / "outlook"


def process_info(pid):
    if os.name != "nt":
        return None
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
    kernel.OpenProcess.restype = wt.HANDLE
    kernel.CloseHandle.argtypes = [wt.HANDLE]
    kernel.WaitForSingleObject.argtypes = [wt.HANDLE, wt.DWORD]
    kernel.QueryFullProcessImageNameW.argtypes = [wt.HANDLE, wt.DWORD, wt.LPWSTR, ctypes.POINTER(wt.DWORD)]
    kernel.GetProcessTimes.argtypes = [wt.HANDLE, *([ctypes.POINTER(wt.FILETIME)] * 4)]
    handle = kernel.OpenProcess(0x1000 | 0x100000, False, int(pid))
    if not handle:
        return None
    try:
        size, image = wt.DWORD(32768), ctypes.create_unicode_buffer(32768)
        created, exited, kt, ut = (wt.FILETIME() for _ in range(4))
        if not kernel.QueryFullProcessImageNameW(handle, 0, image, ctypes.byref(size)):
            return None
        if not kernel.GetProcessTimes(handle, ctypes.byref(created), ctypes.byref(exited), ctypes.byref(kt), ctypes.byref(ut)):
            return None
        ticks = (created.dwHighDateTime << 32) | created.dwLowDateTime
        return {
            "image": image.value,
            "created": ticks / 10_000_000 - 11644473600,
            "running": kernel.WaitForSingleObject(handle, 0) == 258,
        }
    finally:
        kernel.CloseHandle(handle)


def daemon_running(root=ROOT):
    status = read_json(Path(root) / "state/host-status.json")
    try:
        info = process_info(status["pid"])
        expected = Path(sys.executable).resolve()
        return bool(
            info
            and info["running"]
            and Path(info["image"]).resolve() == expected
            and abs(info["created"] - status["process_created"]) < 1
        )
    except (KeyError, ValueError, OSError, TypeError):
        return False


@contextmanager
def instance_lock(root):
    import msvcrt

    root = Path(root)
    (root / "state").mkdir(parents=True, exist_ok=True)
    with (root / "state/host.lock").open("a+b") as handle:
        handle.seek(0, 2)
        if not handle.tell():
            handle.write(b"0")
            handle.flush()
        handle.seek(0)
        try:
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError as exc:
            raise RuntimeError("The background sync host is already running.") from exc
        try:
            yield
        finally:
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)


class Job:
    """A private Windows Job Object owns only processes spawned by this controller."""

    def __init__(self):
        class Basic(ctypes.Structure):
            _fields_ = [
                ("ProcessTime", ctypes.c_longlong),
                ("JobTime", ctypes.c_longlong),
                ("LimitFlags", wt.DWORD),
                ("MinWorkingSet", ctypes.c_size_t),
                ("MaxWorkingSet", ctypes.c_size_t),
                ("ActiveProcesses", wt.DWORD),
                ("Affinity", ctypes.c_size_t),
                ("Priority", wt.DWORD),
                ("Scheduling", wt.DWORD),
            ]

        class IO(ctypes.Structure):
            _fields_ = [
                (name, ctypes.c_ulonglong)
                for name in ("read_ops", "write_ops", "other_ops", "read_bytes", "write_bytes", "other_bytes")
            ]

        class Extended(ctypes.Structure):
            _fields_ = [
                ("Basic", Basic),
                ("IO", IO),
                ("ProcessMemory", ctypes.c_size_t),
                ("JobMemory", ctypes.c_size_t),
                ("PeakProcessMemory", ctypes.c_size_t),
                ("PeakJobMemory", ctypes.c_size_t),
            ]

        self.kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        self.kernel.CreateJobObjectW.argtypes = [ctypes.c_void_p, wt.LPCWSTR]
        self.kernel.CreateJobObjectW.restype = wt.HANDLE
        self.kernel.SetInformationJobObject.argtypes = [wt.HANDLE, ctypes.c_int, ctypes.c_void_p, wt.DWORD]
        self.kernel.AssignProcessToJobObject.argtypes = [wt.HANDLE, wt.HANDLE]
        self.kernel.CloseHandle.argtypes = [wt.HANDLE]
        self.handle = self.kernel.CreateJobObjectW(None, None)
        limits = Extended()
        limits.Basic.LimitFlags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not self.handle or not self.kernel.SetInformationJobObject(
            self.handle, 9, ctypes.byref(limits), ctypes.sizeof(limits)
        ):
            self.close()
            raise ctypes.WinError(ctypes.get_last_error())

    def assign(self, process):
        if not self.kernel.AssignProcessToJobObject(self.handle, wt.HANDLE(int(process._handle))):
            raise ctypes.WinError(ctypes.get_last_error())

    def close(self):
        if getattr(self, "handle", None):
            self.kernel.CloseHandle(self.handle)
            self.handle = None


def file_logger(root, name):
    directory = Path(root) / "logs"
    directory.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger(f"{root}:{name}")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        handler = RotatingFileHandler(directory / f"{name}.log", maxBytes=4 * 1024 * 1024, backupCount=3, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s %(message)s"))
        logger.addHandler(handler)
    return logger


class Worker:
    def __init__(self, root, name, command):
        self.root, self.name, self.command = Path(root), name, command
        self.process = self.job = None
        self.reader = None
        self.started = self.retry_at = 0.0
        self.failures = 0
        self.state = "waiting"
        self.exit_code = None
        self.log = file_logger(self.root, name)

    def start(self):
        self.job = Job()
        try:
            self.process = subprocess.Popen(
                self.command,
                cwd=self.root,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                encoding="utf-8",
                errors="replace",
                creationflags=HIDDEN,
                env={**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"},
            )
            try:
                self.job.assign(self.process)
            except OSError:
                # A short diagnostic process can exit before assignment completes.
                if self.process.poll() is None:
                    raise
        except Exception:
            if self.process:
                if self.process.poll() is None:
                    self.process.terminate()
                self.process.wait(timeout=5)
                if self.process.stdout:
                    self.process.stdout.close()
                self.process = None
            self.job.close()
            self.job = None
            raise
        self.started = time.monotonic()
        self.state = "running"
        self.log.info("Started pid=%s", self.process.pid)
        output_process = self.process

        def output():
            try:
                for line in output_process.stdout:
                    if line.strip():
                        self.log.info(line.rstrip())
            finally:
                output_process.stdout.close()

        self.reader = threading.Thread(target=output, daemon=True)
        self.reader.start()

    def tick(self):
        if self.state == "needs_login":
            return
        if self.process and self.process.poll() is not None:
            self.exit_code = self.process.returncode
            self.job.close()
            self.job = None
            if self.reader:
                self.reader.join(timeout=2)
            duration = time.monotonic() - self.started
            self.process = None
            if self.name == "Outlook" and self.exit_code == 3:
                self.state = "needs_login"
                self.log.warning(
                    "Saved sign-in needs attention. Paused until Start is selected again; no device-code loop."
                )
                return
            self.failures = 0 if duration > 600 else self.failures + 1
            delay = min(1800, 30 * 2 ** min(self.failures, 6))
            self.retry_at = time.monotonic() + delay
            self.state = "retry_wait"
            self.log.warning("Exited code=%s; retry in %ss", self.exit_code, delay)
        if self.process is None and time.monotonic() >= self.retry_at:
            try:
                self.start()
            except Exception as exc:
                self.state = "retry_wait"
                self.retry_at = time.monotonic() + 300
                self.log.error("Could not start worker: %s", exc)

    def status(self):
        return {
            "state": self.state,
            "pid": self.process.pid if self.process else None,
            "exit_code": self.exit_code,
            "retry_in_seconds": max(0, int(self.retry_at - time.monotonic())) if self.state == "retry_wait" else None,
        }

    def finish(self):
        if self.job:
            self.job.close()
            self.job = None
        if self.process:
            try:
                self.process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                self.process.terminate()
                self.process.wait(timeout=5)
        if self.reader:
            self.reader.join(timeout=2)
        for handler in list(self.log.handlers):
            handler.close()
            self.log.removeHandler(handler)
        self.state = "stopped"


def worker_commands(root=ROOT):
    root = Path(root)
    outlook_dir = resolve_outlook_dir(root)
    exe = outlook_dir / "OutlookMailArchive.exe"
    if exe.is_file() or FROZEN:
        base = [str(exe)]
    else:
        base = [sys.executable, str(outlook_dir / "app.py")]
    return {
        "Outlook": [
            *base,
            "--source",
            "graph",
            "--watch-after-export",
            "--require-silent",
            "--output",
            str(root / "MailArchive"),
        ],
    }


def signal_workers(root=ROOT):
    root = Path(root)
    for source in ("graph", "watch"):
        folder = root / "MailArchive/_spool" / source
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "cancel.flag").touch()


def run_daemon(root=ROOT, commands=None):
    root = Path(root)
    with instance_lock(root):
        stop = root / "state/stop.flag"
        stop.unlink(missing_ok=True)
        for source in ("graph", "watch"):
            (root / "MailArchive/_spool" / source / "cancel.flag").unlink(missing_ok=True)
        workers = [Worker(root, name, command) for name, command in (commands or worker_commands(root)).items()]
        hostlog = file_logger(root, "host")
        info = process_info(os.getpid())
        status = {"pid": os.getpid(), "process_created": info["created"], "started_at_utc": now(), "status": "running"}
        hostlog.info("Outlook mail sync host started")
        try:
            while not stop.exists():
                retry = root / "state/retry.flag"
                if retry.exists():
                    retry.unlink(missing_ok=True)
                    for worker in workers:
                        if worker.state == "needs_login":
                            worker.state, worker.retry_at, worker.failures = "waiting", 0.0, 0
                for worker in workers:
                    worker.tick()
                status.update(updated_at_utc=now(), workers={w.name: w.status() for w in workers})
                atomic_json(root / "state/host-status.json", status)
                time.sleep(2)
        finally:
            status["status"] = "stopping"
            atomic_json(root / "state/host-status.json", status)
            signal_workers(root)
            deadline = time.monotonic() + 30
            while time.monotonic() < deadline and any(w.process and w.process.poll() is None for w in workers):
                time.sleep(0.25)
            for worker in workers:
                worker.finish()
            status.update(status="stopped", updated_at_utc=now(), workers={w.name: w.status() for w in workers})
            atomic_json(root / "state/host-status.json", status)
            hostlog.info("Outlook mail sync host stopped")


def start_daemon(root=ROOT):
    root = Path(root)
    if daemon_running(root):
        # Explicit Start releases only paused auth failures, without interrupting healthy workers.
        (root / "state/retry.flag").touch()
        return "Background host is already running. Sync will resume once sign-in is complete."
    subprocess.Popen(self_command("--daemon"), cwd=root, creationflags=HIDDEN)
    return "Starting background sync. It will keep running after you close this control panel."


def request_stop(root=ROOT):
    root = Path(root)
    (root / "state").mkdir(parents=True, exist_ok=True)
    (root / "state/stop.flag").touch()
    return "Stopping background sync (may take up to 30 seconds to flush cleanly)."


def make_plugin(root=ROOT):
    from prepare_plugin import build_upload_plugin

    return build_upload_plugin(root)


def set_startup(enable, root=ROOT, shortcut_path=None):
    root = Path(root)
    startup = (
        Path(shortcut_path)
        if shortcut_path is not None
        else Path(os.environ["APPDATA"]) / "Microsoft/Windows/Start Menu/Programs/Startup/OutlookMCPBridge.lnk"
    )
    if not enable:
        startup.unlink(missing_ok=True)
        return "Windows startup auto-start disabled."
    from create_unicode_shortcut import create_shortcut

    exe = root / "MailSyncHost.exe"
    if exe.is_file() or FROZEN:
        create_shortcut(startup, exe, root, arguments="--daemon")
    else:
        pythonw = Path(sys.executable).with_name("pythonw.exe")
        launcher = pythonw if pythonw.is_file() else Path(sys.executable)
        script = Path(__file__).resolve()
        create_shortcut(startup, launcher, root, arguments=f'"{script}" --daemon')
    return "Auto-start enabled for the current Windows user sign-in."


def self_check(root=ROOT):
    import platform

    root = Path(root)
    outlook_dir = resolve_outlook_dir(root)
    required = [
        outlook_dir / "export_graph.ps1",
        outlook_dir / "watch_graph.ps1",
        outlook_dir / "auth_setup.ps1",
        root / "claude_plugin/template/.claude-plugin/plugin.json",
    ]
    missing = [str(path.relative_to(root)) for path in required if not path.is_file()]
    has_mcp = (root / "mcp_server/server.py").is_file() or (
        root / "claude_plugin/template/runtime/OutlookArchiveMCP.exe"
    ).is_file()
    if not has_mcp:
        missing.append("mcp_server/server.py")
    result = {
        "checked_at_utc": now(),
        "platform": platform.platform(),
        "architecture": platform.machine(),
        "missing": missing,
    }
    if not missing:
        try:
            pwsh = resolve_powershell(root)
            module_psd1 = outlook_dir / "modules/Microsoft.Graph.Authentication/2.41.2/Microsoft.Graph.Authentication.psd1"
            cmd = [
                pwsh,
                "-NoLogo",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(root / "host/check_runtime.ps1"),
            ]
            if module_psd1.is_file():
                cmd += ["-ModulePath", str(module_psd1)]
            check = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=HIDDEN,
                timeout=60,
            )
            result.update(
                powershell_path=pwsh,
                powershell_ok=check.returncode == 0,
                powershell_output=(check.stdout + check.stderr).strip()[-2000:],
            )
        except Exception as exc:
            result.update(powershell_ok=False, powershell_output=str(exc))
    result["ok"] = not missing and result.get("powershell_ok", False)
    atomic_json(root / "state/self-check.json", result)
    return result


def gui(root=ROOT, close_after_ms=None):
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = Path(root)
    outlook_dir = resolve_outlook_dir(root)
    window = tk.Tk()
    if close_after_ms is not None:
        window.withdraw()
    window.title("Outlook MCP Bridge - Sync Control Panel")
    window.geometry("840x640")
    window.minsize(740, 520)
    frame = ttk.Frame(window, padding=18)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text="Outlook Local Mail Sync & MCP Host", font=("Segoe UI", 18, "bold")).pack(anchor="w")
    ttk.Label(
        frame,
        text="First-time setup: Sign In to Outlook -> Start Background Sync -> Enable Auto-Start",
    ).pack(anchor="w", pady=(10, 12))
    note = tk.StringVar(value="Closing this window leaves background sync running. Use 'Stop Background Sync' to shut it down.")
    ttk.Label(frame, textvariable=note, wraplength=790).pack(anchor="w", pady=5)
    buttons = ttk.Frame(frame)
    buttons.pack(fill="x", pady=8)
    details = tk.Text(frame, height=15, wrap="word", font=("Segoe UI", 10))
    details.pack(fill="both", expand=True, pady=8)
    bottom = ttk.Frame(frame)
    bottom.pack(fill="x")

    def action(func):
        try:
            result = func()
            if result is not None:
                note.set(str(result))
        except Exception as exc:
            messagebox.showerror("Action Failed", str(exc), parent=window)

    def login():
        pwsh = resolve_powershell(root)
        dialog = tk.Toplevel(window)
        dialog.title("Outlook Read-Only Sign-In")
        dialog.geometry("790x430")
        ttk.Label(
            dialog,
            text="If verification is required, a Microsoft device code will appear below. "
            "After completing sign-in once, tokens are stored in Microsoft's encrypted Windows SDK cache.",
            wraplength=760,
        ).pack(anchor="w", padx=12, pady=12)
        code_value = tk.StringVar(value="Checking saved sign-in...")
        ttk.Entry(dialog, textvariable=code_value, font=("Consolas", 17), state="readonly").pack(fill="x", padx=12)

        def open_login():
            import webbrowser

            for env in ("ProgramFiles(x86)", "ProgramFiles"):
                edge = Path(os.environ.get(env, "C:/Program Files")) / "Microsoft/Edge/Application/msedge.exe"
                if edge.is_file():
                    subprocess.Popen([str(edge), "https://microsoft.com/devicelogin"])
                    return
            webbrowser.open("https://microsoft.com/devicelogin")

        ttk.Button(dialog, text="Open Microsoft Sign-In Page", command=open_login).pack(anchor="w", padx=12, pady=8)
        text = tk.Text(dialog, height=12, wrap="word")
        text.pack(fill="both", expand=True, padx=12, pady=8)
        proc = subprocess.Popen(
            [
                pwsh,
                "-NoLogo",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(outlook_dir / "auth_setup.ps1"),
            ],
            cwd=root,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            encoding="utf-8",
            errors="replace",
            creationflags=HIDDEN,
        )
        events = queue.Queue()

        def incoming():
            for line in proc.stdout:
                events.put(line)
            events.put(None)

        threading.Thread(target=incoming, daemon=True).start()

        def poll():
            while not events.empty():
                line = events.get()
                if line is None:
                    proc.wait()
                    if proc.returncode == 0:
                        code_value.set("Sign-in saved - ready to start background sync")
                        note.set("Outlook sign-in verified and saved. Click 'Start Background Sync' to continue.")
                    else:
                        code_value.set("Sign-in did not complete - inspect output below")
                    return
                text.insert("end", line)
                text.see("end")
                match = re.search(r"\bcode\s+([A-Z0-9]{8,12})\b", line, re.I)
                if match:
                    code_value.set(match.group(1))
            if dialog.winfo_exists():
                dialog.after(200, poll)

        def close():
            if proc.poll() is None:
                proc.terminate()
            dialog.destroy()

        dialog.protocol("WM_DELETE_WINDOW", close)
        dialog.after(100, poll)

    def plugin():
        destination = make_plugin(root)
        return f"Generated Claude plugin package: {destination['zip']}."

    specs = [
        ("Sign In to Outlook", login),
        ("Start Background Sync", lambda: start_daemon(root)),
        ("Stop Background Sync", lambda: request_stop(root)),
        ("Enable Auto-Start", lambda: set_startup(True, root)),
        ("Disable Auto-Start", lambda: set_startup(False, root)),
        ("Build Claude Plugin", plugin),
    ]
    for index, (label, func) in enumerate(specs):
        ttk.Button(buttons, text=label, command=lambda f=func: action(f)).grid(
            row=index // 3, column=index % 3, sticky="ew", padx=3, pady=4
        )
    for col in range(3):
        buttons.columnconfigure(col, weight=1)
    ttk.Button(bottom, text="Open Archive Folder", command=lambda: os.startfile(str(root / "MailArchive"))).pack(
        side="left", padx=3
    )
    ttk.Button(bottom, text="Open Logs", command=lambda: os.startfile(str(root / "logs"))).pack(side="left", padx=3)
    ttk.Button(
        bottom,
        text="Check Environment",
        command=lambda: action(
            lambda: "Environment check passed." if self_check(root)["ok"] else "Environment check failed; see state/self-check.json."
        ),
    ).pack(side="left", padx=3)

    labels = {
        "running": "Running",
        "retry_wait": "Disconnected or exited; waiting to retry",
        "needs_login": "Sign-in required (paused cleanly; no device-code loop)",
        "waiting": "Waiting to start",
        "stopped": "Stopped",
    }

    def refresh():
        status = read_json(root / "state/host-status.json")
        lines = [
            f"Background host: {'Running' if daemon_running(root) else 'Not running'}",
            f"Archive location: {root / 'MailArchive'}",
            "",
        ]
        for name, worker in status.get("workers", {}).items():
            lines.append(f"{name} worker: {labels.get(worker.get('state'), worker.get('state'))}")
        live = read_json(root / "MailArchive/last-live-run.json")
        full = read_json(root / "MailArchive/last-run.json")
        lines += [
            "",
            f"Latest live sync (UTC): {live.get('finished_at', 'No record yet')}",
            f"Historical export status: {full.get('status', 'No record yet')}",
            "",
            "New messages are polled approximately every 30 seconds (read-only).",
            "For local Claude Desktop/Cowork/Code access, click 'Build Claude Plugin' and upload the generated ZIP.",
            "For remote personal AI agents, run bridge/start_remote_mcp.ps1 to expose the read-only MCP endpoint.",
        ]
        content = "\n".join(lines)
        if details.get("1.0", "end-1c") != content:
            details.configure(state="normal")
            details.delete("1.0", "end")
            details.insert("1.0", content)
            details.configure(state="disabled")
        window.after(2000, refresh)

    (root / "logs").mkdir(exist_ok=True)
    refresh()
    if close_after_ms is not None:
        window.after(close_after_ms, window.destroy)
    window.mainloop()


def main():
    parser = argparse.ArgumentParser(description="Outlook MCP Bridge sync host controller")
    parser.add_argument("--daemon", action="store_true")
    parser.add_argument("--start", action="store_true")
    parser.add_argument("--stop", action="store_true")
    parser.add_argument("--self-check", action="store_true")
    parser.add_argument("--gui-check", action="store_true")
    parser.add_argument("--make-plugin", action="store_true")
    parser.add_argument("--install-startup", action="store_true")
    parser.add_argument("--remove-startup", action="store_true")
    parser.add_argument("--test-startup-shortcut", type=Path)
    args = parser.parse_args()
    if args.daemon:
        try:
            run_daemon()
        except RuntimeError:
            return 0
    elif args.start:
        start_daemon()
    elif args.stop:
        request_stop()
    elif args.self_check:
        return 0 if self_check()["ok"] else 1
    elif args.gui_check:
        gui(close_after_ms=250)
    elif args.make_plugin:
        make_plugin()
    elif args.test_startup_shortcut:
        set_startup(True, shortcut_path=args.test_startup_shortcut)
    elif args.install_startup:
        set_startup(True)
    elif args.remove_startup:
        set_startup(False)
    else:
        gui()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
