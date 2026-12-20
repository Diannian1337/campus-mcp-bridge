"""Read-only discovery and monitoring of this exporter's local PowerShell jobs.

Cancellation creates the exporter's documented cancel.flag; it never kills a
process or requests authentication. No process command lines or tokens are read.
"""
from __future__ import annotations

import ctypes
from ctypes import wintypes
import json
import ntpath
import os
from pathlib import Path
import time

SOURCES = ("graph", "watch", "com")
ALLOWED_IMAGES = {"pwsh.exe", "powershell.exe"}
FILETIME_EPOCH = 11644473600


def query_windows_process(pid):
    """Return only executable image, creation timestamp, and liveness."""
    if os.name != "nt":
        return None
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel.OpenProcess.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = [wintypes.HANDLE]
    kernel.CloseHandle.restype = wintypes.BOOL
    kernel.QueryFullProcessImageNameW.argtypes = [
        wintypes.HANDLE,
        wintypes.DWORD,
        wintypes.LPWSTR,
        ctypes.POINTER(wintypes.DWORD),
    ]
    kernel.QueryFullProcessImageNameW.restype = wintypes.BOOL
    kernel.GetProcessTimes.argtypes = [wintypes.HANDLE, *([ctypes.POINTER(wintypes.FILETIME)] * 4)]
    kernel.GetProcessTimes.restype = wintypes.BOOL
    kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    kernel.WaitForSingleObject.restype = wintypes.DWORD
    handle = kernel.OpenProcess(0x1000 | 0x100000, False, int(pid))  # query limited + synchronize
    if not handle:
        return None
    try:
        size = wintypes.DWORD(32768)
        image = ctypes.create_unicode_buffer(size.value)
        if not kernel.QueryFullProcessImageNameW(handle, 0, image, ctypes.byref(size)):
            return None
        created, exited, kernel_time, user_time = (wintypes.FILETIME() for _ in range(4))
        if not kernel.GetProcessTimes(
            handle,
            ctypes.byref(created),
            ctypes.byref(exited),
            ctypes.byref(kernel_time),
            ctypes.byref(user_time),
        ):
            return None
        ticks = (created.dwHighDateTime << 32) | created.dwLowDateTime
        return {
            "image": image.value,
            "created_at": ticks / 10_000_000 - FILETIME_EPOCH,
            "running": kernel.WaitForSingleObject(handle, 0) == 258,
        }
    finally:
        kernel.CloseHandle(handle)


def _verified_process(pid, pid_mtime, process_query):
    try:
        process = process_query(pid)
        if not process or not process.get("running"):
            return None
        if ntpath.basename(str(process.get("image", ""))).lower() not in ALLOWED_IMAGES:
            return None
        if abs(float(process["created_at"]) - float(pid_mtime)) > 10:
            return None
        return process
    except (OSError, ValueError, TypeError, KeyError):
        return None


def find_active_job(data_dir, *, process_query=None):
    """Find a running exporter with a matching image and non-recycled PID."""
    root = Path(data_dir).resolve()
    query = process_query or query_windows_process
    candidates = []
    for source in SOURCES:
        spool = root / "_spool" / source
        try:
            if spool.resolve() != spool or not spool.is_dir():
                continue
            pid_file = spool / "process.pid"
            if pid_file.resolve().parent != spool:
                continue
            raw = pid_file.read_text(encoding="ascii").strip()
            if not raw.isdecimal() or not 0 < int(raw) <= 0xFFFFFFFF:
                continue
            mtime = pid_file.stat().st_mtime
            process = _verified_process(int(raw), mtime, query)
            log_path = spool / "console.log"
            if not process or log_path.resolve().parent != spool:
                continue
            candidates.append(
                {
                    "pid": int(raw),
                    "spool": str(spool),
                    "source": source,
                    "log_path": str(log_path),
                    "created_at": float(process["created_at"]),
                }
            )
        except (OSError, UnicodeError):
            continue
    return max(candidates, key=lambda job: job["created_at"]) if candidates else None


def _read_report(root, name):
    path = root / name
    try:
        if path.resolve().parent != root:
            return None
        value = json.loads(path.read_text(encoding="utf-8-sig"))
        return value if isinstance(value, dict) else None
    except (OSError, ValueError, UnicodeError):
        return None


def monitor_active_job(
    job,
    data_dir,
    *,
    log=print,
    on_event=None,
    cancel=None,
    poll_seconds=0.4,
    process_query=None,
):
    """Tail an existing job, forward events, and request cooperative stop.

    on_event receives parsed dict events. After process exit, the returned dict
    includes baseline_report and live_report from their distinct report files.
    Inject process_query(pid) -> {image, created_at, running} for offline tests.
    """
    root = Path(data_dir).resolve()
    source = job.get("source")
    if source not in SOURCES:
        raise ValueError("Unknown exporter source")
    spool = root / "_spool" / source
    if Path(job["spool"]).resolve() != spool or spool.resolve() != spool:
        raise ValueError("Exporter spool is outside the selected archive")
    log_path = Path(job["log_path"])
    if log_path.resolve() != spool / "console.log":
        raise ValueError("Exporter log is outside its spool")
    pid = int(job["pid"])
    created_at = float(job["created_at"])
    query = process_query or query_windows_process
    active_spool = spool
    watch_spool = root / "_spool" / "watch"
    offset, partial, identity = 0, b"", None
    cancellation_targets = set()
    verified_running = False

    def request_cancel():
        if verified_running and cancel and cancel.is_set() and active_spool not in cancellation_targets:
            if active_spool.resolve() != active_spool:
                raise ValueError("Cancellation path is not an archive spool")
            active_spool.mkdir(parents=True, exist_ok=True)
            (active_spool / "cancel.flag").touch()
            cancellation_targets.add(active_spool)
            log("Stop requested for the active mail sync task; waiting for it to flush and exit.")

    def receive(raw):
        nonlocal active_spool
        text = raw.decode("utf-8-sig", errors="replace").strip()
        if not text:
            return
        try:
            event = json.loads(text)
        except ValueError:
            log(text[:1200])
            return
        if not isinstance(event, dict):
            return
        kind = event.get("type")
        details = event.get("details") or {}
        if not isinstance(details, dict):
            details = {}
        if kind in {"watch_started", "sync"}:
            proposed = Path(details.get("spool") or str(active_spool)).resolve()
            if proposed != watch_spool or watch_spool.resolve() != watch_spool:
                log("Ignoring sync event referencing an unexpected archive directory.")
                return
            active_spool = watch_spool
        elif kind == "baseline_complete" and source == "graph":
            if Path(details.get("spool") or str(spool)).resolve() != spool:
                log("Ignoring archive event referencing an unexpected directory.")
                return
        log(str(event.get("text") or event.get("message") or kind or "Task progress")[:1200])
        request_cancel()  # Also forward a pending stop after a phase transition.
        if on_event:
            on_event(event)

    def drain():
        nonlocal offset, partial, identity
        try:
            if log_path.resolve() != spool / "console.log":
                raise ValueError("Exporter log path changed outside its spool")
            stat = log_path.stat()
            current_identity = (stat.st_dev, stat.st_ino)
            if identity != current_identity or stat.st_size < offset:
                offset, partial, identity = 0, b"", current_identity
            with log_path.open("rb") as incoming:
                incoming.seek(offset)
                new = incoming.read()
                offset = incoming.tell()
            lines = (partial + new).split(b"\n")
            partial = lines.pop()
            for line in lines:
                receive(line)
        except FileNotFoundError:
            pass

    while True:
        current = _verified_process(pid, created_at, query)
        # Discovery permits a 10-second PID-file write delay. Once attached,
        # the creation timestamp must stay identical, even for rapid PID reuse.
        if current and abs(float(current["created_at"]) - created_at) > 0.001:
            current = None
        verified_running = bool(current)
        drain()
        if not current:
            if partial:
                receive(partial)
            break
        request_cancel()
        time.sleep(max(0.05, float(poll_seconds)))
    baseline = _read_report(root, "last-run.json")
    live = _read_report(root, "last-live-run.json")
    return {
        "status": (baseline or live or {}).get("status", "finished"),
        "baseline_report": baseline,
        "live_report": live,
        "cancel_requested": bool(cancellation_targets),
        "pid": pid,
        "active_spool": str(active_spool),
    }
