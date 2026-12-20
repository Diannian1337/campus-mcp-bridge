"""Offline unit tests for outlook/app.py (exit codes, log rotation, and spool ingestion)."""
from __future__ import annotations

import importlib.util
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
import unittest

REPO_ROOT = Path(__file__).resolve().parent.parent
OUTLOOK_DIR = REPO_ROOT / "outlook"
sys.path.insert(0, str(OUTLOOK_DIR))
spec = importlib.util.spec_from_file_location("outlook_app", OUTLOOK_DIR / "app.py")
app = importlib.util.module_from_spec(spec)
spec.loader.exec_module(app)


def _find_powershell():
    return shutil.which("pwsh") or shutil.which("powershell")


@unittest.skipUnless(os.name == "nt", "Windows Outlook exporter tests require Windows")
class OutlookAppTests(unittest.TestCase):
    def _fake_export(self, exitcode):
        ps_exe = _find_powershell()
        if not ps_exe:
            self.skipTest("No PowerShell executable available")
        with tempfile.TemporaryDirectory(prefix="outlook-app-test-") as temp:
            root = Path(temp)
            script = root / "export_graph.ps1"
            script.write_text(
                """param([string]$SpoolRoot,[switch]$RequireSilent)
$ErrorActionPreference='Stop'
New-Item -ItemType Directory -Force $SpoolRoot | Out-Null
$status = if (EXIT_CODE -eq 3) {'authentication_required'} else {'temporary_network_failure'}
@{status=$status;accounts=@();folders=@();errors=@();source='fixture'} | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $SpoolRoot 'manifest.json') -Encoding utf8
1..30 | ForEach-Object { @{type='fixture';text=('fixture ' + $_ + ' xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx')} | ConvertTo-Json -Compress }
exit EXIT_CODE
""".replace("EXIT_CODE", str(exitcode)),
                encoding="utf-8",
            )
            original_dir = app.APP_DIR
            original_host = app.powershell_host
            original_module = app.ensure_graph_module
            original_rotator = app.RotatingFileHandler
            app.APP_DIR = root
            app.powershell_host = lambda: ps_exe
            app.ensure_graph_module = lambda *_: None

            def rotate(path, **kwargs):
                kwargs["maxBytes"] = 200
                return original_rotator(path, **kwargs)

            app.RotatingFileHandler = rotate
            try:
                logs = []
                report = app.run_export("graph", root / "archive", logs.append, require_silent=True)
                self.assertEqual(report["worker_exit_code"], exitcode)
                self.assertEqual(sum(x.startswith("fixture ") for x in logs), 30)
                self.assertTrue((root / "archive/_spool/graph/console.log.1").exists())
                self.assertLess((root / "archive/_spool/graph/console.log").stat().st_size, 400)
            finally:
                app.APP_DIR = original_dir
                app.powershell_host = original_host
                app.ensure_graph_module = original_module
                app.RotatingFileHandler = original_rotator

    def test_auth_exit_preserved_and_log_rotation(self):
        self._fake_export(3)

    def test_network_exit_preserved_and_log_rotation(self):
        self._fake_export(75)

    def test_default_data_relative_to_repo_root(self):
        self.assertEqual(app.DEFAULT_DATA, (REPO_ROOT / "MailArchive").resolve())

    def test_ingest_spool_normalizes_record(self):
        with tempfile.TemporaryDirectory(prefix="outlook-ingest-spool-") as temp:
            root = Path(temp)
            spool = root / "_spool" / "graph"
            msg_key = "a" * 64
            msg_dir = spool / "messages" / msg_key
            msg_dir.mkdir(parents=True)
            mime_file = msg_dir / "message.eml"
            mime_file.write_bytes(b"Subject: Welcome\r\n\r\nHello student")
            record = {
                "account": {"id": "acc-1", "email": "student@university.edu", "displayName": "Student"},
                "folder": {"id": "inbox", "displayName": "Inbox", "path": "Inbox"},
                "message": {
                    "id": "msg-spool-1",
                    "changeKey": "ck-1",
                    "subject": "Welcome",
                    "receivedDateTime": "2026-10-01T12:00:00Z",
                    "from": {"emailAddress": {"name": "Dean", "address": "dean@university.edu"}},
                    "body": {"contentType": "text", "content": "Hello student"},
                },
                "mime_path": str(mime_file),
                "original_path": None,
                "attachment_files": [],
                "errors": [],
            }
            (msg_dir / "record.json").write_text(json.dumps(record), encoding="utf-8")
            (spool / "manifest.json").write_text(
                json.dumps(
                    {
                        "status": "complete",
                        "source": "Microsoft Graph",
                        "accounts": [record["account"]],
                        "folders": [record["folder"]],
                        "errors": [],
                        "record_keys": [msg_key],
                        "counts": {"exported": 1},
                    }
                ),
                encoding="utf-8",
            )
            report = app.ingest_spool(spool, root, log=lambda *_: None)
            self.assertEqual(report["status"], "complete")
            self.assertEqual(report["messages_indexed_this_run"], 1)
            self.assertTrue((root / "last-run.json").is_file())
            self.assertTrue((root / "search.sqlite3").is_file())


if __name__ == "__main__":
    unittest.main(verbosity=2)
