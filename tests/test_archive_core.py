"""Offline unit tests for outlook/archive_core.py."""
from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "outlook"))

from archive_core import Archive, html_to_text


class ArchiveCoreTests(unittest.TestCase):
    def test_html_to_text_strips_scripts_and_styles(self):
        html = (
            "<html><head><style>.a{color:red}</style><script>alert(1)</script></head>"
            "<body><h1>Homework 3</h1><p>Due Friday at 11:59 PM.</p></body></html>"
        )
        text = html_to_text(html)
        self.assertIn("Homework 3", text)
        self.assertIn("Due Friday at 11:59 PM.", text)
        self.assertNotIn("alert", text)
        self.assertNotIn("color:red", text)

    def test_ingest_search_finalize_and_rebuild_index(self):
        with tempfile.TemporaryDirectory(prefix="outlook-archive-core-") as tmp:
            root = Path(tmp)
            account = {"id": "acc-1", "email": "student@university.edu", "displayName": "Alex Student"}
            folder = {"id": "fld-inbox", "displayName": "Inbox", "path": "Inbox"}
            message = {
                "id": "msg-001",
                "changeKey": "ck-1",
                "subject": "CS 3114 Assignment 2 Deadline Extended",
                "internetMessageId": "<msg-001@university.edu>",
                "receivedDateTime": "2026-10-15T14:30:00Z",
                "sentDateTime": "2026-10-15T14:29:50Z",
                "from": {"emailAddress": {"name": "Prof. Rivera", "address": "rivera@university.edu"}},
                "toRecipients": [{"emailAddress": {"name": "Alex Student", "address": "student@university.edu"}}],
                "body": {"contentType": "html", "content": "<p>Assignment 2 is now due Monday at 5 PM.</p>"},
                "isRead": False,
                "hasAttachments": True,
            }
            attachments = [
                {"id": "att-1", "name": "rubric.txt", "contentType": "text/plain", "content": b"Criteria: 100 pts"},
                {"id": "att-2", "name": "slides.pdf", "contentType": "application/pdf", "content": b"%PDF-1.4\x00binary"},
            ]
            with Archive(root) as archive:
                res = archive.ingest_message(
                    account,
                    folder,
                    message,
                    mime_bytes=b"Subject: CS 3114 Assignment 2 Deadline Extended\r\n\r\nBody",
                    attachments=attachments,
                )
                self.assertEqual(res["status"], "created")
                self.assertTrue(res["mime_complete"])
                self.assertTrue(res["original_complete"])
                self.assertTrue(res["attachments_complete"])
                self.assertTrue(
                    archive.has_message(account, "msg-001", "ck-1", require_mime=True, require_original=True)
                )

                hits = archive.search("Deadline Extended")
                self.assertEqual(len(hits), 1)
                self.assertEqual(hits[0]["id"], "msg-001")

                manifest = archive.finalize(account, [folder], status="complete")
                self.assertEqual(manifest["status"], "complete")
                self.assertEqual(manifest["archived_message_count"], 1)
                account_dir = Path(manifest["account_path"])
                self.assertTrue((account_dir / "manifest.json").is_file())
                self.assertTrue((account_dir / "index.jsonl").is_file())
                self.assertTrue((account_dir / "timeline.md").is_file())
                self.assertTrue((account_dir / "folders.md").is_file())
                self.assertTrue((account_dir / "README_AI.md").is_file())

            # Remove SQLite database and verify rebuild_index reconstructs it purely from message.json
            for db_file in root.glob("search.sqlite3*"):
                db_file.unlink()
            with Archive(root) as archive:
                rebuilt = archive.rebuild_index()
                self.assertEqual(rebuilt["indexed"], 1)
                self.assertEqual(rebuilt["errors"], [])
                hits = archive.search("Assignment 2")
                self.assertEqual(len(hits), 1)
                saved_json = json.loads((Path(res["path"]) / "message.json").read_text(encoding="utf-8"))
                self.assertEqual(saved_json["account_key"], "student@university.edu")


if __name__ == "__main__":
    unittest.main(verbosity=2)
