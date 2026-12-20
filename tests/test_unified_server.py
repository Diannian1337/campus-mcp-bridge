"""Offline tests for the unified Claude + ChatGPT MCP server (mcp_server/unified_server.py)."""
from __future__ import annotations

import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "outlook"))
sys.path.insert(0, str(REPO_ROOT / "mcp_server"))

from archive_core import Archive
from canvas_feed import CanvasFeed
from unified_server import UnifiedCampusMCPServer

SAMPLE_ICS = """BEGIN:VCALENDAR
VERSION:2.0
X-WR-CALNAME:Student Calendar
BEGIN:VEVENT
DTSTART;VALUE=DATE:20261114
UID:event-assignment-55501
SUMMARY:Lab 5 Report [CS_3114_10001_202609]
DESCRIPTION:Submit PDF report on graph traversal benchmarks.
URL:https://canvas.university.edu/calendar?include_contexts=course_10001#assignment_55501
END:VEVENT
END:VCALENDAR
"""


class UnifiedServerTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="campus-unified-mcp-")
        self.root = Path(self._tmp.name)
        self.archive_dir = self.root / "MailArchive"
        account = {"id": "acc-1", "email": "student@university.edu", "displayName": "Campus Student"}
        folder = {"id": "inbox", "displayName": "Inbox", "path": "Inbox"}
        with Archive(self.archive_dir) as archive:
            archive.ingest_message(
                account,
                folder,
                {
                    "id": "mail-42",
                    "changeKey": "ck-1",
                    "subject": "CS 3114 Lab 5 Clarification",
                    "receivedDateTime": "2026-11-10T15:00:00Z",
                    "from": {"emailAddress": {"name": "Prof. Rivera", "address": "rivera@university.edu"}},
                    "toRecipients": [{"emailAddress": {"name": "Campus Student", "address": "student@university.edu"}}],
                    "body": {"contentType": "text", "content": "Graph traversal benchmarks can use Python or C++."},
                    "isRead": False,
                    "hasAttachments": False,
                },
                mime_bytes=b"Subject: CS 3114 Lab 5 Clarification\r\n\r\nGraph traversal benchmarks.",
                attachments=[],
            )
            archive.finalize(account, [folder], status="complete", scope="All folders")
        self.canvas = CanvasFeed(
            feed_url="https://canvas.university.edu/feeds/calendars/user_test.ics",
            timezone_name="UTC",
            fetcher=lambda _: SAMPLE_ICS,
            cache_dir=self.root / "cache",
        )
        self.server = UnifiedCampusMCPServer(
            archive_dir=self.archive_dir,
            canvas_feed=self.canvas,
            mode="unified",
        )

    def tearDown(self):
        self._tmp.cleanup()

    def _init(self):
        resp = self.server.handle(
            {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18"}}
        )
        self.assertEqual(resp["result"]["serverInfo"]["name"], "campus-mcp-bridge")
        self.assertIsNone(self.server.handle({"jsonrpc": "2.0", "method": "notifications/initialized", "params": {}}))

    def _call(self, req_id, name, arguments=None):
        resp = self.server.handle(
            {"jsonrpc": "2.0", "id": req_id, "method": "tools/call", "params": {"name": name, "arguments": arguments or {}}}
        )
        return resp["result"]["isError"], resp["result"]["content"][0]["text"]

    def test_claude_and_chatgpt_capabilities_and_annotations(self):
        self._init()
        listed = self.server.handle({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        tools = listed["result"]["tools"]
        names = [t["name"] for t in tools]
        for expected in (
            "archive_status",
            "search_mail",
            "read_mail",
            "list_attachments",
            "read_attachment",
            "upcoming_deadlines",
            "search_events",
            "get_event",
            "list_courses",
            "search",
            "fetch",
        ):
            self.assertIn(expected, names)
        for t in tools:
            self.assertTrue(t["annotations"]["readOnlyHint"])
            self.assertFalse(t["annotations"]["destructiveHint"])
        # Optional MCP probe methods return empty lists cleanly rather than -32601
        self.assertEqual(
            self.server.handle({"jsonrpc": "2.0", "id": 3, "method": "resources/list", "params": {}})["result"],
            {"resources": []},
        )
        self.assertEqual(
            self.server.handle({"jsonrpc": "2.0", "id": 4, "method": "prompts/list", "params": {}})["result"],
            {"prompts": []},
        )

    def test_unified_search_and_fetch_across_outlook_and_canvas(self):
        self._init()
        with patch.dict(os.environ, {"CANVAS_CAL_NOW": "2026-11-11T12:00:00Z"}):
            err, raw = self._call(10, "search", {"query": "benchmarks"})
            self.assertFalse(err)
            payload = json.loads(raw)
            ids = [item["id"] for item in payload["results"]]
            self.assertIn("mail:student@university.edu|mail-42", ids)
            self.assertIn("canvas:event-assignment-55501", ids)

            err, raw_mail = self._call(11, "fetch", {"id": "mail:student@university.edu|mail-42"})
            self.assertFalse(err)
            fetched_mail = json.loads(raw_mail)
            self.assertIn("Python or C++", fetched_mail["text"])
            self.assertEqual(fetched_mail["metadata"]["source"], "outlook_mail")

            err, raw_canvas = self._call(12, "fetch", {"id": "canvas:event-assignment-55501"})
            self.assertFalse(err)
            fetched_canvas = json.loads(raw_canvas)
            self.assertIn("Lab 5 Report", fetched_canvas["title"])
            self.assertEqual(fetched_canvas["metadata"]["source"], "canvas_calendar")

            err, upcoming = self._call(13, "upcoming_deadlines", {"days": 7})
            self.assertFalse(err)
            self.assertIn("Lab 5 Report", upcoming)


if __name__ == "__main__":
    unittest.main(verbosity=2)
