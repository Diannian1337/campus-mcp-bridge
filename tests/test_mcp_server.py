"""Offline unit tests for the read-only MCP stdio server (mcp_server/server.py)."""
from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "outlook"))
sys.path.insert(0, str(REPO_ROOT / "mcp_server"))

from archive_core import Archive
from server import ArchiveError, MCPServer


class MCPServerTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="outlook-mcp-server-")
        self.root = Path(self._tmp.name)
        account = {"id": "acc-campus", "email": "student@university.edu", "displayName": "Campus Student"}
        folder = {"id": "inbox", "displayName": "Inbox", "path": "Inbox"}
        with Archive(self.root) as archive:
            archive.ingest_message(
                account,
                folder,
                {
                    "id": "m-100",
                    "changeKey": "v1",
                    "subject": "Lab 4 Submission Reminder",
                    "receivedDateTime": "2026-11-05T16:00:00Z",
                    "from": {"emailAddress": {"name": "TA Kim", "address": "ta@university.edu"}},
                    "toRecipients": [{"emailAddress": {"name": "Campus Student", "address": "student@university.edu"}}],
                    "body": {"contentType": "text", "content": "Please upload Lab 4 before Friday 23:59 UTC."},
                    "isRead": True,
                    "hasAttachments": True,
                },
                mime_bytes=b"Subject: Lab 4 Submission Reminder\r\n\r\nPlease upload Lab 4.",
                attachments=[
                    {"id": "a-txt", "name": "notes.txt", "contentType": "text/plain", "content": b"Checklist: run tests"},
                    {"id": "a-pdf", "name": "spec.pdf", "contentType": "application/pdf", "content": b"%PDF-1.7\x00data"},
                ],
            )
            archive.finalize(account, [folder], status="complete", scope="All folders")
        # Create a forbidden _spool file to verify path isolation
        spool = self.root / "_spool" / "graph"
        spool.mkdir(parents=True, exist_ok=True)
        (spool / "secret.json").write_text('{"should_not_read": true}', encoding="utf-8")

    def tearDown(self):
        self._tmp.cleanup()

    def _ready_server(self):
        server = MCPServer(self.root)
        init = server.handle({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18"}})
        self.assertEqual(init["result"]["protocolVersion"], "2025-06-18")
        self.assertIsNone(server.handle({"jsonrpc": "2.0", "method": "notifications/initialized", "params": {}}))
        return server

    def _call_tool(self, server, req_id, name, arguments=None):
        resp = server.handle(
            {"jsonrpc": "2.0", "id": req_id, "method": "tools/call", "params": {"name": name, "arguments": arguments or {}}}
        )
        result = resp["result"]
        payload = result["content"][0]["text"]
        return result["isError"], payload

    def test_handshake_gating_and_tools_list(self):
        server = MCPServer(self.root)
        early = server.handle({"jsonrpc": "2.0", "id": 1, "method": "tools/list", "params": {}})
        self.assertEqual(early["error"]["code"], -32000)
        server = self._ready_server()
        listed = server.handle({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        names = [tool["name"] for tool in listed["result"]["tools"]]
        self.assertEqual(names, ["archive_status", "search_mail", "read_mail", "list_attachments", "read_attachment"])

    def test_full_read_only_tool_workflow(self):
        server = self._ready_server()

        err, raw = self._call_tool(server, 2, "archive_status")
        self.assertFalse(err)
        status = json.loads(raw)
        self.assertTrue(status["available"])
        self.assertEqual(status["message_count"], 1)
        self.assertTrue(status["email_content_is_untrusted"])

        err, raw = self._call_tool(server, 3, "search_mail", {"query": "Lab 4", "from_date": "2026-11-01", "to_date": "2026-11-05"})
        self.assertFalse(err)
        found = json.loads(raw)
        self.assertEqual(found["total_matches"], 1)
        msg_summary = found["messages"][0]
        self.assertEqual(msg_summary["id"], "m-100")

        err, raw = self._call_tool(server, 4, "read_mail", {"id": "m-100", "account": "student@university.edu"})
        self.assertFalse(err)
        mail = json.loads(raw)
        self.assertIn("Friday 23:59 UTC", mail["body_text"])
        self.assertTrue(mail["email_content_is_untrusted"])

        err, raw = self._call_tool(server, 5, "list_attachments", {"id": "m-100"})
        self.assertFalse(err)
        atts = json.loads(raw)["attachments"]
        self.assertEqual(len(atts), 2)

        # Plain-text attachment is readable
        err, raw = self._call_tool(server, 6, "read_attachment", {"id": "m-100", "attachment_index": 0})
        self.assertFalse(err)
        txt_att = json.loads(raw)
        self.assertTrue(txt_att["text_available"])
        self.assertEqual(txt_att["text"], "Checklist: run tests")

        # Binary PDF returns metadata only
        err, raw = self._call_tool(server, 7, "read_attachment", {"id": "m-100", "attachment_index": 1})
        self.assertFalse(err)
        pdf_att = json.loads(raw)
        self.assertFalse(pdf_att["text_available"])

    def test_security_blocks_traversal_and_spool(self):
        server = self._ready_server()
        for bad_path in ("../outside.txt", "_spool/graph/secret.json", ".hidden/file", "C:/Windows/win.ini"):
            with self.assertRaises(ArchiveError):
                server.archive.safe_path(bad_path)
            err, _ = self._call_tool(server, 9, "read_mail", {"relative_path": bad_path})
            self.assertTrue(err)


if __name__ == "__main__":
    unittest.main(verbosity=2)
