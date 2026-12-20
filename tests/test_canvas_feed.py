"""Offline unit tests for mcp_server/canvas_feed.py."""
from __future__ import annotations

import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "mcp_server"))

from canvas_feed import CanvasFeed, CanvasFeedError, best_link, friendly_course, parse_ics

SAMPLE_ICS = """BEGIN:VCALENDAR
VERSION:2.0
X-WR-CALNAME:Alex Student Calendar
BEGIN:VEVENT
DTSTART;VALUE=DATE:20261110
UID:event-assignment-2831782
SUMMARY:Homework 4: Graph Algorithms [CS_3114_12345_202609]
DESCRIPTION:Implement Dijkstra's algorithm\\nand submit via Canvas.
URL:https://canvas.university.edu/calendar?include_contexts=course_99123#assignment_2831782
END:VEVENT
BEGIN:VEVENT
DTSTART:20261112T180000Z
DTEND:20261112T193000Z
UID:event-calendar-event-44100
SUMMARY:Midterm Review Session [MATH-201-Fall2026]
LOCATION:Science Hall 100
X-ALT-DESC;FMTTYPE=text/html:<p>Bring <b>practice</b> exam.</p><script>bad()</script>
URL:https://canvas.university.edu/calendar?include_contexts=course_88210#calendar_event_44100
END:VEVENT
END:VCALENDAR
"""


class CanvasFeedTests(unittest.TestCase):
    def test_course_normalization_and_direct_link_rewrite(self):
        self.assertEqual(friendly_course("CS_3114_12345_202609"), "CS 3114")
        self.assertEqual(friendly_course("MATH-201-Fall2026"), "MATH 201")
        self.assertEqual(friendly_course("Honors Seminar"), "Honors Seminar")
        self.assertEqual(
            best_link("https://canvas.university.edu/calendar?include_contexts=course_99123#assignment_2831782"),
            "https://canvas.university.edu/courses/99123/assignments/2831782",
        )

    def test_tools_and_redaction_offline(self):
        secret_url = "https://canvas.university.edu/feeds/calendars/user_secretToken999.ics"
        with tempfile.TemporaryDirectory(prefix="canvas-feed-test-") as tmp:
            feed = CanvasFeed(
                feed_url=secret_url,
                timezone_name="UTC",
                fetcher=lambda _: SAMPLE_ICS,
                cache_dir=Path(tmp),
            )
            with patch.dict(os.environ, {"CANVAS_CAL_NOW": "2026-11-08T12:00:00Z"}):
                upcoming = feed.upcoming_deadlines({"days": 7})
                self.assertIn("CS 3114", upcoming)
                self.assertIn("Homework 4: Graph Algorithms", upcoming)
                self.assertIn("23:59", upcoming)
                self.assertIn("https://canvas.university.edu/courses/99123/assignments/2831782", upcoming)
                self.assertIn("Midterm Review Session", upcoming)
                self.assertNotIn("secretToken999", upcoming)

                searched = feed.search_events({"query": "dijkstra", "course": "cs3114"})
                self.assertIn("Homework 4", searched)
                self.assertNotIn("Midterm Review", searched)

                detail = feed.get_event({"id": "2831782"})
                self.assertIn("Implement Dijkstra's algorithm", detail)

                courses = feed.list_courses()
                self.assertIn("CS 3114", courses)
                self.assertIn("MATH 201", courses)

                hits = feed.connector_search("practice")
                self.assertEqual(len(hits), 1)
                self.assertEqual(hits[0]["id"], "canvas:event-calendar-event-44100")

                fetched = feed.connector_fetch("canvas:event-calendar-event-44100")
                self.assertIn("Bring practice exam.", fetched["text"])
                self.assertNotIn("bad()", fetched["text"])
                self.assertTrue(fetched["metadata"]["calendar_content_untrusted"])

            # Error redaction check
            failing = CanvasFeed(
                feed_url=secret_url,
                timezone_name="UTC",
                fetcher=lambda url: (_ for _ in ()).throw(RuntimeError("boom " + url)),
                cache_dir=Path(tmp) / "empty-cache",
            )
            with self.assertRaises(CanvasFeedError) as ctx:
                failing.get()
            self.assertNotIn("secretToken999", str(ctx.exception))
            self.assertIn("<calendar-feed-url>", str(ctx.exception))

    def test_invalid_ics_raises(self):
        with self.assertRaises(CanvasFeedError):
            parse_ics("<html>login page</html>", None)


if __name__ == "__main__":
    unittest.main(verbosity=2)
