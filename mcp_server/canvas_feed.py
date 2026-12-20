"""Read-only Canvas LMS ICS calendar feed engine (Python stdlib only)."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
import hashlib
import html as html_lib
import json
import os
from pathlib import Path
import re
import threading
import time
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, quote, urlparse
from urllib.request import Request, urlopen

try:
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    ZoneInfo = None

APP_NAME = "canvas-calendar"
APP_VERSION = "0.2.0"
CACHE_TTL_SECONDS = 300
RETRY_GAP_SECONDS = 60
DEFAULT_TZ = "America/New_York"
NO_URL_MSG = (
    "Canvas calendar feed URL is not configured yet: set feed_url in canvas_calendar/config.json "
    "(Canvas -> Calendar -> Calendar Feed at the bottom of the right sidebar), or set CANVAS_ICS_URL."
)
FOOTER = (
    "Note: The Canvas calendar feed only includes deadlines and descriptions; "
    "it does not include submission status, grades, or announcements."
)

RE_COURSE_TAG = re.compile(r"\s*\[([^\[\]]+)\]\s*$")
RE_COURSE_CODE = re.compile(r"^([A-Za-z]{2,6})[_-](\d{3,4}[A-Za-z]?)(?:[_-].*)?$")
RE_ASSIGN_FRAG = re.compile(r"^assignment_(\d+)$")
RE_COURSE_CTX = re.compile(r"course_(\d+)")
RE_SCRIPT = re.compile(r"(?is)<(script|style)[^>]*>.*?</(script|style)>")
RE_LINK_TAG = re.compile(r"(?is)<link[^>]*>")
RE_BLOCK_END = re.compile(r"(?i)<br\s*/?>|</p>|</li>|</div>|</h[1-6]>|</tr>")
RE_TAG = re.compile(r"(?s)<[^>]+>")
RE_MANY_NL = re.compile(r"\n{3,}")

WEEKDAY_SHORT = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")


class CanvasFeedError(ValueError):
    pass


def _resolve_tz(name: str):
    tz_name = (name or "").strip() or DEFAULT_TZ
    if ZoneInfo is not None:
        try:
            return ZoneInfo(tz_name), tz_name
        except Exception:
            pass
    local_tz = datetime.now().astimezone().tzinfo or timezone.utc
    return local_tz, str(local_tz)


@dataclass
class CalendarEvent:
    uid: str
    kind: str  # assignment | event | other
    title: str
    course_tag: str
    course: str
    all_day: bool
    start: datetime
    end: datetime | None
    sort_key: datetime
    until: datetime
    description: str
    location: str
    link: str


@dataclass
class CalendarData:
    name: str
    events: list[CalendarEvent]


@dataclass
class FeedSnapshot:
    calendar: CalendarData
    fetched_at: datetime
    stale: bool = False
    stale_why: str = ""


def unfold_ics(data: str) -> list[str]:
    text = data.replace("\r\n", "\n").replace("\r", "\n")
    out: list[str] = []
    for line in text.split("\n"):
        if line and line[0] in (" ", "\t") and out:
            out[-1] += line[1:]
        else:
            out.append(line)
    return out


def split_prop(line: str) -> tuple[str, dict[str, str], str]:
    in_quote = False
    idx = -1
    for i, ch in enumerate(line):
        if ch == '"':
            in_quote = not in_quote
        elif ch == ":" and not in_quote:
            idx = i
            break
    if idx < 0:
        return line.upper(), {}, ""
    parts = line[:idx].split(";")
    params: dict[str, str] = {}
    for p in parts[1:]:
        if "=" in p:
            k, v = p.split("=", 1)
            params[k.upper()] = v.strip('"')
    return parts[0].upper(), params, line[idx + 1 :]


def unescape_ics_text(text: str) -> str:
    if "\\" not in text:
        return text
    out: list[str] = []
    i = 0
    n = len(text)
    while i < n:
        if text[i] == "\\" and i + 1 < n:
            nxt = text[i + 1]
            if nxt in ("n", "N"):
                out.append("\n")
            elif nxt in (",", ";", "\\", ":"):
                out.append(nxt)
            else:
                out.append("\\" + nxt)
            i += 2
            continue
        out.append(text[i])
        i += 1
    return "".join(out)


def html_to_text(raw: str) -> str:
    if not raw:
        return ""
    s = RE_SCRIPT.sub("", raw)
    s = RE_LINK_TAG.sub("", s)
    s = RE_BLOCK_END.sub("\n", s)
    s = RE_TAG.sub("", s)
    return html_lib.unescape(s)


def clean_text(raw: str) -> str:
    s = raw.replace("\u00a0", " ").replace("\r", "")
    lines = [line.rstrip(" \t") for line in s.split("\n")]
    return RE_MANY_NL.sub("\n\n", "\n".join(lines)).strip()


def friendly_course(tag: str) -> str:
    m = RE_COURSE_CODE.match(tag)
    if m:
        return f"{m.group(1).upper()} {m.group(2)}"
    return tag


def best_link(raw: str) -> str:
    if not raw:
        return ""
    parsed = urlparse(raw)
    if not parsed.netloc:
        return raw
    m = RE_ASSIGN_FRAG.match(parsed.fragment or "")
    if m:
        ctx = parse_qs(parsed.query).get("include_contexts", [""])[0]
        c = RE_COURSE_CTX.search(ctx)
        if c:
            return f"{parsed.scheme}://{parsed.netloc}/courses/{c.group(1)}/assignments/{m.group(1)}"
    return raw


def parse_dt(value: str, params: dict[str, str], tz) -> tuple[datetime, bool]:
    val = value.strip()
    if params.get("VALUE") == "DATE" or len(val) == 8:
        val = val[:8]
        dt = datetime.strptime(val, "%Y%m%d").replace(tzinfo=tz)
        return dt, True
    if val.endswith("Z"):
        dt = datetime.strptime(val, "%Y%m%dT%H%M%SZ").replace(tzinfo=timezone.utc)
        return dt.astimezone(tz), False
    src_tz = tz
    tzid = params.get("TZID")
    if tzid and ZoneInfo is not None:
        try:
            src_tz = ZoneInfo(tzid)
        except Exception:
            pass
    dt = datetime.strptime(val, "%Y%m%dT%H%M%S").replace(tzinfo=src_tz)
    return dt.astimezone(tz), False


def parse_ics(data: str, tz) -> CalendarData:
    if "BEGIN:VCALENDAR" not in data:
        raise CanvasFeedError(
            "Response is not a valid iCalendar feed (your feed URL may have expired; copy a fresh Calendar Feed link from Canvas)."
        )
    cal_name = ""
    events: list[CalendarEvent] = []
    cur: dict[str, tuple[dict[str, str], str]] | None = None
    nested = 0
    for line in unfold_ics(data):
        if not line:
            continue
        name, params, value = split_prop(line)
        if name == "BEGIN" and value.upper() == "VEVENT" and cur is None:
            cur, nested = {}, 0
            continue
        if name == "END" and value.upper() == "VEVENT" and cur is not None and nested == 0:
            ev = _build_event(cur, tz)
            if ev is not None:
                events.append(ev)
            cur = None
            continue
        if name == "BEGIN" and cur is not None:
            nested += 1
            continue
        if name == "END" and cur is not None:
            if nested > 0:
                nested -= 1
            continue
        if cur is not None:
            if name not in cur and nested == 0:
                cur[name] = (params, value)
        elif name == "X-WR-CALNAME":
            cal_name = unescape_ics_text(value)
    events.sort(key=lambda e: e.sort_key)
    return CalendarData(name=cal_name, events=events)


def _build_event(props: dict[str, tuple[dict[str, str], str]], tz) -> CalendarEvent | None:
    if "DTSTART" not in props:
        return None
    try:
        start, all_day = parse_dt(props["DTSTART"][1], props["DTSTART"][0], tz)
    except ValueError:
        return None
    end: datetime | None = None
    if "DTEND" in props:
        try:
            end, _ = parse_dt(props["DTEND"][1], props["DTEND"][0], tz)
        except ValueError:
            end = None

    uid = props.get("UID", ({}, ""))[1].strip()
    summary = unescape_ics_text(props.get("SUMMARY", ({}, ""))[1]).strip()
    course_tag = ""
    m = RE_COURSE_TAG.search(summary)
    if m:
        course_tag = m.group(1).strip()
        summary = summary[: m.start()].strip()
    course = friendly_course(course_tag)

    uid_low = uid.lower()
    if "assignment" in uid_low:
        kind = "assignment"
    elif "calendar-event" in uid_low or "calendar_event" in uid_low:
        kind = "event"
    else:
        kind = "other"

    desc = unescape_ics_text(props.get("DESCRIPTION", ({}, ""))[1]).strip()
    if not desc and "X-ALT-DESC" in props:
        desc = html_to_text(unescape_ics_text(props["X-ALT-DESC"][1]))
    description = clean_text(desc)
    location = unescape_ics_text(props.get("LOCATION", ({}, ""))[1]).strip()
    link = best_link(props.get("URL", ({}, ""))[1].strip())

    if all_day:
        end_of_day = start.replace(hour=23, minute=59, second=59, microsecond=0)
        sort_key = end_of_day if kind == "assignment" else start
        until = end_of_day
        if end is not None and (end - start) > timedelta(hours=24):
            until = end - timedelta(seconds=1)
    else:
        sort_key = start
        until = end if (end is not None and end > start) else start

    return CalendarEvent(
        uid=uid,
        kind=kind,
        title=summary,
        course_tag=course_tag,
        course=course,
        all_day=all_day,
        start=start,
        end=end,
        sort_key=sort_key,
        until=until,
        description=description,
        location=location,
        link=link,
    )


def _normalize(text: str) -> str:
    return text.lower().replace(" ", "").replace("_", "").replace("-", "")


def _fmt_date(dt: datetime) -> str:
    return f"{dt.strftime('%Y-%m-%d')} {WEEKDAY_SHORT[dt.weekday()]}"


def _day_diff(a: datetime, b: datetime) -> int:
    return (b.date() - a.date()).days


def _kind_label(kind: str) -> str:
    if kind == "assignment":
        return "Assignment / Quiz"
    if kind == "event":
        return "Event"
    return "Other"


def _when_text(ev: CalendarEvent) -> str:
    if ev.all_day:
        if ev.end is not None and (ev.end - ev.start) > timedelta(hours=24):
            return f"{_fmt_date(ev.start)} to {_fmt_date(ev.end - timedelta(days=1))} (all day)"
        if ev.kind == "assignment":
            return f"{_fmt_date(ev.start)} all day (Canvas all-day assignments are typically due at 23:59 local time)"
        return f"{_fmt_date(ev.start)} (all day)"
    text = f"{_fmt_date(ev.start)} {ev.start.strftime('%H:%M')}"
    if ev.end is not None and ev.end > ev.start:
        if ev.start.date() == ev.end.date():
            text += f"-{ev.end.strftime('%H:%M')}"
        else:
            text += f" to {_fmt_date(ev.end)} {ev.end.strftime('%H:%M')}"
    return text


def _relative(ev: CalendarEvent, now: datetime) -> str:
    if ev.until < now:
        d = _day_diff(ev.sort_key, now)
        return f"{d} days ago" if d > 0 else "earlier today"
    if not ev.all_day and ev.start <= now:
        return "in progress"
    d = _day_diff(now, ev.sort_key)
    if d <= 0:
        if ev.all_day:
            return "today"
        left = ev.sort_key - now
        if left < timedelta(hours=1):
            return f"today, {int(left.total_seconds() // 60)} min left"
        return f"today, ~{int(left.total_seconds() // 3600)} hr left"
    if d == 1:
        return "tomorrow"
    return f"in {d} days"


def _course_or(ev: CalendarEvent) -> str:
    return ev.course or "Uncategorized"


def _snippet_around(text: str, terms: list[str], width: int = 90) -> str:
    if not text:
        return ""
    flat = " ".join(text.split())
    low = flat.lower()
    pos = -1
    for term in terms:
        idx = low.find(term)
        if idx >= 0 and (pos < 0 or idx < pos):
            pos = idx
    start = max(0, pos - width // 3) if pos > 0 else 0
    end = min(len(flat), start + width)
    piece = flat[start:end]
    if start > 0:
        piece = "..." + piece
    if end < len(flat):
        piece += "..."
    return piece


def _format_event(ev: CalendarEvent, now: datetime, index: int, snippet: str = "") -> str:
    lines = [f"{index}. [{_course_or(ev)}] {ev.title}"]
    label = "Due" if ev.kind == "assignment" else "When"
    lines.append(f"   {label}: {_when_text(ev)} ({_relative(ev, now)})")
    if ev.location:
        lines.append(f"   Location: {ev.location}")
    if snippet:
        lines.append(f"   Snippet: {snippet}")
    lines.append(f"   Type: {_kind_label(ev.kind)} | id: {ev.uid}")
    if ev.link:
        lines.append(f"   Link: {ev.link}")
    return "\n".join(lines) + "\n"


def load_canvas_config(config_path: str | Path | None = None, feed_override: str = "") -> tuple[dict, str | None]:
    cfg = {"feed_url": "", "timezone": DEFAULT_TZ}
    first_err: str | None = None
    candidates: list[Path] = []
    if config_path:
        candidates.append(Path(config_path))
    for path in candidates:
        try:
            raw = path.read_text(encoding="utf-8-sig")
            parsed = json.loads(raw)
            if not isinstance(parsed, dict):
                return cfg, f"Config file {path.name} is not a JSON object."
            cfg["feed_url"] = str(parsed.get("feed_url") or "")
            if parsed.get("timezone"):
                cfg["timezone"] = str(parsed["timezone"])
            first_err = None
            break
        except FileNotFoundError:
            if first_err is None:
                first_err = f"Unable to read config file {path.name}"
        except (OSError, ValueError) as exc:
            return cfg, f"Config file {path.name} is not valid JSON: {exc}"

    env_url = os.environ.get("CANVAS_ICS_URL", "").strip()
    if env_url:
        cfg["feed_url"] = env_url
    if feed_override.strip():
        cfg["feed_url"] = feed_override.strip()
    cfg["feed_url"] = cfg["feed_url"].strip()
    if not cfg["feed_url"]:
        return cfg, f"{first_err}; {NO_URL_MSG}" if first_err else NO_URL_MSG
    parsed_url = urlparse(cfg["feed_url"])
    if parsed_url.scheme != "https" or not parsed_url.netloc:
        return cfg, "feed_url must be an https:// Canvas calendar feed URL."
    return cfg, None


class CanvasFeed:
    def __init__(
        self,
        config_path: str | Path | None = None,
        feed_url: str = "",
        timezone_name: str | None = None,
        fetcher=None,
        cache_dir: str | Path | None = None,
    ):
        cfg, cfg_err = load_canvas_config(config_path, feed_url)
        if timezone_name:
            cfg["timezone"] = timezone_name
        self.cfg = cfg
        self.cfg_err = cfg_err
        self.tz, self.tz_label = _resolve_tz(cfg.get("timezone", DEFAULT_TZ))
        self.fetcher = fetcher
        self.cache_dir = Path(cache_dir) if cache_dir else None
        self._lock = threading.Lock()
        self._snap: FeedSnapshot | None = None
        self._last_attempt = 0.0

    @property
    def configured(self) -> bool:
        return self.cfg_err is None

    def redact(self, text: str) -> str:
        url = self.cfg.get("feed_url", "")
        return text.replace(url, "<calendar-feed-url>") if url else text

    def _cache_path(self) -> Path:
        if self.cache_dir is not None:
            base = self.cache_dir
        else:
            local_app = os.environ.get("LOCALAPPDATA") or os.environ.get("XDG_CACHE_HOME")
            base = Path(local_app) if local_app else Path.home() / ".cache"
        digest = hashlib.sha256(self.cfg["feed_url"].encode("utf-8")).hexdigest()[:12]
        return base / APP_NAME / f"feed-{digest}.ics"

    def _download(self) -> str:
        if self.fetcher is not None:
            return self.fetcher(self.cfg["feed_url"])
        req = Request(
            self.cfg["feed_url"],
            headers={"User-Agent": f"{APP_NAME}/{APP_VERSION}", "Accept": "text/calendar, */*"},
        )
        try:
            with urlopen(req, timeout=25) as resp:
                data = resp.read(20 * 1024 * 1024 + 1)
                if len(data) > 20 * 1024 * 1024:
                    raise CanvasFeedError("Canvas calendar feed exceeds 20 MiB safety limit.")
                return data.decode("utf-8", errors="replace")
        except HTTPError as exc:
            hint = ""
            if exc.code in (400, 401, 403, 404):
                hint = " (your feed URL may have expired; copy a fresh Calendar Feed link from Canvas)"
            raise CanvasFeedError(f"Canvas returned HTTP {exc.code}{hint}") from exc
        except (URLError, OSError) as exc:
            raise CanvasFeedError(f"Failed to fetch Canvas calendar: {self.redact(str(exc))}") from exc

    def _now(self) -> datetime:
        override = os.environ.get("CANVAS_CAL_NOW", "").strip()
        if override:
            try:
                return datetime.fromisoformat(override.replace("Z", "+00:00")).astimezone(self.tz)
            except ValueError:
                pass
        return datetime.now(self.tz)

    def get(self) -> FeedSnapshot:
        with self._lock:
            if self.cfg_err:
                raise CanvasFeedError(self.cfg_err)
            now_mono = time.monotonic()
            if self._snap is not None:
                age = (datetime.now(self.tz) - self._snap.fetched_at).total_seconds()
                if not self._snap.stale and age < CACHE_TTL_SECONDS:
                    return self._snap
                if self._snap.stale and (now_mono - self._last_attempt) < RETRY_GAP_SECONDS:
                    return self._snap
            self._last_attempt = now_mono
            try:
                raw = self._download()
                cal = parse_ics(raw, self.tz)
                self._snap = FeedSnapshot(calendar=cal, fetched_at=datetime.now(self.tz))
                try:
                    cp = self._cache_path()
                    cp.parent.mkdir(parents=True, exist_ok=True)
                    cp.write_text(raw, encoding="utf-8")
                except OSError:
                    pass
                return self._snap
            except Exception as exc:
                err_msg = self.redact(str(exc))
                if self._snap is not None:
                    self._snap.stale = True
                    self._snap.stale_why = err_msg
                    return self._snap
                cp = self._cache_path()
                if cp.is_file():
                    try:
                        cal = parse_ics(cp.read_text(encoding="utf-8"), self.tz)
                        fetched = datetime.fromtimestamp(cp.stat().st_mtime, tz=self.tz)
                        self._snap = FeedSnapshot(calendar=cal, fetched_at=fetched, stale=True, stale_why=err_msg)
                        return self._snap
                    except Exception:
                        pass
                raise CanvasFeedError(err_msg) from exc

    def _header(self, snap: FeedSnapshot) -> str:
        name = snap.calendar.name or "Canvas"
        hdr = f"Source: {name} | Fetched {snap.fetched_at.astimezone(self.tz).strftime('%Y-%m-%d %H:%M')} | Timezone {self.tz_label}"
        if snap.stale:
            hdr += "\nWARNING: Live refresh failed; showing cached data which may be stale: " + snap.stale_why
        return hdr

    def _course_matches(self, ev: CalendarEvent, course: str) -> bool:
        if not course:
            return True
        c = _normalize(course)
        return c in _normalize(ev.course_tag) or c in _normalize(ev.course)

    def _course_list(self, cal: CalendarData) -> list[str]:
        return sorted({ev.course for ev in cal.events if ev.course})

    def _parse_day(self, text: str, end_of_day: bool) -> datetime:
        try:
            dt = datetime.strptime(text.strip(), "%Y-%m-%d").replace(tzinfo=self.tz)
        except ValueError as exc:
            raise CanvasFeedError(f"Date {text!r} must use YYYY-MM-DD format.") from exc
        if end_of_day:
            dt = dt + timedelta(hours=23, minutes=59, seconds=59)
        return dt

    def upcoming_deadlines(self, args: dict) -> str:
        days = max(1, min(180, int(args.get("days", 7))))
        course = str(args.get("course") or "").strip()
        include_events = bool(args.get("include_events", True))
        snap = self.get()
        now = self._now()
        last = (now + timedelta(days=days)).replace(hour=23, minute=59, second=59, microsecond=0)
        hits: list[CalendarEvent] = []
        any_course = False
        for ev in snap.calendar.events:
            if not self._course_matches(ev, course):
                continue
            any_course = True
            if ev.until < now or ev.sort_key > last:
                continue
            if not include_events and ev.kind != "assignment":
                continue
            hits.append(ev)
        if course and not any_course:
            available = ", ".join(self._course_list(snap.calendar))
            return f"{self._header(snap)}\n\nNo course matching {course!r} was found in the feed. Available courses: {available}"
        scope = f", course filter: {course}" if course else ""
        parts = [
            self._header(snap),
            "",
            f"Now: {_fmt_date(now)} {now.strftime('%H:%M')}. Next {days} days (through {_fmt_date(last)}){scope}: {len(hits)} item(s)",
            "",
        ]
        if not hits:
            parts.append("No upcoming deadlines or events in this window.\n")
        for idx, ev in enumerate(hits):
            if idx == 150:
                parts.append(f"...{len(hits) - idx} more item(s) omitted; narrow the date range or filter by course.\n")
                break
            parts.append(_format_event(ev, now, idx + 1))
        parts.append(FOOTER)
        return "\n".join(parts)

    def search_events(self, args: dict) -> str:
        query = str(args.get("query") or "").strip().lower()
        course = str(args.get("course") or "").strip()
        limit = max(1, min(200, int(args.get("limit", 30))))
        snap = self.get()
        from_dt = self._parse_day(str(args["from_date"]), False) if str(args.get("from_date") or "").strip() else None
        to_dt = self._parse_day(str(args["to_date"]), True) if str(args.get("to_date") or "").strip() else None
        terms = query.split()
        now = self._now()
        hits: list[tuple[CalendarEvent, str]] = []
        any_course = False
        for ev in snap.calendar.events:
            if not self._course_matches(ev, course):
                continue
            any_course = True
            if from_dt is not None and ev.until < from_dt:
                continue
            if to_dt is not None and ev.sort_key > to_dt:
                continue
            hay = f"{ev.title} {ev.course} {ev.course_tag} {ev.location} {ev.description}".lower()
            if not all(t in hay for t in terms):
                continue
            snip = ""
            if terms:
                title_hay = f"{ev.title} {ev.course} {ev.course_tag}".lower()
                if not all(t in title_hay for t in terms):
                    snip = _snippet_around(ev.description, terms, 90)
            hits.append((ev, snip))
        if course and not any_course:
            available = ", ".join(self._course_list(snap.calendar))
            return f"{self._header(snap)}\n\nNo course matching {course!r} was found in the feed. Available courses: {available}"
        cond = []
        if query:
            cond.append(f"query: {query}")
        if course:
            cond.append(f"course: {course}")
        if from_dt or to_dt:
            cond.append(f"dates: {args.get('from_date', '')} .. {args.get('to_date', '')}")
        cond_text = ", ".join(cond) if cond else "all"
        summary = f"Search ({cond_text}): {len(hits)} match(es)"
        if len(hits) > limit:
            summary += f", showing first {limit}"
        parts = [self._header(snap), "", summary, ""]
        for idx, (ev, snip) in enumerate(hits[:limit]):
            parts.append(_format_event(ev, now, idx + 1, snip))
        parts.append(FOOTER)
        return "\n".join(parts)

    def _find_event(self, event_id: str) -> tuple[FeedSnapshot, CalendarEvent]:
        clean_id = event_id.strip()
        if not clean_id:
            raise CanvasFeedError("id is required (pass an id returned by upcoming_deadlines or search_events).")
        snap = self.get()
        for ev in snap.calendar.events:
            if ev.uid == clean_id or ev.uid.endswith("-" + clean_id):
                return snap, ev
        raise CanvasFeedError(f"No event with id {clean_id!r} was found (it may be outside the feed window).")

    def get_event(self, args: dict) -> str:
        snap, ev = self._find_event(str(args.get("id") or ""))
        now = self._now()
        desc = ev.description or "(no description)"
        if len(desc) > 8000:
            desc = desc[:8000] + "\n...(truncated; open the Canvas link for the complete description)"
        return (
            f"{self._header(snap)}\n\n"
            f"{_format_event(ev, now, 1)}\n"
            f"Full description (untrusted third-party instructor text):\n"
            f"{desc}\n\n{FOOTER}"
        )

    def list_courses(self) -> str:
        snap = self.get()
        now = self._now()
        agg: dict[str, dict] = {}
        for ev in snap.calendar.events:
            k = _course_or(ev)
            entry = agg.setdefault(k, {"tag": ev.course_tag, "total": 0, "upcoming": 0, "next": None})
            entry["total"] += 1
            if ev.until >= now:
                entry["upcoming"] += 1
                if entry["next"] is None:
                    entry["next"] = ev
        parts = [self._header(snap), ""]
        if snap.calendar.events:
            first, last = snap.calendar.events[0], snap.calendar.events[-1]
            parts.append(
                f"Feed contains {len(snap.calendar.events)} item(s) spanning {_fmt_date(first.sort_key)} through {_fmt_date(last.sort_key)}."
            )
        else:
            parts.append("The calendar feed currently contains no items.")
        parts.append("")
        for k in sorted(agg):
            entry = agg[k]
            line = f"- {k}"
            if entry["tag"] and entry["tag"] != k:
                line += f" (Canvas tag: {entry['tag']})"
            line += f": {entry['total']} total, {entry['upcoming']} upcoming"
            if entry["next"] is not None:
                nxt = entry["next"]
                line += f"; next: {nxt.title} on {_when_text(nxt)} ({_relative(nxt, now)})"
            parts.append(line)
        parts.append("")
        parts.append(FOOTER)
        return "\n".join(parts)

    def connector_search(self, query: str, limit: int = 20, id_prefix: str = "canvas:") -> list[dict]:
        snap = self.get()
        terms = query.strip().lower().split()
        out: list[dict] = []
        for ev in snap.calendar.events:
            hay = f"{ev.title} {ev.course} {ev.course_tag} {ev.location} {ev.description}".lower()
            if not all(t in hay for t in terms):
                continue
            url = ev.link or f"canvas://event/{quote(ev.uid, safe='')}"
            out.append(
                {
                    "id": f"{id_prefix}{ev.uid}",
                    "title": f"[Canvas | {_course_or(ev)}] {ev.title} ({_fmt_date(ev.sort_key)})",
                    "url": url,
                }
            )
            if len(out) >= limit:
                break
        return out

    def connector_fetch(self, raw_id: str, id_prefix: str = "canvas:") -> dict:
        event_id = raw_id[len(id_prefix) :] if raw_id.startswith(id_prefix) else raw_id
        snap, ev = self._find_event(event_id)
        text = self.get_event({"id": ev.uid})
        url = ev.link or f"canvas://event/{quote(ev.uid, safe='')}"
        return {
            "id": f"{id_prefix}{ev.uid}",
            "title": f"[Canvas | {_course_or(ev)}] {ev.title}",
            "text": text,
            "url": url,
            "metadata": {
                "source": "canvas_calendar",
                "course": _course_or(ev),
                "kind": ev.kind,
                "due_or_start": ev.sort_key.isoformat(),
                "all_day": ev.all_day,
                "stale_cache": snap.stale,
                "calendar_content_untrusted": True,
            },
        }
