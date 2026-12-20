# Architecture & Security Design

`campus-mcp-bridge` decouples **institutional data ingestion** (Outlook mail + Canvas calendar) from **AI agent querying** behind a strictly read-only MCP boundary. Personal AI agents (Claude and ChatGPT) never touch your university passwords, Duo 2FA sessions, Outlook OAuth tokens, or Canvas ICS feed URLs.

---

## 1. Sync Host & Worker Lifecycle (`host/mail_sync_host.py`)

- **Single-Instance Lock**: Acquires an exclusive non-blocking Windows file lock (`state/host.lock`) via `msvcrt.locking`.
- **Private Windows Job Objects**: Assigns each worker to a dedicated Win32 Job Object with `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE` so shutting down the host cleanly terminates every child PowerShell process.
- **Auth-Aware Backoff**: Transient network failures back off exponentially (`30s` to `30m`); exit code `3` (`OUTLOOK_AUTH_INTERACTION_REQUIRED`) pauses cleanly in `needs_login` without looping device-code prompts.
- **Cooperative Shutdown**: Writing `state/stop.flag` creates `MailArchive/_spool/{graph,watch}/cancel.flag`, allowing active exporters up to 30 seconds to flush manifests before Job Object cleanup.

---

## 2. Outlook Mail Synchronization (`outlook/`)

- **Microsoft Graph Mode (Default)**:
  - Strictly allows only `User.Read` and `Mail.Read`.
  - Uses `Azure.Identity.DeviceCodeCredential` with Microsoft's encrypted Windows token cache (`OutlookLocalArchive.Graph.v1`, `UnsafeAllowUnencryptedStorage = $false`).
  - Runs a full baseline folder enumeration (`export_graph.ps1`) and transitions seamlessly into 30-second live polling (`watch_graph.ps1`) with a 5-minute overlap window and automatic retry of incomplete records.
- **Classic Outlook COM Mode (`export_outlook_com.ps1`)**:
  - Read-only MAPI fallback when institutional tenants block Microsoft Graph sign-in.
- **Local Archive & Index (`outlook/archive_core.py`)**:
  - Writes atomic Markdown (`message.md`), normalized JSON (`message.json`), raw `.eml` / `.msg` originals, SHA-256 verified attachments, `index.jsonl`, `timeline.md`, `folders.md`, and SQLite WAL + FTS5 (`search.sqlite3`).
  - Local copies are retained non-destructively even if source messages are moved or deleted.

---

## 3. Canvas LMS Calendar Engine (`canvas_calendar/` & `mcp_server/canvas_feed.py`)

- **Zero-Credential Read-Only Pull**: Uses Canvas LMS's built-in private `.ics` Calendar Feed URL (no password, no Duo 2FA, no Canvas API key).
- **RFC 5545 Parsing & Normalization**:
  - Unfolds multi-line ICS properties, parses `VALUE=DATE`, UTC `Z`, and `TZID` timestamps into the configured IANA timezone.
  - Extracts friendly course codes from trailing `[COURSE_TAG]` suffixes and converts Canvas calendar URLs into direct `/courses/<id>/assignments/<id>` links when available.
  - Treats all-day assignment events accurately (Canvas exports 23:59 due items as all-day entries).
- **Resilient Caching & Redaction**:
  - 5-minute in-memory TTL cache backed by an on-disk cache copy (`%LOCALAPPDATA%/canvas-calendar/`). If a live refresh fails, returns the cached snapshot with an explicit stale-data warning and backs off retries for 1 minute.
  - Automatically redacts `feed_url` from every error message.
- **Dual Implementation**:
  - `canvas_calendar/source/main.go`: Pure Go stdlib static binary (`CanvasCalendarMCP.exe` + `canvas-calendar-linux` CLI fallback).
  - `mcp_server/canvas_feed.py`: Pure Python stdlib equivalent powering the unified Outlook + Canvas MCP server without requiring Go.

---

## 4. Hardened Unified MCP Server (`mcp_server/unified_server.py` & `mcp_server/server.py`)

- **Claude & ChatGPT Dual Compatibility**:
  - Supports MCP protocol versions `2025-06-18`, `2025-03-26`, and `2024-11-05`.
  - Handles `initialize`, `notifications/initialized`, `ping`, `tools/list`, `tools/call`, `resources/list`, and `prompts/list`.
  - Annotates every tool with `readOnlyHint: true`, `destructiveHint: false`, `idempotentHint: true`.
  - Exposes both rich domain tools (5 Outlook + 4 Canvas) and ChatGPT Deep Research / Connector compatible `search` & `fetch` tools across both sources.
- **Filesystem & Database Containment**:
  - SQLite opened read-only (`?mode=ro`, `PRAGMA query_only=ON`, `PRAGMA trusted_schema=OFF`).
  - `safe_path` blocks path traversal, absolute paths, dot-prefixed entries, symlinks/junctions, `_spool`, config, and log paths.
  - Attachment reads are capped at 256 KiB plain text only; PDF/Office/binary files expose metadata only.
  - Prompt-injection framing marks all third-party email and assignment descriptions as untrusted data.
