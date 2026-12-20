# Architecture & Security Design

`outlook-mcp-bridge` separates **mailbox synchronization** from **AI agent querying** around an immutable, local-first archive directory (`MailArchive/`). This separation ensures that AI agents never hold mailbox credentials, never touch OAuth tokens, and can never write back to your Outlook account.

---

## 1. Sync Host & Worker Lifecycle (`host/mail_sync_host.py`)

- **Single-Instance Lock**: Acquires an exclusive non-blocking Windows file lock (`state/host.lock`) via `msvcrt.locking` so accidental double-launches never spawn duplicate daemons.
- **Private Windows Job Objects**: Each worker process is assigned to a dedicated Win32 Job Object configured with `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`. When the supervisor exits or shuts down a worker, all owned PowerShell child processes are terminated cleanly with zero orphaned background jobs.
- **Auth-Aware Backoff**:
  - Transient errors or network outages trigger exponential backoff (`30s` up to `30m`).
  - Exit code `3` (`OUTLOOK_AUTH_INTERACTION_REQUIRED`) pauses the Outlook worker cleanly in `needs_login` state instead of looping device-code sign-in prompts.
- **Cooperative Shutdown**: Writing `state/stop.flag` creates `MailArchive/_spool/{graph,watch}/cancel.flag`, giving active PowerShell exporters up to 30 seconds to flush manifests and exit before Job Object cleanup.

---

## 2. Outlook Synchronization Layer (`outlook/`)

### Microsoft Graph Mode (Default)

1. **Authentication (`auth_long_wait.ps1`, `auth_setup.ps1`)**:
   - Enforces a strict scope allowlist: only `User.Read` and `Mail.Read`.
   - Uses `Azure.Identity.DeviceCodeCredential` with `TokenCachePersistenceOptions` (`Name = "OutlookLocalArchive.Graph.v1"`, `UnsafeAllowUnencryptedStorage = $false`), storing refresh tokens inside Windows-encrypted OS storage.
   - Public account metadata (`AuthenticationRecord`, containing no tokens) is cached under `%LOCALAPPDATA%\OutlookMailArchive\auth\` so background workers run silently (`-RequireSilent`) after initial sign-in.
2. **Baseline Historical Export (`export_graph.ps1`)**:
   - Enumerates `msgfolderroot` and recursively traverses all folders (including hidden folders) via Microsoft Graph v1.0 with `Prefer: IdType="ImmutableId"`.
   - Downloads raw MIME (`/$value`) and all non-reference attachments into `MailArchive/_spool/graph/`, reusing unchanged records based on `changeKey` and `parentFolderId`.
   - Cloud-reference attachments (`#microsoft.graph.referenceAttachment`) retain metadata without accessing external cloud drives.
   - Redacts bearer tokens, JWTs, query strings, and device codes from any saved diagnostic logs.
3. **Seamless Live Watcher Transition (`watch_graph.ps1`)**:
   - When `-WatchAfterExport` is set, reuses the authenticated Graph session without disconnecting.
   - Polls `/me/messages?$filter=receivedDateTime ge <cursor>` every 30 seconds with a 5-minute overlap window on each successful poll.
   - Tracks incomplete payloads in `resume-state.json` and retries them on subsequent polls.

### Classic Outlook COM Mode (`export_outlook_com.ps1`)

- Fallback for institutional environments where Microsoft Graph sign-in is disabled by IT admins, provided a locally synced Classic Outlook desktop profile exists.
- Reads MAPI stores strictly read-only, exporting plain-text bodies, HTML bodies, attachments, and native `.msg` originals without altering unread flags or mailbox state.

---

## 3. Unified Local Archive & Search Index (`outlook/archive_core.py`)

For each archived account, `Archive` writes atomically (write-temp + `os.replace`) into `MailArchive/<account-slug>/`:

```text
MailArchive/
├── search.sqlite3              # SQLite WAL database + FTS5 full-text index (unicode61)
├── last-run.json               # Latest baseline historical export report
├── last-live-run.json          # Latest 30-second live watcher report
├── _spool/                     # Exporter staging area (blocked from MCP access)
└── <account>-<hash>/
    ├── manifest.json           # Account-level completeness & error summary
    ├── folders.json            # Folder inventory
    ├── index.jsonl             # Full-text streaming index (one JSON object per line)
    ├── timeline.md             # Chronological Markdown index
    ├── folders.md              # Per-folder Markdown index
    ├── README_AI.md            # Reading guide for AI tools
    └── YYYY/MM/<timestamp>-<hash>/
        ├── message.json        # Full normalized metadata + source coverage
        ├── message.md          # Human/AI-readable Markdown view
        ├── message.eml         # Raw MIME original (or original.msg for COM)
        └── attachments/        # Saved attachment files with SHA-256 verification
```

- **Non-Destructive Retention**: Local copies are retained even if emails are later moved or deleted on the server.
- **Reproducible Index**: `Archive.rebuild_index()` can reconstruct `search.sqlite3` purely from saved `message.json` files without touching the mailbox.

---

## 4. Hardened Read-Only MCP Server (`mcp_server/server.py`)

- **Zero External Dependencies**: Pure Python stdlib JSON-RPC 2.0 stdio server.
- **Read-Only Database Isolation**: Opens `search.sqlite3` with SQLite URI `?mode=ro`, `PRAGMA query_only=ON`, and `PRAGMA trusted_schema=OFF`.
- **Filesystem Containment (`safe_path`)**:
  - Rejects absolute paths, drive letters, `..` traversal, dot-prefixed entries, symlinks, and Windows junctions/reparse points (`0x400`).
  - Explicitly blocks `_spool`, `history`, `modules`, `config`, `tokens`, `settings.json`, `process.pid`, and log files.
- **Bounded Responses**: Enforces request size limits (1 MiB), metadata size limits (32 MiB), envelope truncation (50 KB), body character limits (default 20,000 / max 100,000 chars), and plain-text-only attachment reads capped at 256 KiB.
- **Prompt Injection Framing**: Tags all outputs with `"email_content_is_untrusted": true` and includes explicit safety instructions during the MCP `initialize` handshake.
