# campus-mcp-bridge

> **Bridge restricted campus & enterprise Outlook mailboxes and Canvas LMS assignment calendars to your personal AI agents (Claude & ChatGPT) via a local, read-only MCP server.**

[![CI](https://github.com/Diannian1337/campus-mcp-bridge/actions/workflows/ci.yml/badge.svg)](https://github.com/Diannian1337/campus-mcp-bridge/actions/workflows/ci.yml)

## Why This Project Exists

Many university and enterprise systems lock down direct integrations with personal AI assistants:
- **Campus / Enterprise Outlook (Microsoft 365)** blocks third-party cloud OAuth connectors and disables legacy IMAP/SMTP.
- **Canvas LMS** sits behind institutional SSO and Duo 2FA, making it difficult for students to safely connect personal AI agents without handing over credentials.

As a result, university students cannot easily use personal AI agents like **Claude** or **ChatGPT** to automatically pull incoming professor emails, track coursework deadlines, summarize syllabus changes, and organize their study schedules.

**`campus-mcp-bridge`** solves this with a **local-first, strictly read-only MCP server framework**:

1. **Outlook Real-Time Local Sync (`outlook/`)**: Runs on your own Windows machine using official read-only delegated sign-in (`User.Read`, `Mail.Read`) or Classic Outlook COM. Performs a full baseline export and then polls for new mail every **~30 seconds** into a local SQLite/FTS5 + Markdown/JSON/EML archive.
2. **Canvas LMS Calendar Auto-Pull (`canvas_calendar/` & `mcp_server/canvas_feed.py`)**: Automatically fetches your private Canvas **Calendar Feed (`.ics`)** on demand with a 5-minute TTL cache and disk fallback — **zero Canvas password, zero Duo 2FA, zero API token required**. Ships in both zero-dependency Python (for unified serving) and a single-binary Go implementation (for Windows MCP & Linux CLI).
3. **Unified Claude & ChatGPT Connector Ready (`mcp_server/unified_server.py` + `bridge/`)**: Exposes **both Outlook Mail and Canvas Deadlines through a single `/mcp` HTTPS endpoint** (OAuth 2.1 + PKCE via `mcp-auth-proxy` + `ngrok` / Cloudflare Tunnel) with standard MCP `readOnlyHint` tool annotations and ChatGPT Deep Research / Custom Connector compatible `search` & `fetch` tools — plus local Claude Plugin support.

---

## Architecture Overview

```text
  Campus / Enterprise Outlook (M365)         Canvas LMS (Any University)
  Read-only Graph (User.Read, Mail.Read)     Private ICS Calendar Feed (.ics)
  or Classic Outlook COM                     (no password, no Duo, no API key)
                 │                                          │
                 ▼                                          │
  ┌─────────────────────────────────┐                       │
  │ Windows Sync Host (~30s watch)  │                       │
  │ host/mail_sync_host.py          │                       │
  │ -> outlook/app.py + PS7 scripts │                       │
  └──────────────┬──────────────────┘                       │
                 │ Atomic Markdown / JSON / EML             │ 5-min TTL cache
                 ▼                                          ▼
     MailArchive/search.sqlite3                mcp_server/canvas_feed.py
         (?mode=ro, query_only=ON)             (or Go CanvasCalendarMCP)
                 │                                          │
                 └────────────────────┬─────────────────────┘
                                      ▼
                     mcp_server/unified_server.py (stdio MCP)
                     • 5 Outlook Mail tools
                     • 4 Canvas Calendar tools
                     • Unified search & fetch (ChatGPT + Claude)
                                      │
          ┌───────────────────────────┴───────────────────────────┐
          ▼                                                       ▼
  Remote Custom Connectors                                Local Desktop Plugins
  (Claude & ChatGPT Web/Mobile/Desktop)                   (Claude Desktop/Cowork/Code)
  ┌────────────────────────────────────────┐              ┌──────────────────────────┐
  │ bridge/start_remote_mcp.ps1            │              │ claude_plugin/ (Outlook) │
  │ mcp-auth-proxy (OAuth 2.1 + PKCE)      │              │ canvas_calendar/ (Canvas)│
  │  + HTTPS tunnel (ngrok / CF / Tailscale)              └──────────────────────────┘
  │  -> https://<your-domain>/mcp          │
  └────────────────────────────────────────┘
```

For deeper technical details, see [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

---

## Compatible Personal AI Agents

| Personal AI Agent | Connection Mode | Auth & Transport | Supported Capabilities |
| --- | --- | --- | --- |
| **Claude** (Web / Mobile / Desktop) | Custom Remote Connector (`https://<host>/mcp`) | Streamable HTTP + OAuth 2.1 / PKCE (`mcp-auth-proxy`) | All 5 Outlook tools + 4 Canvas tools + `search`/`fetch` |
| **Claude** (Desktop / Cowork / Claude Code) | Local Plugin ZIP or stdio MCP | Local stdio (zero network exposure) | Outlook Plugin (`claude_plugin/`) & Canvas Plugin (`canvas_calendar/`) |
| **ChatGPT** (Web / Desktop Custom MCP Connectors & Developer Mode) | Custom Remote MCP Connector (`https://<host>/mcp`) | Streamable HTTP + OAuth 2.1 / PKCE (`mcp-auth-proxy`) | All 5 Outlook tools + 4 Canvas tools + Deep Research `search`/`fetch` |
| **Any Standard MCP Client** (Cursor, Windsurf, etc.) | Local stdio or Remote Streamable HTTP | Stdio or OAuth 2.1 | Full MCP `2025-06-18` / `2025-03-26` / `2024-11-05` |

See **[docs/REMOTE_CONNECTOR.md](docs/REMOTE_CONNECTOR.md)** for step-by-step setup guides for both **Claude** and **ChatGPT**.

---

## MCP Tools Exposed

### Outlook Mail Archive Tools (Read-Only)

| Tool | Purpose |
| --- | --- |
| `archive_status` | Inspect available Outlook accounts, message counts, date ranges, historical export status, and live 30s sync freshness. |
| `search_mail` | Filter local emails by literal AND keywords (`query`), `from_date`, `to_date` (UTC), `sender`, `folder`, `account`, with pagination. |
| `read_mail` | Read full metadata, bounded plain-text body, and completeness/source-coverage flags for one email. |
| `list_attachments` | List saved/failed attachments, sizes, MIME types, and SHA-256 checksums for an email. |
| `read_attachment` | Read up to 256 KiB of a plain-text attachment (`.txt`, `.md`, `.csv`, `.json`, `.ics`, etc.). Binary/PDF/Office files return metadata only. |

### Canvas LMS Calendar Tools (Read-Only)

| Tool | Purpose |
| --- | --- |
| `upcoming_deadlines` | List assignments, quizzes, and course events due in the next `days` (1-180), optionally filtered by `course`. |
| `search_events` | Search past and upcoming Canvas items by keywords, `course`, and `YYYY-MM-DD` date range. |
| `get_event` | Read full instructor assignment instructions, due time, and direct Canvas URL by event `id`. |
| `list_courses` | Summarize all courses in the feed, total/upcoming counts, and each course's next deadline. |

### Cross-Platform Connector Tools (ChatGPT & Claude)

| Tool | Purpose |
| --- | --- |
| `search` | Single-query unified search across both Outlook emails and Canvas assignments, returning `{results: [{id, title, url}]}` (ChatGPT Deep Research & Connector schema). |
| `fetch` | Retrieve complete content and metadata `{id, title, text, url, metadata}` for any `mail:...` or `canvas:...` id returned by `search`. |

All tools declare strict MCP annotations (`readOnlyHint: true`, `destructiveHint: false`, `idempotentHint: true`) and explicitly flag email/assignment text as untrusted third-party data.

---

## Requirements

- **OS**: Windows 10/11 x64 for Outlook sync (Canvas Calendar MCP & unified server run on Windows, Linux, or macOS)
- **Python**: 3.11+ (stdlib only — **zero `pip install` dependencies**)
- **PowerShell 7+** (`pwsh`, e.g., `winget install Microsoft.PowerShell`) + `Microsoft.Graph.Authentication` (auto-installed locally by `outlook/setup_graph.py`) for Outlook Graph sync
- **Go 1.24+** *(optional)*: only needed if compiling standalone Canvas Calendar Go binaries locally (prebuilt English binaries are automatically built on GitHub Actions / Releases)
- **Remote Connectors (Claude & ChatGPT)**: [`mcp-auth-proxy`](https://github.com/sigbit/mcp-auth-proxy) + an HTTPS tunnel ([`ngrok`](https://ngrok.com/), Cloudflare Tunnel, or Tailscale Funnel)

---

## Quick Start

### 1. Clone the Repository

```powershell
git clone https://github.com/Diannian1337/campus-mcp-bridge.git
cd campus-mcp-bridge
```

### 2. Configure Canvas Calendar (2 Minutes, Any University)

1. In Canvas LMS, go to **Calendar -> Calendar Feed** (bottom of right sidebar) and copy your `.ics` link.
2. Copy `canvas_calendar/config.example.json` to `canvas_calendar/config.json` (gitignored):
   ```json
   {
     "feed_url": "https://your-school.instructure.com/feeds/calendars/user_xxxxx.ics",
     "timezone": "America/New_York"
   }
   ```

### 3. Configure Outlook Local Sync (Optional if Using Canvas Only)

1. Install Microsoft's official Graph Auth module locally (no admin required):
   ```powershell
   py outlook/setup_graph.py
   py host/mail_sync_host.py --self-check
   ```
2. Launch the Control Panel (`py host/mail_sync_host.py` or double-click `host/start_control_panel.cmd`):
   - Click **Sign In to Outlook** and complete Microsoft's read-only device-code sign-in once.
   - Click **Start Background Sync** to run baseline export + 30-second live sync.
   - *(Optional)* Click **Enable Auto-Start** to launch sync automatically on Windows login.

### 4. Connect to **Claude** and **ChatGPT** (One Unified URL!)

1. Create `password.txt` in the repository root with a strong random password (gitignored).
2. Copy `bridge/.env.example` to `bridge/.env` and set `MCP_EXTERNAL_URL` to your HTTPS tunnel URL (e.g., your free static `ngrok` domain).
3. Start the unified remote MCP bridge:
   ```powershell
   .\bridge\start_remote_mcp.ps1 -Mode unified
   ```
4. Add `https://<your-domain>/mcp` in:
   - **Claude**: `Settings / Customize -> Connectors -> Add custom connector`
   - **ChatGPT**: `Settings -> Apps & Connectors -> Advanced / Developer Mode -> Create MCP Connector`
5. Complete the OAuth login prompt using the password in `password.txt`. Both personal agents now have live read-only access to your campus emails AND Canvas assignment deadlines!

For local Claude Desktop plugins, separate Outlook/Canvas modes, and Cloudflare Tunnel / Tailscale Funnel instructions, see [docs/REMOTE_CONNECTOR.md](docs/REMOTE_CONNECTOR.md).

---

## Example Prompts for Students (Claude & ChatGPT)

- *"Check `archive_status` and `upcoming_deadlines` for the next 7 days, cross-reference any professor emails about deadline changes or extra credit, and build a prioritized study plan for this week."*
- *"Call `list_courses`, then search my inbox for emails from my CS and Math instructors over the last 14 days to summarize exam policies and office-hours updates."*
- *"What quizzes or problem sets are due before Sunday night, and did any instructor email clarifications or starter files for them?"*

---

## Repository Layout

```text
campus-mcp-bridge/
├── host/                       # Windows Outlook sync supervisor daemon + Tk Control Panel
├── outlook/                    # Read-only Microsoft Graph & Classic COM exporters + SQLite/FTS5 archive engine
├── canvas_calendar/            # Standalone Go Canvas ICS MCP server + CLI + Claude plugin template
│   ├── source/                 # Pure Go stdlib implementation (main.go, main_test.go, go.mod)
│   ├── skills/canvas-calendar/ # Agent skill instructions (SKILL.md)
│   └── config.example.json     # Feed URL + IANA timezone template
├── mcp_server/
│   ├── unified_server.py       # Unified Outlook + Canvas + ChatGPT/Claude MCP stdio server (stdlib only)
│   ├── canvas_feed.py          # Pure Python stdlib Canvas ICS feed parser, cache, and tools
│   └── server.py               # Standalone hardened Outlook-only MCP stdio server
├── claude_plugin/              # Outlook local Claude plugin builder & template
├── bridge/
│   ├── start_remote_mcp.ps1    # Unified / Outlook / Canvas mcp-auth-proxy + tunnel launcher
│   ├── stop_remote_mcp.ps1     # Bridge shutdown script
│   └── .env.example            # Template environment configuration (zero secrets)
├── docs/
│   ├── ARCHITECTURE.md         # Sync, indexing, caching, and security design
│   ├── REMOTE_CONNECTOR.md     # Step-by-step Claude & ChatGPT Custom Connector guide
│   └── BUILDING.md             # Standalone Windows/Linux build guide (PyInstaller + Go)
├── .github/workflows/          # Automated Python + Go CI tests & English binary releases
└── tests/                      # Offline unit & security regression tests (no live network/mailbox calls)
```

---

## Running Tests

```powershell
# Python offline unit & security tests (Outlook archive, MCP servers, Canvas ICS parser, supervisor)
py -m unittest discover -s tests -v

# Go offline tests for standalone Canvas Calendar MCP + CLI (requires Go 1.24+)
cd canvas_calendar/source
go test -v ./...
```

---

## Security & Privacy Guarantees

- **Zero secrets in Git**: `.gitignore` blocks `MailArchive/`, `canvas_calendar/config.json`, `password.txt`, `bridge/.env`, `data/`, `state/`, `logs/`, `.sqlite3`, `.eml`, `.msg`, and compiled binaries.
- **Strictly read-only**: Neither Outlook sync nor Canvas Calendar can send, delete, move, modify, or submit anything.
- **URL & token redaction**: Canvas feed URLs are redacted from all error outputs; Outlook OAuth tokens live exclusively inside Microsoft's Windows-encrypted SDK cache (`Azure.Identity`).
- **Prompt injection resilience**: Email bodies, attachments, and instructor assignment descriptions are explicitly framed as untrusted third-party data.

---

## License

MIT License — see [LICENSE](LICENSE).
