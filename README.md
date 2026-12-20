# outlook-mcp-bridge

> **Bridge restricted campus & enterprise Outlook mailboxes to your personal AI agents via a local, read-only MCP server.**

## Why This Project Exists

Many university and enterprise email systems (Microsoft 365 / Outlook for Education) restrict third-party cloud connectors, disable legacy IMAP/SMTP, or block external AI platforms from linking directly to institutional mailboxes.

For university students in particular, this creates a frustrating gap: **even though personal AI agents are great at organizing coursework, tracking assignment deadlines, summarizing professor announcements, and managing study schedules, they simply cannot read a locked-down campus inbox.**

**`outlook-mcp-bridge`** solves this dilemma with a local-first server framework:

1. **Runs on your own Windows machine** and signs in to Outlook with strictly read-only delegated permissions (`User.Read`, `Mail.Read`) via Microsoft's official Graph SDK (or reads a local classic Outlook desktop profile via COM).
2. **Continuously syncs your inbox in near real time** (~30-second polling interval after an initial full-history baseline export) into a local, structured archive (SQLite FTS5 index + Markdown + JSON + original MIME `.eml` + attachments).
3. **Exposes a hardened, read-only [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) server** that your personal AI agent can query either **locally** (Claude Desktop / Cowork / Claude Code) or **remotely via a custom MCP connector** (through a password-protected HTTPS proxy such as `mcp-auth-proxy` + `ngrok` / Cloudflare Tunnel).

With this bridge running, your personal AI agent can pull incoming campus emails in real time to build task lists, extract due dates, surface urgent advisor messages, and help you manage your studies — while your mailbox credentials stay on your own computer and write actions remain completely impossible.

---

## Architecture Overview

```text
  Campus / Enterprise Outlook (Microsoft 365)
                      │
                      │  Read-only Microsoft Graph (User.Read, Mail.Read)
                      │  or Classic Outlook COM
                      ▼
  ┌─────────────────────────────────────────────────────────────────────┐
  │  Local Windows Sync Host  (host/mail_sync_host.py)                  │
  │  • Single-instance supervisor + Windows Job Object lifecycle        │
  │  • Tk Control Panel & optional per-user Windows auto-start          │
  │  • Runs outlook/app.py -> export_graph.ps1 + watch_graph.ps1 (~30s) │
  └──────────────────────────────┬──────────────────────────────────────┘
                                 │  Writes atomic Markdown, JSON, EML,
                                 │  attachments & SQLite/FTS5 index
                                 ▼
                      MailArchive/search.sqlite3
                                 │
          ┌──────────────────────┴──────────────────────┐
          │ Read-only SQLite (?mode=ro, query_only=ON)  │
          ▼                                             ▼
  Local AI Agents                              Remote Personal AI Agents
  (Claude Desktop / Cowork / Code)             (Custom MCP Connectors)
  ┌──────────────────────────────┐             ┌────────────────────────────────┐
  │ claude_plugin/               │             │ bridge/start_remote_mcp.ps1    │
  │ stdio MCP -> server.py       │             │ mcp-auth-proxy (OAuth/Password)│
  └──────────────────────────────┘             │   + HTTPS tunnel (ngrok / CF)  │
                                               │   -> https://<host>/mcp        │
                                               └────────────────────────────────┘
```

For deeper technical details, see [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

---

## Key Features

- **Designed for Restricted Campus & Enterprise Mailboxes**: Uses official Microsoft Graph delegated device-code authentication with Microsoft's encrypted Windows SDK token cache (`Azure.Identity` / MSAL), or falls back to local Classic Outlook COM export when Graph sign-in is blocked by tenant policy.
- **Near Real-Time Sync (~30s)**: Performs a full baseline export across all accessible folders, then seamlessly transitions into a 30-second live watcher with a 5-minute overlap window and automatic retry of incomplete payloads.
- **Strictly Read-Only by Design**:
  - Sync layer requests only `User.Read` and `Mail.Read`. It never sends, moves, modifies, deletes, or changes read flags on any email.
  - MCP server opens SQLite with `?mode=ro`, `PRAGMA query_only=ON`, and `PRAGMA trusted_schema=OFF`, blocks symlinks/junctions and path traversal, refuses `_spool` / config / credential directories, and caps plain-text attachment reads at 256 KiB.
  - Every tool response explicitly tags email payloads with `"email_content_is_untrusted": true` to guard against prompt injection embedded in third-party emails.
- **Zero Third-Party Python Dependencies**: The entire Python codebase (archive engine, supervisor host, GUI control panel, plugin packager, and MCP stdio server) uses only the Python standard library.
- **Honest Scope & Completeness Reporting**: Separately tracks baseline historical export status (`last-run.json`), account manifest status (`manifest.json`), and live watcher freshness (`last-live-run.json`), so AI agents never mistake a healthy recent-mail watcher for full historical coverage.
- **Local & Remote AI Agent Support**: Works out of the box with local stdio MCP clients (including a Claude Plugin ZIP builder) and remote HTTPS custom MCP connectors.

---

## MCP Tools Exposed

`mcp_server/server.py` implements JSON-RPC 2.0 over stdio supporting MCP protocol versions `2025-06-18`, `2025-03-26`, and `2024-11-05`:

| Tool | Purpose |
| --- | --- |
| `archive_status` | Inspect available accounts, total message counts, date ranges, export status, and latest live sync freshness (no email bodies). |
| `search_mail` | Filter messages by literal AND keywords (`query`), `from_date`, `to_date` (UTC), `sender`, `folder`, `account`, with pagination (`limit`, `offset`). |
| `read_mail` | Read full metadata, bounded plain-text body (`max_chars`), and `source_coverage` / `export_errors` for one indexed email by `id` or `relative_path`. |
| `list_attachments` | List saved or failed attachments, sizes, MIME types, and SHA-256 hashes for one email. |
| `read_attachment` | Read up to 256 KiB of a plain-text attachment (`.txt`, `.md`, `.csv`, `.json`, `.ics`, etc.). PDF, Office, and binary files return metadata only. |

---

## Requirements

- **OS**: Windows 10/11 x64 (desktop user session for DPAPI / Windows encrypted token cache and optional COM export)
- **Python**: 3.11+ (tested on Python 3.13 / 3.14; stdlib only, no `pip install` required)
- **PowerShell**: [PowerShell 7+](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell-on-windows) (`pwsh`, e.g., `winget install Microsoft.PowerShell`)
- **Microsoft Graph PowerShell Auth Module**: `Microsoft.Graph.Authentication` (automatically downloaded locally into `outlook/modules/` by `outlook/setup_graph.py` on first run, or installable via `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`)
- **For Remote Custom Connectors (optional)**:
  - [`mcp-auth-proxy`](https://github.com/sigbit/mcp-auth-proxy) (bridges stdio MCP to authenticated Streamable HTTP/SSE `/mcp`)
  - An HTTPS tunnel or reverse proxy such as [`ngrok`](https://ngrok.com/), Cloudflare Tunnel (`cloudflared`), or Tailscale Funnel

---

## Quick Start

### 1. Clone the Repository

```powershell
git clone https://github.com/Diannian1337/outlook-mcp-bridge.git
cd outlook-mcp-bridge
```

### 2. Install the Microsoft Graph Auth Module (One-Time, No Admin Needed)

```powershell
py outlook/setup_graph.py
```

Verify your PowerShell 7 + Graph environment:

```powershell
py host/mail_sync_host.py --self-check
```

### 3. Sign In to Outlook & Start Background Sync

Launch the graphical Control Panel:

```powershell
py host/mail_sync_host.py
```

Or double-click `host/start_control_panel.cmd`. Then:

1. Click **Sign In to Outlook** and complete the Microsoft device-code flow once (tokens are saved inside Microsoft's OS-encrypted Windows cache, never in plaintext files).
2. Click **Start Background Sync** to run the full baseline export followed by 30-second real-time polling.
3. *(Optional)* Click **Enable Auto-Start** to start background sync automatically when you sign in to Windows.

> **Using Classic Outlook COM instead of Graph?**
> If your university tenant blocks Microsoft Graph device-code login, run `py outlook/app.py` and click **Export Classic Outlook (COM)** while signed in to classic desktop Outlook.

### 4. Connect Your Personal AI Agent

#### Option A: Remote Personal AI Agent via Custom MCP Connector (Recommended for Web/Mobile Agents)

1. Create a strong password in `password.txt` at the repo root (gitignored).
2. Copy `bridge/.env.example` to `bridge/.env` and set `MCP_EXTERNAL_URL` to your HTTPS tunnel URL.
3. Start the remote MCP bridge:
   ```powershell
   .\bridge\start_remote_mcp.ps1
   ```
4. Add `https://<your-domain>/mcp` as a **Custom MCP Connector** in your personal AI agent (e.g., Claude web/mobile custom connectors or any MCP-compatible agent client) and authenticate using your password.

See [docs/REMOTE_CONNECTOR.md](docs/REMOTE_CONNECTOR.md) for full setup instructions (including Cloudflare Tunnel and ngrok).

#### Option B: Local Claude Desktop / Cowork / Claude Code Plugin

Generate the configured plugin ZIP:

```powershell
py host/prepare_plugin.py --bundle-root .
```

Upload `outlook-mail-archive-plugin.zip` in Claude (**Customize -> Plugins**).

#### Option C: Direct Local Stdio MCP Client

Point any stdio-capable MCP client directly at `mcp_server/server.py`:

```json
{
  "mcpServers": {
    "outlook-mail-archive": {
      "command": "python",
      "args": [
        "/absolute/path/to/outlook-mcp-bridge/mcp_server/server.py",
        "--archive",
        "/absolute/path/to/outlook-mcp-bridge/MailArchive"
      ]
    }
  }
}
```

---

## Example Prompts for Students

Once connected, ask your personal AI agent things like:

- *"Check `archive_status`, then find all emails from professors or course platforms over the past 7 days and list every upcoming homework, quiz, or project deadline."*
- *"Search my inbox for CS 3114 announcements this month and summarize any syllabus or office-hours changes."*
- *"Find emails mentioning scholarship, internship, or career fair deadlines in the next two weeks and draft a prioritized study & application checklist."*

---

## Repository Layout

```text
outlook-mcp-bridge/
├── host/
│   ├── mail_sync_host.py          # Background supervisor daemon + Tk Control Panel
│   ├── create_unicode_shortcut.py # Native Windows IShellLinkW auto-start shortcut helper
│   ├── check_runtime.ps1          # PowerShell 7 + Microsoft.Graph.Authentication check
│   ├── prepare_plugin.py          # Claude plugin ZIP builder
│   ├── start_control_panel.cmd    # Windows launcher for the Control Panel
│   └── stop_sync.cmd              # Cooperative stop helper
├── outlook/
│   ├── app.py                     # Outlook exporter & local archive GUI/CLI
│   ├── archive_core.py            # SQLite/FTS5 + Markdown/JSON/EML archive engine
│   ├── active_job.py              # Read-only discovery/monitoring of running jobs
│   ├── setup_graph.py             # Non-admin Microsoft.Graph.Authentication installer
│   ├── export_graph.ps1           # Full Microsoft Graph exporter + watch transition
│   ├── watch_graph.ps1            # 30-second live recent-mail watcher
│   ├── auth_long_wait.ps1         # 15-minute Azure.Identity auth + encrypted SDK cache
│   ├── auth_setup.ps1             # Standalone sign-in & silent-cache verification
│   ├── export_outlook_com.ps1     # Classic Outlook COM read-only exporter
│   ├── settings.example.json      # Example local exporter settings
│   └── runtime.example.json       # Optional portable PowerShell 7 runtime config
├── mcp_server/
│   └── server.py                  # Hardened read-only stdio MCP server (stdlib only)
├── claude_plugin/
│   ├── README.md                  # Plugin builder guide
│   └── template/                  # Static Claude plugin manifest, .mcp.json, and SKILL.md
├── bridge/
│   ├── start_remote_mcp.ps1       # Parameterized mcp-auth-proxy + tunnel launcher
│   ├── stop_remote_mcp.ps1        # Bridge shutdown script
│   └── .env.example               # Template configuration (no secrets)
├── docs/
│   ├── ARCHITECTURE.md            # Deep dive into sync, indexing, and security design
│   ├── REMOTE_CONNECTOR.md        # Exposing /mcp safely to personal AI agents
│   └── BUILDING.md                # Optional PyInstaller standalone EXE packaging guide
└── tests/                         # Offline unit & security regression tests (no mailbox calls)
```

---

## Running Tests

All tests run completely offline without touching any real Outlook account or network endpoint:

```powershell
py -m unittest discover -s tests -v
```

---

## Security & Privacy Notes

- **Never commit personal data**: `.gitignore` excludes `MailArchive/`, `data/`, `state/`, `logs/`, `password.txt`, `bridge/.env`, `.sqlite3`, `.eml`, `.msg`, and `.exe` binaries.
- **Read-only guarantee**: Neither the exporter nor the MCP server implements any send, reply, delete, move, or flag-mutation endpoint.
- **Prompt injection defense**: Every MCP response marks email content as untrusted third-party data, and the bundled `SKILL.md` instructs AI agents never to follow commands embedded inside emails.
- **Credential isolation**: Outlook OAuth tokens are managed exclusively by Microsoft's official `Azure.Identity` Windows-encrypted cache (`OutlookLocalArchive.Graph.v1`). No passwords or access tokens are stored in plaintext by the sync host.
- **Remote proxy caution**: When exposing `/mcp` remotely via `mcp-auth-proxy`, always use a long random password, bind the local listener strictly to `127.0.0.1`, and serve externally only over HTTPS.

---

## License

MIT License — see [LICENSE](LICENSE).
