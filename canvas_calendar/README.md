# Canvas Assignment Calendar (Read-Only MCP Server & CLI)

Let your personal AI agents (**Claude** and **ChatGPT**) read your Canvas LMS assignments, quiz deadlines, assignment descriptions, and course schedules in near real time.

Data is fetched strictly read-only from your private Canvas **Calendar Feed** (`.ics`) URL -- **no Canvas password, no Duo 2FA, and no Canvas API token required.**

## Capabilities

| Tool | Purpose |
| --- | --- |
| `upcoming_deadlines` | List upcoming assignments, quizzes, and course events for the next N days (filterable by course). |
| `search_events` | Search assignments and events (including past items) by keywords, course, and date range. |
| `get_event` | Read the full assignment description, deadline, and direct Canvas link for a specific event ID. |
| `list_courses` | Summarize all courses in the feed, total/upcoming item counts, and the next upcoming deadline per course. |
| `search` / `fetch` | OpenAI ChatGPT Deep Research & Custom Connector compatible search/fetch interface over the calendar feed. |

**Read-only scope**: Canvas ICS feeds do not expose submission status, grades, announcements, or discussions, and this tool can never submit assignments or modify Canvas data.

## How It Runs

- **Unified Remote Connector (Claude & ChatGPT Web/Mobile)**: Run `bridge/start_remote_mcp.ps1 -Mode unified` (or `-Mode canvas`) from the repository root to expose `/mcp` over HTTPS via `mcp-auth-proxy`.
- **Standalone Local Claude Plugin (Windows Desktop)**: Build `runtime/CanvasCalendarMCP.exe` (or download from GitHub Releases) and upload the plugin folder/ZIP in Claude Desktop / Cowork / Claude Code.
- **Linux CLI Fallback (Cloud Sessions)**: Use `runtime/canvas-calendar-linux` (or `go run ./source`) with subcommands `upcoming`, `search`, `event`, and `courses`.

The feed is cached and refreshed at most once every 5 minutes. If a live refresh fails, the server falls back to the last good cache and flags the response as stale.

## Configuring Your Calendar Feed URL

1. In Canvas LMS, open **Calendar** and click **Calendar Feed** at the bottom of the right sidebar. Copy the `.ics` URL.
2. Copy `config.example.json` to `config.json` and paste your URL into `feed_url` (and set your IANA `timezone`, e.g., `America/New_York`, `America/Los_Angeles`, `Europe/London`).
3. Alternatively, set the `CANVAS_ICS_URL` environment variable (or pass `--feed`).

**Privacy notice**: Anyone with your Canvas Calendar Feed URL can read your assignment titles and due dates:
- Never commit `config.json` (it is listed in `.gitignore`).
- Never paste your feed URL into issues, screenshots, or chat transcripts.
- All error messages automatically redact `feed_url`.
- If the feed returns HTTP 400/401/403/404, regenerate/copy a fresh Calendar Feed link from Canvas and update `config.json`.

## Building Standalone Binaries (Go 1.24+, Stdlib Only)

Prebuilt binaries are published on GitHub Releases rather than committed to Git. To compile them yourself:

```bash
cd canvas_calendar/source
CGO_ENABLED=0 GOOS=windows GOARCH=amd64 go build -trimpath -ldflags "-s -w" -o ../runtime/CanvasCalendarMCP.exe .
CGO_ENABLED=0 GOOS=linux   GOARCH=amd64 go build -trimpath -ldflags "-s -w" -o ../runtime/canvas-calendar-linux .
```

See `runtime/GO-LICENSE.txt` for the Go standard library license.
