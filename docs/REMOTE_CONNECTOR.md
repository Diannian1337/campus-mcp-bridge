# Connecting Claude & ChatGPT Personal Agents (Custom MCP Connectors)

`campus-mcp-bridge` is designed to work smoothly with **both Claude and ChatGPT** personal AI agents — locally via stdio plugins or remotely via authenticated HTTPS Streamable HTTP `/mcp` connectors.

Both **Claude Custom Connectors** and **ChatGPT Custom MCP Connectors** require:
1. A public **HTTPS** endpoint speaking MCP **Streamable HTTP** (typically `/mcp`).
2. **OAuth 2.1 with PKCE** authentication (neither ChatGPT nor Claude web/mobile accepts raw static API-key headers for standard custom connectors).
3. Clear **tool schemas and read-only annotations** (`readOnlyHint: true`, `destructiveHint: false`, `idempotentHint: true`).

Wrapping our stdio MCP server with [`mcp-auth-proxy`](https://github.com/sigbit/mcp-auth-proxy) satisfies all OAuth 2.1, PKCE, RFC 9728 Protected Resource Metadata, RFC 8414 Authorization Server Metadata, and Dynamic Client Registration (DCR) requirements automatically for both platforms.

---

## Prerequisites

1. **Data sources ready**:
   - **Outlook**: Run `host/mail_sync_host.py` so `MailArchive/search.sqlite3` is populated and updating every ~30 seconds.
   - **Canvas Calendar**: Copy `canvas_calendar/config.example.json` to `canvas_calendar/config.json` and paste your Canvas Calendar Feed URL (`feed_url`).
   - *(You can use Outlook only, Canvas only, or both together in `unified` mode!)*
2. **Install `mcp-auth-proxy`**: Download a Windows release binary from [`sigbit/mcp-auth-proxy`](https://github.com/sigbit/mcp-auth-proxy) and place it on `PATH` (or configure `MCP_PROXY_EXE` in `bridge/.env`).
3. **Choose an HTTPS tunnel**:
   - **ngrok** *(simplest)*: Free tier includes one static domain (`https://your-name.ngrok-free.app`), which is enough for **both Outlook and Canvas simultaneously** when using `-Mode unified`.
   - **Cloudflare Tunnel (`cloudflared`)** / **Tailscale Funnel** / **Caddy**: Pass `-NoTunnel` to `start_remote_mcp.ps1` and forward your tunnel to `http://127.0.0.1:8080`.

---

## Step 1: Start the Unified Local MCP Bridge

### 1. Create a Strong Access Password

Create `password.txt` in the repository root (gitignored):

```powershell
-join ((48..57 + 65..90 + 97..122) | Get-Random -Count 24 | ForEach-Object { [char]$_ }) |
    Set-Content -Path .\password.txt -Encoding UTF8 -NoNewline
```

### 2. Configure `bridge/.env`

```powershell
Copy-Item .\bridge\.env.example .\bridge\.env
```

Edit `bridge/.env`:

```ini
MCP_BRIDGE_MODE=unified
MCP_EXTERNAL_URL=https://your-static-domain.ngrok-free.app
MCP_LISTEN_ADDR=127.0.0.1:8080
```

> Want to expose only Outlook or only Canvas? Set `MCP_BRIDGE_MODE=outlook` or `MCP_BRIDGE_MODE=canvas` (or pass `-Mode outlook` / `-Mode canvas`).

### 3. Launch the Bridge

```powershell
.\bridge\start_remote_mcp.ps1
```

Expected output:

```text
Bridge Mode:        unified
mcp-auth-proxy PID: 12345
ngrok PID:          12346
MCP Connector URL:  https://your-static-domain.ngrok-free.app/mcp
Compatible with:    Claude Custom Connectors & ChatGPT Custom MCP Connectors
To stop:            .\bridge\stop_remote_mcp.ps1
```

---

## Step 2A: Connect to **Claude** (Web, Mobile & Desktop)

### Option 1: Remote Custom Connector (Works on Web, Mobile & Desktop)

1. Open Claude and navigate to **Settings / Customize -> Connectors -> Add custom connector**.
2. Name the connector (e.g., `Campus Mail & Canvas`) and set the remote MCP server URL to:
   ```text
   https://your-static-domain.ngrok-free.app/mcp
   ```
3. Click **Connect**. Claude performs OAuth 2.1 + PKCE discovery against `mcp-auth-proxy` and opens your browser login page.
4. Enter the password from `password.txt` to authorize the connector.
5. Verify in a new chat:
   > *"Call `archive_status` and `list_courses` to confirm both Outlook mail and Canvas deadlines are connected."*

### Option 2: Local Claude Plugins (Zero Remote Exposure, Desktop / Cowork / Claude Code)

- **Outlook Local Plugin**:
  ```powershell
  py host/prepare_plugin.py --bundle-root .
  ```
  Upload `outlook-mail-archive-plugin.zip` via **Customize -> Plugins**.
- **Canvas Local Plugin**:
  1. Download `CanvasCalendarMCP.exe` (and optional `canvas-calendar-linux`) from GitHub Releases into `canvas_calendar/runtime/` (or build with Go).
  2. Ensure `canvas_calendar/config.json` contains your feed URL.
  3. Zip the `canvas_calendar/` folder and upload it via **Customize -> Plugins**.

---

## Step 2B: Connect to **ChatGPT** (Custom MCP Connectors / Developer Mode / Deep Research)

1. Open ChatGPT **Settings -> Apps & Connectors** (enable **Developer Mode** under Advanced Settings if your plan exposes custom MCP connectors there).
2. Click **Create / Add Custom MCP Connector**:
   - **Name**: `Campus Mail & Canvas`
   - **MCP Server URL**: `https://your-static-domain.ngrok-free.app/mcp`
   - **Authentication**: `OAuth` (handled automatically by `mcp-auth-proxy` via OAuth 2.1 + PKCE; leave Client ID / Secret blank so Dynamic Client Registration is used).
3. Click **Create / Connect** and sign in with the password from `password.txt`.
4. ChatGPT inspects `tools/list`, sees `readOnlyHint: true` on every tool, and enables:
   - **Full domain tools**: `archive_status`, `search_mail`, `read_mail`, `list_attachments`, `read_attachment`, `upcoming_deadlines`, `search_events`, `get_event`, `list_courses`.
   - **ChatGPT Deep Research / Connector tools**: `search` and `fetch` across both Outlook emails (`mail:...`) and Canvas assignments (`canvas:...`).
5. Test in a ChatGPT conversation with your connector enabled:
   > *"Check my upcoming Canvas deadlines for the next 7 days and search my Outlook inbox for any related professor announcements."*

---

## Alternative Tunnels (Without ngrok)

Start `mcp-auth-proxy` locally with `-NoTunnel`:

```powershell
.\bridge\start_remote_mcp.ps1 -Mode unified -ExternalUrl "https://campus-mcp.yourdomain.com" -NoTunnel
```

Then route HTTPS traffic to `http://127.0.0.1:8080`:

- **Cloudflare Tunnel**: Point your tunnel ingress hostname (`campus-mcp.yourdomain.com`) to `http://127.0.0.1:8080`.
- **Tailscale Funnel**: Run `tailscale funnel 8080` and set `MCP_EXTERNAL_URL` to your `https://<node>.<tailnet>.ts.net` URL.

---

## Stopping & Troubleshooting

- **Stop the bridge**:
  ```powershell
  .\bridge\stop_remote_mcp.ps1
  ```
- **Auth expired or password changed**: Clear `data/` after stopping the bridge, restart `start_remote_mcp.ps1`, and click **Reconnect** in Claude or ChatGPT.
- **Canvas says HTTP 400/401/403/404**: Your Canvas Calendar Feed token was rotated — copy a fresh link from Canvas **Calendar -> Calendar Feed** into `canvas_calendar/config.json`.
- **Keep your Windows host awake**: Disable automatic sleep while plugged in so your background Outlook sync (~30s) and remote MCP bridge stay online when you query from mobile or campus.
