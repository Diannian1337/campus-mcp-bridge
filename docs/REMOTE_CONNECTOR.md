# Connecting Remote Personal AI Agents (Custom MCP Connector Guide)

While local desktop AI apps (like Claude Desktop or Claude Code) can talk directly to `mcp_server/server.py` over stdio, web and mobile personal AI agents require an authenticated HTTPS **Streamable HTTP / MCP** endpoint.

`bridge/start_remote_mcp.ps1` bridges the local read-only stdio MCP server to HTTPS using **`mcp-auth-proxy`** plus an HTTPS tunnel (such as **`ngrok`** or **Cloudflare Tunnel**).

---

## Prerequisites

1. **Outlook sync working locally**: Ensure `MailArchive/search.sqlite3` exists and `host/mail_sync_host.py` is running.
2. **Install `mcp-auth-proxy`**: Download a release binary from [`sigbit/mcp-auth-proxy`](https://github.com/sigbit/mcp-auth-proxy) and either place it on your `PATH` or reference its path via `MCP_PROXY_EXE` in `bridge/.env`.
3. **Choose an HTTPS tunnel**:
   - **Option A — `ngrok`**: Install [`ngrok`](https://ngrok.com/), authenticate with `ngrok config add-authtoken <token>`, and claim a static dev domain (free tier provides one static domain).
   - **Option B — Cloudflare Tunnel (`cloudflared`) / Tailscale Funnel / Caddy**: Pass `-NoTunnel` to `start_remote_mcp.ps1` and point your own reverse proxy/tunnel at `http://127.0.0.1:8080`.

---

## Step-by-Step Setup (ngrok)

### 1. Create a Strong Access Password

Create `password.txt` in the repository root (already listed in `.gitignore`):

```powershell
# Example: generate a random 24-character password and save it to password.txt
-join ((48..57 + 65..90 + 97..122) | Get-Random -Count 24 | ForEach-Object { [char]$_ }) |
    Set-Content -Path .\password.txt -Encoding UTF8 -NoNewline
```

Keep this password safe — you will enter it once when authorizing your personal AI agent's custom connector.

### 2. Configure `bridge/.env`

Copy the template:

```powershell
Copy-Item .\bridge\.env.example .\bridge\.env
```

Edit `bridge/.env`:

```ini
MCP_EXTERNAL_URL=https://your-static-domain.ngrok-free.app
MCP_LISTEN_ADDR=127.0.0.1:8080
```

### 3. Start the Bridge

```powershell
.\bridge\start_remote_mcp.ps1
```

You will see output similar to:

```text
mcp-auth-proxy PID: 12345
ngrok PID:          12346
MCP Connector URL:  https://your-static-domain.ngrok-free.app/mcp
To stop:            .\bridge\stop_remote_mcp.ps1
```

### 4. Register as a Custom Connector in Your Personal AI Agent

1. Open your AI platform's **Connectors / MCP Servers / Integrations** settings (e.g., Claude Custom Connectors or any OAuth-capable MCP client).
2. Add a new remote MCP server with URL:
   ```text
   https://your-static-domain.ngrok-free.app/mcp
   ```
3. Complete the browser OAuth/password login prompt served by `mcp-auth-proxy` using the password from `password.txt`.
4. Test the connection by asking your agent:
   > *"Call `archive_status` and tell me how many emails are indexed and when the last live sync ran."*

### 5. Stopping the Bridge

```powershell
.\bridge\stop_remote_mcp.ps1
```

---

## Using Cloudflare Tunnel or Tailscale Funnel Instead of ngrok

1. Start `mcp-auth-proxy` without launching `ngrok`:
   ```powershell
   .\bridge\start_remote_mcp.ps1 -ExternalUrl "https://mail-mcp.yourdomain.com" -NoTunnel
   ```
2. Forward your tunnel to `http://127.0.0.1:8080`:
   - **Cloudflare Tunnel**: `cloudflared tunnel run` with ingress pointing `mail-mcp.yourdomain.com` -> `http://127.0.0.1:8080`.
   - **Tailscale Funnel**: `tailscale funnel 8080` (set `MCP_EXTERNAL_URL` to your `https://<machine>.<tailnet>.ts.net` URL).

---

## Security Considerations

- **Localhost binding**: Keep `MCP_LISTEN_ADDR=127.0.0.1:8080` so the proxy is never directly exposed on your LAN without TLS.
- **Process list visibility**: `mcp-auth-proxy` takes `--password` via command-line arguments; only run it on a trusted personal computer where other untrusted local users do not have process inspection access.
- **Read-only blast radius**: Even if a remote client is granted access, `mcp_server/server.py` has zero write capability against your Outlook mailbox and cannot access files outside `MailArchive/`.
- **Keep your host awake**: For continuous real-time updates while you are away from your desk, configure Windows power settings to prevent sleep while plugged in.
