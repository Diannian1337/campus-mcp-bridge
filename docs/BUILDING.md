# Building Standalone Executables (Optional)

`campus-mcp-bridge` runs directly from Python source with zero third-party `pip` dependencies.
If you want standalone binaries (for portable Windows host bundles or local Claude plugins), build them as shown below — or download prebuilt Canvas binaries directly from **GitHub Releases**.

---

## 1. Canvas Calendar Go Binaries (Windows MCP + Linux CLI)

Requires Go 1.24+ (uses Go standard library only):

```bash
cd canvas_calendar/source

# Windows x64 MCP server + CLI
CGO_ENABLED=0 GOOS=windows GOARCH=amd64 go build -trimpath -ldflags "-s -w" -o ../runtime/CanvasCalendarMCP.exe .

# Linux x64 CLI (for cloud session fallback)
CGO_ENABLED=0 GOOS=linux GOARCH=amd64 go build -trimpath -ldflags "-s -w" -o ../runtime/canvas-calendar-linux .
```

> Pushing a `v*` Git tag triggers `.github/workflows/release.yml`, which automatically runs `go test`, compiles both binaries, packages `canvas-calendar-release-<tag>.zip`, and attaches them to a GitHub Release.

---

## 2. Outlook Python Binaries (Windows x64 via PyInstaller)

Requires Python 3.11+ (x64 with Tk) and PyInstaller (`py -m pip install pyinstaller`). Run from the repository root:

```powershell
# Standalone read-only Outlook MCP server
py -m PyInstaller --onefile --clean --name OutlookArchiveMCP mcp_server/server.py

# Unified Outlook + Canvas MCP server
py -m PyInstaller --onefile --clean --paths mcp_server --name CampusMCPServer mcp_server/unified_server.py

# Outlook exporter GUI/CLI
py -m PyInstaller --onefile --windowed --clean --paths outlook --name OutlookMailArchive outlook/app.py

# Sync host control panel & supervisor daemon
py -m PyInstaller --onefile --windowed --clean --paths host --name MailSyncHost host/mail_sync_host.py
```

Copy `dist/OutlookArchiveMCP.exe` into `claude_plugin/template/runtime/` before running `host/prepare_plugin.py` if you want a self-contained binary Claude plugin that requires no Python on the client machine.

---

## 3. Optional: Portable PowerShell 7 Runtime

1. Download the official Windows x64 PowerShell 7 ZIP release and extract it to `runtime/powershell/`.
2. Copy `outlook/runtime.example.json` to `outlook/runtime.json`.
3. Run `py outlook/setup_graph.py` to populate `outlook/modules/Microsoft.Graph.Authentication/2.41.2/`.
4. Verify with `py host/mail_sync_host.py --self-check` (or `MailSyncHost.exe --self-check`).
