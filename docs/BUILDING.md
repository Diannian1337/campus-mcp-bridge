# Building Standalone Windows Executables (Optional)

`outlook-mcp-bridge` runs directly from Python source with zero third-party `pip` dependencies.
If you want to package self-contained `.exe` binaries for portable deployment (matching the standalone host bundle layout), you can compile them on Windows x64 with **PyInstaller**.

---

## Prerequisites

- Python 3.11+ (x64, with Tk support installed)
- PyInstaller (`py -m pip install pyinstaller`)

---

## Build Commands

Run from the repository root:

### 1. Build the Read-Only MCP Server (`OutlookArchiveMCP.exe`)

```powershell
py -m PyInstaller --onefile --clean --name OutlookArchiveMCP mcp_server/server.py
```

Copy `dist/OutlookArchiveMCP.exe` to:
- Repository root (for `bridge/start_remote_mcp.ps1`), and/or
- `claude_plugin/template/runtime/OutlookArchiveMCP.exe` (so `host/prepare_plugin.py` automatically packages a self-contained binary Claude plugin that requires no Python on the client).

### 2. Build the Outlook Exporter (`OutlookMailArchive.exe`)

```powershell
py -m PyInstaller --onefile --windowed --clean --paths outlook --name OutlookMailArchive outlook/app.py
```

Copy `dist/OutlookMailArchive.exe` into `outlook/`.

### 3. Build the Sync Host Control Panel (`MailSyncHost.exe`)

```powershell
py -m PyInstaller --onefile --windowed --clean --paths host --name MailSyncHost host/mail_sync_host.py
```

Copy `dist/MailSyncHost.exe` into the repository root.

---

## Optional: Bundling Portable PowerShell 7

If deploying onto a Windows machine without PowerShell 7 installed:

1. Download the official Windows x64 ZIP distribution of PowerShell 7 from [PowerShell/PowerShell releases](https://github.com/PowerShell/PowerShell/releases) and extract it to `runtime/powershell/`.
2. Copy `outlook/runtime.example.json` to `outlook/runtime.json`.
3. Run `py outlook/setup_graph.py` once to populate `outlook/modules/Microsoft.Graph.Authentication/2.41.2/`.
4. Run `MailSyncHost.exe --self-check` to verify the complete portable runtime offline.
