# Claude Local Plugin Builder

Use `host/prepare_plugin.py` (or the **Build Claude Plugin** button in the Control Panel) to generate an uploadable `outlook-mail-archive-plugin.zip` pointing at your local `MailArchive/` directory.

```powershell
py host/prepare_plugin.py --bundle-root .
```

## Modes

- **Python mode (default for source checkouts)**: Packages `source/server.py` and configures `.mcp.json` to launch `python ${CLAUDE_PLUGIN_ROOT}/source/server.py --archive <path>`.
- **Binary mode (optional)**: If you build `OutlookArchiveMCP.exe` via PyInstaller (see `docs/BUILDING.md`) and place it in `claude_plugin/template/runtime/OutlookArchiveMCP.exe`, `prepare_plugin.py` automatically packages a self-contained binary plugin requiring no local Python installation.

## Security & Scope

- Do not upload `claude_plugin/template/` directly; it is a static template.
- The generated ZIP contains only plugin metadata, skill instructions, and the read-only MCP server code/binary plus the path to your local archive. It **never** bundles emails, attachments, SQLite databases, logs, or credentials.
- If you move your `MailArchive/` folder to a new path, regenerate and re-upload the plugin ZIP.
