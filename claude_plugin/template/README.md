# Outlook Local Mail Archive - Claude Plugin

## Installation

1. Generate the configured plugin ZIP from the repository root:
   ```powershell
   py host/prepare_plugin.py --bundle-root .
   ```
2. In Claude Desktop / Cowork or Claude Code, open **Customize -> Plugins** and upload the generated `outlook-mail-archive-plugin.zip`.
3. Ask Claude to check `archive_status` and search recent coursework, deadlines, or announcements.

## Capabilities & Boundaries

- Provides 5 read-only MCP tools: `archive_status`, `search_mail`, `read_mail`, `list_attachments`, and `read_attachment`.
- Reads only the configured local `MailArchive/` directory (`search.sqlite3` and indexed message files).
- Strictly read-only: never signs in, refreshes, sends, moves, or deletes mail, and never executes attachments.
- Plain-text attachments are capped at 256 KiB; binary/PDF/Office attachments return metadata only.
- Email content returned to the AI client enters the active AI conversation; the MCP server itself contains no network client.
- If you move the `MailArchive/` directory, regenerate and re-upload the plugin ZIP.

## Validation

When validating an unpacked plugin directory with Claude Code:

```bash
claude plugin validate <plugin-directory> --strict
```
