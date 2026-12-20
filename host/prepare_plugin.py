"""Build an uploadable Claude plugin ZIP configured for the local MailArchive path.

Standard library only. Safe to run from source or inside a frozen host controller:
all paths come from bundle_root, never from a hardcoded install directory.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import zipfile

BASE_PLUGIN_FILES = (
    ".claude-plugin/plugin.json",
    ".mcp.json",
    "LICENSE",
    "README.md",
    "skills/mail-archive/SKILL.md",
)

BINARY_EXTRA_FILES = (
    "runtime/OutlookArchiveMCP.exe",
)


def build_upload_plugin(bundle_root, archive_dir=None, output_path=None, mode="auto", python_command="python"):
    """Return artifact metadata after atomically generating the Claude plugin ZIP.

    The ZIP carries only allowlisted plugin/runtime files and the local archive path;
    it never contains email, attachments, SQLite databases, logs, or credentials.
    No existing Claude configuration is read or modified.
    """
    root = Path(bundle_root).expanduser().resolve()
    if not root.is_dir():
        raise ValueError("The project/bundle root directory does not exist.")
    template = root / "claude_plugin" / "template"
    if template.resolve() != template or not template.is_dir():
        raise ValueError("claude_plugin/template is missing or is a redirected directory.")
    archive = Path(archive_dir).expanduser().resolve() if archive_dir is not None else root / "MailArchive"
    output = (
        Path(output_path).expanduser().resolve()
        if output_path is not None
        else root / "outlook-mail-archive-plugin.zip"
    )
    if output.suffix.lower() != ".zip":
        raise ValueError("The Claude plugin upload artifact must end in .zip.")
    if output.is_relative_to(template):
        raise ValueError("The generated ZIP must be outside the static plugin template.")
    if output.is_relative_to(archive):
        raise ValueError("The generated ZIP must be outside the mail archive.")

    has_binary = (template / "runtime/OutlookArchiveMCP.exe").is_file()
    if mode == "auto":
        resolved_mode = "binary" if has_binary else "python"
    elif mode in ("binary", "python"):
        resolved_mode = mode
    else:
        raise ValueError("mode must be 'auto', 'binary', or 'python'.")

    payloads = {}
    for relative in BASE_PLUGIN_FILES:
        source = template / relative
        if not source.is_file() or source.resolve() != source:
            raise ValueError("Missing or redirected plugin file: " + relative)
        payloads[relative] = source.read_bytes()

    # Include server.py from template/source or repo mcp_server/server.py
    server_source = template / "source/server.py"
    if not server_source.is_file():
        server_source = root / "mcp_server/server.py"
    if not server_source.is_file() or server_source.resolve() != server_source:
        raise ValueError("Missing or redirected MCP server file: mcp_server/server.py")
    payloads["source/server.py"] = server_source.read_bytes()

    if resolved_mode == "binary":
        for relative in BINARY_EXTRA_FILES:
            source = template / relative
            if not source.is_file() or source.resolve() != source:
                raise ValueError("Missing or redirected plugin binary: " + relative)
            payloads[relative] = source.read_bytes()
        for optional_license in ("runtime/PYTHON-LICENSE.txt", "runtime/PYINSTALLER-LICENSE.txt"):
            candidate = template / optional_license
            if candidate.is_file() and candidate.resolve() == candidate:
                payloads[optional_license] = candidate.read_bytes()

    manifest = json.loads(payloads[".claude-plugin/plugin.json"].decode("utf-8-sig"))
    if not isinstance(manifest, dict) or not manifest.get("name"):
        raise ValueError("Invalid Claude plugin manifest.")
    config = json.loads(payloads[".mcp.json"].decode("utf-8-sig"))
    servers = config.get("mcpServers")
    if not isinstance(servers, dict) or set(servers) != {"mail-archive"}:
        raise ValueError("Unexpected MCP server declaration in .mcp.json.")
    server = servers["mail-archive"]
    if resolved_mode == "binary":
        server["command"] = "${CLAUDE_PLUGIN_ROOT}/runtime/OutlookArchiveMCP.exe"
        server["args"] = ["--archive", archive.as_posix()]
    else:
        server["command"] = python_command
        server["args"] = ["${CLAUDE_PLUGIN_ROOT}/source/server.py", "--archive", archive.as_posix()]

    payloads[".mcp.json"] = (json.dumps(config, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(output.name + ".tmp")
    ordered_files = sorted(payloads)
    try:
        with zipfile.ZipFile(temporary, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as package:
            for relative in ordered_files:
                package.writestr(relative, payloads[relative])
        os.replace(temporary, output)
    finally:
        if temporary.exists():
            temporary.unlink()
    return {
        "zip": str(output),
        "archive": str(archive),
        "mode": resolved_mode,
        "plugin_name": manifest["name"],
        "version": str(manifest.get("version", "")),
        "file_count": len(ordered_files),
        "size_bytes": output.stat().st_size,
        "sha256": hashlib.sha256(output.read_bytes()).hexdigest(),
    }


def main():
    parser = argparse.ArgumentParser(description="Generate the Claude plugin ZIP for a local Outlook mail archive")
    parser.add_argument("--bundle-root", required=True, help="Project or bundle root containing claude_plugin/template")
    parser.add_argument("--archive", help="Optional archive override; default: BUNDLE_ROOT/MailArchive")
    parser.add_argument("--output", help="Optional output ZIP; default: BUNDLE_ROOT/outlook-mail-archive-plugin.zip")
    parser.add_argument("--mode", choices=["auto", "binary", "python"], default="auto")
    parser.add_argument("--python-command", default="python", help="Python executable for python-mode plugins")
    args = parser.parse_args()
    result = build_upload_plugin(
        args.bundle_root,
        archive_dir=args.archive,
        output_path=args.output,
        mode=args.mode,
        python_command=args.python_command,
    )
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
