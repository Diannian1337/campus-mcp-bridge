"""Offline unit tests for host/prepare_plugin.py."""
from __future__ import annotations

import importlib.util
import json
from pathlib import Path
import shutil
import tempfile
import unittest
import zipfile

REPO_ROOT = Path(__file__).resolve().parent.parent
HOST_DIR = REPO_ROOT / "host"
spec = importlib.util.spec_from_file_location("prepare_plugin", HOST_DIR / "prepare_plugin.py")
prepare_plugin = importlib.util.module_from_spec(spec)
spec.loader.exec_module(prepare_plugin)


class PreparePluginTests(unittest.TestCase):
    def test_build_python_mode_plugin(self):
        with tempfile.TemporaryDirectory(prefix="plugin-out with spaces ") as tmp:
            out_zip = Path(tmp) / "outlook-mail-archive-plugin.zip"
            archive_dir = Path(tmp) / "My Mail Archive"
            artifact = prepare_plugin.build_upload_plugin(
                REPO_ROOT, archive_dir=archive_dir, output_path=out_zip, mode="python"
            )
            self.assertEqual(artifact["mode"], "python")
            self.assertEqual(artifact["plugin_name"], "outlook-mail-archive")
            self.assertTrue(out_zip.is_file())
            with zipfile.ZipFile(out_zip) as zf:
                names = set(zf.namelist())
                self.assertIn(".claude-plugin/plugin.json", names)
                self.assertIn(".mcp.json", names)
                self.assertIn("source/server.py", names)
                self.assertIn("skills/mail-archive/SKILL.md", names)
                mcp = json.loads(zf.read(".mcp.json").decode("utf-8"))
                srv = mcp["mcpServers"]["mail-archive"]
                self.assertEqual(srv["command"], "python")
                self.assertEqual(srv["args"], ["${CLAUDE_PLUGIN_ROOT}/source/server.py", "--archive", archive_dir.resolve().as_posix()])

    def test_build_binary_mode_plugin_with_synthetic_exe(self):
        with tempfile.TemporaryDirectory(prefix="plugin-binary-bundle-") as tmp:
            bundle = Path(tmp)
            shutil.copytree(REPO_ROOT / "claude_plugin", bundle / "claude_plugin")
            shutil.copytree(REPO_ROOT / "mcp_server", bundle / "mcp_server")
            runtime = bundle / "claude_plugin/template/runtime"
            runtime.mkdir(parents=True)
            (runtime / "OutlookArchiveMCP.exe").write_bytes(b"MZ-synthetic-binary")
            out_zip = bundle / "built-plugin.zip"
            artifact = prepare_plugin.build_upload_plugin(bundle, output_path=out_zip, mode="auto")
            self.assertEqual(artifact["mode"], "binary")
            with zipfile.ZipFile(out_zip) as zf:
                self.assertIn("runtime/OutlookArchiveMCP.exe", zf.namelist())
                mcp = json.loads(zf.read(".mcp.json").decode("utf-8"))
                srv = mcp["mcpServers"]["mail-archive"]
                self.assertEqual(srv["command"], "${CLAUDE_PLUGIN_ROOT}/runtime/OutlookArchiveMCP.exe")
                self.assertEqual(srv["args"], ["--archive", (bundle / "MailArchive").resolve().as_posix()])


if __name__ == "__main__":
    unittest.main(verbosity=2)
