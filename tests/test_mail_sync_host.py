"""Offline unit tests for host/mail_sync_host.py (Outlook-only supervisor)."""
from __future__ import annotations

import importlib.util
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import unittest

REPO_ROOT = Path(__file__).resolve().parent.parent
HOST_DIR = REPO_ROOT / "host"
spec = importlib.util.spec_from_file_location("mail_sync_host", HOST_DIR / "mail_sync_host.py")
host = importlib.util.module_from_spec(spec)
spec.loader.exec_module(host)


@unittest.skipUnless(os.name == "nt", "Windows supervisor tests require Windows")
class HostTests(unittest.TestCase):
    def test_lock_duplicate_and_release(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-lock-") as directory:
            root = Path(directory)
            with host.instance_lock(root):
                with self.assertRaises(RuntimeError):
                    with host.instance_lock(root):
                        self.fail("duplicate owner")
            with host.instance_lock(root):
                pass

    def test_auth_pauses_and_network_exit_backs_off(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-worker-") as directory:
            root = Path(directory)
            auth = host.Worker(root, "Outlook", [sys.executable, "-c", "raise SystemExit(3)"])
            auth.tick()
            auth.process.wait(timeout=10)
            auth.tick()
            self.assertEqual(auth.state, "needs_login")
            self.assertIsNone(auth.process)
            for _ in range(3):
                auth.tick()
            self.assertIsNone(auth.process)
            auth.finish()

            network = host.Worker(root, "NetworkFixture", [sys.executable, "-c", "raise SystemExit(75)"])
            network.tick()
            network.process.wait(timeout=10)
            network.tick()
            self.assertEqual(network.state, "retry_wait")
            self.assertGreater(network.retry_at, time.monotonic() + 25)
            network.finish()

    def test_job_kills_owned_descendant(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-job-") as directory:
            root = Path(directory)
            script = root / "child.py"
            marker = root / "descendant.pid"
            script.write_text(
                'import subprocess,sys,time\n'
                'from pathlib import Path\n'
                'p=subprocess.Popen([sys.executable,"-c","import time;time.sleep(120)"])\n'
                'Path(sys.argv[1]).write_text(str(p.pid))\n'
                'time.sleep(120)\n',
                encoding="utf-8",
            )
            worker = host.Worker(root, "Fixture", [sys.executable, str(script), str(marker)])
            worker.tick()
            for _ in range(80):
                if marker.exists():
                    break
                time.sleep(0.1)
            self.assertTrue(marker.exists())
            pid = int(marker.read_text())
            self.assertTrue(host.process_info(pid)["running"])
            worker.finish()
            for _ in range(50):
                info = host.process_info(pid)
                if not info or not info["running"]:
                    break
                time.sleep(0.1)
            self.assertFalse(info and info["running"], "owned grandchild orphaned")

    def test_stop_only_uses_private_outlook_spool_paths(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-stop-") as directory:
            root = Path(directory)
            host.signal_workers(root)
            self.assertTrue((root / "MailArchive/_spool/graph/cancel.flag").exists())
            self.assertTrue((root / "MailArchive/_spool/watch/cancel.flag").exists())

    def test_daemon_stop_integration(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-daemon-") as directory:
            root = Path(directory)
            runner = root / "run.py"
            runner.write_text(
                "import sys\n"
                "from pathlib import Path\n"
                "sys.path.insert(0,sys.argv[1])\n"
                "import mail_sync_host as h\n"
                'h.run_daemon(Path(sys.argv[2]), {"Fixture":[sys.executable,"-c","import time;time.sleep(120)"]})\n',
                encoding="utf-8",
            )
            p = subprocess.Popen([sys.executable, str(runner), str(HOST_DIR), str(root)])
            try:
                status = {}
                for _ in range(80):
                    status = host.read_json(root / "state/host-status.json")
                    if status.get("workers", {}).get("Fixture", {}).get("pid"):
                        break
                    time.sleep(0.1)
                self.assertEqual(status.get("status"), "running")
                host.request_stop(root)
                p.wait(timeout=40)
                self.assertEqual(p.returncode, 0)
                status = host.read_json(root / "state/host-status.json")
                self.assertEqual(status["status"], "stopped")
                self.assertEqual(status["workers"]["Fixture"]["state"], "stopped")
            finally:
                if p.poll() is None:
                    p.terminate()


if __name__ == "__main__":
    unittest.main(verbosity=2)
