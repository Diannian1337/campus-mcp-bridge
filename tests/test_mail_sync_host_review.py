"""Independent offline review checks for the Outlook host supervisor; no mailbox calls."""
from __future__ import annotations

import importlib.util
import json
import os
from pathlib import Path
import queue
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from unittest.mock import patch

REPO_ROOT = Path(__file__).resolve().parent.parent
HOST_DIR = REPO_ROOT / "host"
spec = importlib.util.spec_from_file_location("review_mail_host", HOST_DIR / "mail_sync_host.py")
host = importlib.util.module_from_spec(spec)
spec.loader.exec_module(host)


@unittest.skipUnless(os.name == "nt", "Windows supervisor tests require Windows")
class HostSupervisorReviewTests(unittest.TestCase):
    def worker(self, root, name, command):
        with patch.object(host, "file_logger", return_value=unittest.mock.Mock()):
            return host.Worker(root, name, command)

    def test_single_instance_lock_rejects_another_handle_and_releases(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-lock ") as temporary:
            root = Path(temporary)
            with host.instance_lock(root):
                with self.assertRaises(RuntimeError):
                    with host.instance_lock(root):
                        self.fail("Second instance acquired the same supervisor lock")
            with host.instance_lock(root):
                pass

    def test_authentication_exit_pauses_worker_without_restart_loop(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-auth ") as temporary:
            worker = self.worker(Path(temporary), "Outlook", ["synthetic-worker.exe"])
            process = unittest.mock.Mock()
            process.poll.return_value = 3
            process.returncode = 3
            worker.process = process
            worker.job = unittest.mock.Mock()
            worker.started = time.monotonic()
            with patch.object(worker, "start") as start:
                worker.tick()
                for _ in range(5):
                    worker.tick()
                self.assertEqual(worker.state, "needs_login")
                start.assert_not_called()

    def test_worker_commands_and_cooperative_stop_targets_are_bundle_relative(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-path spaces ") as temporary:
            root = Path(temporary)
            (root / "outlook").mkdir()
            commands = host.worker_commands(root)
            self.assertEqual(set(commands), {"Outlook"})
            self.assertIn("--require-silent", commands["Outlook"])
            self.assertEqual(commands["Outlook"][-1], str(root / "MailArchive"))
            host.signal_workers(root)
            for relative in ["MailArchive/_spool/graph/cancel.flag", "MailArchive/_spool/watch/cancel.flag"]:
                self.assertTrue((root / relative).is_file())

    def test_failed_process_launch_closes_private_job_handle(self):
        with tempfile.TemporaryDirectory(prefix="mail-host-launch ") as temporary:
            worker = self.worker(Path(temporary), "Outlook", ["does-not-exist.exe"])
            job = unittest.mock.Mock()
            with patch.object(host, "Job", return_value=job), patch.object(
                host.subprocess, "Popen", side_effect=FileNotFoundError("synthetic absent executable")
            ):
                worker.tick()
            job.close.assert_called_once()
            self.assertEqual(worker.state, "retry_wait")

    def test_real_job_object_closes_only_owned_parent_and_grandchild(self):
        job = host.Job()
        code = (
            "import subprocess,sys,time,json; sys.stdin.readline(); "
            "child=subprocess.Popen([sys.executable,'-c','import time; time.sleep(60)']); "
            "print(json.dumps({'child':child.pid}),flush=True); time.sleep(60)"
        )
        process = subprocess.Popen(
            [sys.executable, "-u", "-c", code],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            encoding="utf-8",
            creationflags=host.HIDDEN,
        )
        owned_child = None
        try:
            job.assign(process)
            process.stdin.write("go\n")
            process.stdin.flush()
            received = queue.Queue()
            threading.Thread(target=lambda: received.put(process.stdout.readline()), daemon=True).start()
            owned_child = json.loads(received.get(timeout=10))["child"]
            self.assertTrue(host.process_info(owned_child)["running"])
            job.close()
            process.wait(timeout=5)
            deadline = time.monotonic() + 5
            while time.monotonic() < deadline:
                info = host.process_info(owned_child)
                if not info or not info["running"]:
                    break
                time.sleep(0.05)
            self.assertFalse((host.process_info(owned_child) or {}).get("running", False))
            self.assertTrue(host.process_info(os.getpid())["running"])
        finally:
            job.close()
            if process.poll() is None:
                process.terminate()
                process.wait(timeout=5)
            process.stdout.close()
            process.stderr.close()
            process.stdin.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
