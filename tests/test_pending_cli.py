"""Read-only recovery listing with a mixture of good and damaged entries."""
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from test_core import docx
from twodrive_office.local_save import LocalSaveQueue
from twodrive_office.policy import SavePlan, Settings


class PendingCLI(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        env = patch.dict(os.environ, {"XDG_STATE_HOME": str(self.root / "state")})
        env.start()
        self.addCleanup(env.stop)
        mount = self.root / "mount"
        mount.mkdir()
        self.config = self.root / "settings.json"
        settings = Settings(mount, mount / "copies", require_mount=False).save(self.config)
        queue = LocalSaveQueue(settings)
        try:
            for name in ("first", "second"):
                record = queue.open(SavePlan(mount / (name + ".docx"), False, "docx"), None)
                record.stage(docx(name))
            self.manifests = list(queue.root.glob("*/pending.json"))
        finally:
            queue.shutdown()

    def check_listing(self, damaged=None):
        def snapshot():
            return {p: p.read_bytes() for p in self.root.rglob("*") if p.is_file()}
        before = snapshot()
        result = subprocess.run([sys.executable, "-B", "-m", "twodrive_office.cli",
                                 "--config", str(self.config), "pending"],
                                capture_output=True, text=True, timeout=10)
        self.assertEqual(snapshot(), before)
        self.assertEqual(result.returncode, int(damaged is not None))
        expected = []
        for manifest in self.manifests:
            if manifest != damaged:
                data = json.loads(manifest.read_text())
                expected.append({"target": data["target"], "local_path": str(manifest.parent / data["blob"])})
        self.assertCountEqual([json.loads(line) for line in result.stdout.splitlines()], expected)
        if damaged:
            self.assertIn(str(damaged.parent), result.stderr)
            self.assertNotIn("Traceback", result.stderr)
        else:
            self.assertEqual(result.stderr, "")

    def test_unreadable_manifest_does_not_hide_other_entries(self):
        first = self.manifests[0]
        first.unlink()
        first.mkdir()
        self.check_listing(first)

    def test_damaged_entries_before_and_after_valid_entries(self):
        self.check_listing()
        for manifest in self.manifests:
            original = manifest.read_bytes()
            malformed = json.dumps({**json.loads(original), "target": "/\ud800.docx"}).encode()
            for invalid in (b"{", b"{}", b"[]", b'{"target":"/file.docx","blob":"../other"}', b"\xff", malformed):
                with self.subTest(path=manifest, invalid=invalid):
                    manifest.write_bytes(invalid)
                    self.check_listing(manifest)
            manifest.write_bytes(original)
