"""An idle ONLYOFFICE model may outlive its bridge, but not its target baseline."""
import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from test_core import docx
from twodrive_office.bridge import Bridge
from twodrive_office.policy import SaveError, Settings, fingerprint


class ReconnectTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        mount = self.root / "mount"
        mount.mkdir()
        self.target = mount / "document.docx"
        self.target.write_bytes(docx("A"))
        self.settings = Settings(mount, mount / "copies", require_mount=False, bridge_token="t" * 48)
        self.request = {"source_path": str(self.target), "confirm_source": True}
        self.start_bridge()

    def start_bridge(self):
        self.bridge = Bridge(self.settings, state_root=self.root / "pending")
        self.addCleanup(self.bridge.local_saves.shutdown)

    def expire(self, key):
        self.bridge.sessions[key].touched -= 3605
        self.bridge.prune()
        self.assertNotIn(key, self.bridge.sessions)

    def test_external_change_before_expiry_cannot_be_adopted_by_heartbeat_or_reopen(self):
        opened = self.bridge.create(self.request)
        key = opened["session_id"]
        self.target.write_bytes(docx("B"))
        before = fingerprint(self.target)
        heartbeat = self.bridge.saved_result(self.bridge.sessions[key])
        self.assertEqual(heartbeat["target_version"], opened["target_version"])
        self.expire(key)
        with self.assertRaisesRegex(SaveError, "重新加载"):
            self.bridge.create(dict(self.request, resume_version=heartbeat["target_version"]))
        self.assertFalse(self.bridge.sessions)
        self.assertFalse(self.bridge.local_saves.pending())
        self.assertEqual((fingerprint(self.target), self.target.read_bytes()), (before, docx("B")))

    def test_reconnect_still_revalidates_edits_if_target_changes_after_open(self):
        opened = self.bridge.create(self.request)
        self.expire(opened["session_id"])
        resumed = self.bridge.create(dict(self.request, resume_version=opened["target_version"]))
        key = resumed["session_id"]
        self.target.write_bytes(docx("B"))
        snapshot = json.dumps({"source_path": str(self.target), "revision": 1, "binary": "edited"}).encode()
        with patch("twodrive_office.converter.convert_snapshot", return_value=docx("C")), \
                self.assertRaisesRegex(SaveError, "其他程序修改"):
            self.bridge.save_snapshot(key, snapshot)
        self.bridge.close(key)
        self.assertFalse(self.bridge.local_saves.pending())
        self.assertEqual(self.target.read_bytes(), docx("B"))

    def test_reconnect_after_restart_requires_the_last_published_version(self):
        opened = self.bridge.create(self.request)
        key = opened["session_id"]
        staged = self.bridge.save(key, docx("edited"), defer=True)
        self.assertEqual(staged["target_version"], opened["target_version"])
        published = self.bridge.flush(key)
        self.assertNotEqual(published["target_version"], opened["target_version"])
        self.bridge.local_saves.shutdown()
        self.start_bridge()
        with self.assertRaisesRegex(SaveError, "重新加载"):
            self.bridge.create(dict(self.request, resume_version=opened["target_version"]))
        resumed = self.bridge.create(dict(self.request, resume_version=published["target_version"]))
        self.bridge.save(resumed["session_id"], docx("next"))
        self.assertEqual(self.target.read_bytes(), docx("next"))
