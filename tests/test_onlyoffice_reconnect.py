"""An idle ONLYOFFICE model may outlive its bridge, but not its target baseline."""
import json
import os
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from test_core import docx
from twodrive_office.bridge import Bridge
from twodrive_office.policy import SaveError, Settings, fingerprint, stat_fingerprint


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
        self.now = 0
        self.start_bridge()

    def start_bridge(self):
        self.bridge = Bridge(self.settings, state_root=self.root / "pending", clock=lambda: self.now)
        self.addCleanup(self.bridge.local_saves.shutdown)

    def overwrite_in_same_clock_tick(self):
        # Emulate a filesystem that reports both writes in one timestamp tick.
        # The device, inode, length, and all document reads/writes are real.
        before = fingerprint(self.target)

        def coarse_clock(stat):
            current = stat_fingerprint(stat)
            return current[:3] + before[3:] if current[:2] == before[:2] else current

        clock = patch("twodrive_office.policy.stat_fingerprint", coarse_clock)
        clock.start()
        self.addCleanup(clock.stop)
        self.assertEqual(self.target.read_bytes(), docx("A"))
        self.target.write_bytes(docx("B"))
        self.assertEqual(fingerprint(self.target), before)

    def expire(self, key):
        self.bridge.sessions[key].touched -= 3605
        self.bridge.prune()
        self.assertNotIn(key, self.bridge.sessions)

    def test_external_change_before_expiry_cannot_be_adopted_by_heartbeat_or_reopen(self):
        opened = self.bridge.create(self.request)
        key = opened["session_id"]
        self.overwrite_in_same_clock_tick()
        before = fingerprint(self.target)
        heartbeat = self.bridge.saved_result(self.bridge.sessions[key])
        self.assertEqual(heartbeat["target_version"], opened["target_version"])
        self.expire(key)
        with self.assertRaisesRegex(SaveError, "重新加载"):
            self.bridge.create(dict(self.request, resume_version=heartbeat["target_version"]))
        self.assertFalse(self.bridge.sessions)
        self.assertFalse(self.bridge.local_saves.pending())
        self.assertEqual((fingerprint(self.target), self.target.read_bytes()), (before, docx("B")))

    def resume(self):
        opened = self.bridge.create(self.request)
        self.expire(opened["session_id"])
        resumed = self.bridge.create(dict(self.request, resume_version=opened["target_version"]))
        return resumed["session_id"]

    def test_reconnect_still_revalidates_edits_if_target_changes_after_open(self):
        key = self.resume()
        self.overwrite_in_same_clock_tick()
        snapshot = json.dumps({"source_path": str(self.target), "revision": 1, "binary": "edited"}).encode()
        with patch("twodrive_office.converter.convert_snapshot", return_value=docx("C")), \
                self.assertRaisesRegex(SaveError, "其他程序修改"):
            self.bridge.save_snapshot(key, snapshot)
        self.bridge.close(key)
        self.assertFalse(self.bridge.local_saves.pending())
        self.assertEqual(self.target.read_bytes(), docx("B"))

    def test_resumed_pending_edit_cannot_replace_an_external_change_at_the_deadline(self):
        key = self.resume()
        self.bridge.save(key, docx("C"), revision=1, defer=True)
        record = self.bridge.sessions[key].local
        manifest = record.manifest.read_bytes()
        self.overwrite_in_same_clock_tick()
        self.now = record.due_at
        self.bridge.local_saves.tick()
        self.assertEqual(self.target.read_bytes(), docx("B"))
        self.assertTrue(record.error)
        self.assertEqual(record.manifest.read_bytes(), manifest)
        self.assertEqual(record.verify_blob(), docx("C"))
        with self.assertRaises(SaveError):
            self.bridge.save(key, docx("C"), revision=2, defer=True)
        self.assertEqual(self.bridge.sessions[key].last_revision, 1)

    def test_external_edit_while_writing_the_temporary_file_is_not_overwritten(self):
        key = self.resume()
        self.bridge.save(key, docx("C"), revision=1, defer=True)
        fsync = os.fsync

        def save_external_after_write(fd):
            fsync(fd)
            self.overwrite_in_same_clock_tick()

        with patch("os.fsync", save_external_after_write), self.assertRaises(SaveError):
            self.bridge.flush(key)
        self.assertEqual(self.target.read_bytes(), docx("B"))
        self.assertEqual(self.bridge.sessions[key].local.verify_blob(), docx("C"))
        self.assertFalse(list(self.target.parent.glob("*.tmp")))

    def recover(self):
        self.start_bridge()
        queue = self.bridge.local_saves
        queue.allow_recovery()
        queue.tick()
        return queue

    def test_recovery_publishes_a_resumed_edit_if_the_target_is_unchanged(self):
        key = self.resume()
        self.bridge.save(key, docx("C"), defer=True)
        self.bridge.local_saves.shutdown()
        self.assertFalse(self.recover().pending())
        self.assertEqual(self.target.read_bytes(), docx("C"))

    def test_recovery_uses_the_original_baseline_even_if_metadata_matches(self):
        key = self.resume()
        self.bridge.save(key, docx("C"), defer=True)
        record = self.bridge.sessions[key].local
        manifest = record.manifest.read_bytes()
        self.bridge.local_saves.shutdown()
        self.overwrite_in_same_clock_tick()
        queue = self.recover()
        self.assertEqual(self.target.read_bytes(), docx("B"))
        self.assertTrue(queue.pending())
        self.assertEqual(record.manifest.read_bytes(), manifest)
        self.assertEqual(record.blob.read_bytes(), docx("C"))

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
