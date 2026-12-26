import errno
import os
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch

from twodrive_office.local_save import LocalSaveQueue, durable_replace
from twodrive_office.policy import Settings, SaveError, atomic_write, fingerprint, plan_save


class LocalSaveTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        root = Path(self.temp.name)
        self.mount = root / "mount"
        self.mount.mkdir()
        self.target = self.mount / "report.docx"
        self.target.write_bytes(b"original")
        self.settings = Settings(self.mount, self.mount / "Copies", require_mount=False)
        from twodrive_office.policy import SavePlan
        self.plan = SavePlan(self.target, True, "docx")
        self.now = 0
        self.root = root / "state"
        self.queue = self.make_queue()
        self.record = self.queue.open(self.plan, fingerprint(self.target))

    def make_queue(self):
        queue = LocalSaveQueue(self.settings, self.root, lambda: self.now)
        self.addCleanup(queue.shutdown)
        return queue

    def test_continuous_local_edits_publish_only_latest_at_bounded_interval(self):
        before = fingerprint(self.target)
        for second in range(180):
            self.now = second
            self.record.stage(str(second).encode())
            self.queue.tick()
        self.assertEqual(fingerprint(self.target), before)
        self.assertEqual(self.target.read_bytes(), b"original")
        self.assertEqual(self.record.blob.read_bytes(), b"179")
        self.assertEqual(len(list(self.record.directory.glob("*.document"))), 1)
        self.now = 180
        self.queue.tick()
        self.assertEqual(self.target.read_bytes(), b"179")
        self.assertFalse(self.queue.pending())
        self.record.stage(b"next")
        self.queue.close(self.record)
        self.assertEqual(self.target.read_bytes(), b"next")

    def test_unchanged_open_close_never_writes_target(self):
        before = fingerprint(self.target)
        self.now = 1000
        self.queue.tick()
        self.queue.close(self.record)
        self.assertEqual(fingerprint(self.target), before)

    def fail_unlink_once(self, path):
        unlink = Path.unlink
        def fail(current, *args, **kwargs):
            nonlocal path
            if current == path:
                path = None
                raise OSError("busy")
            return unlink(current, *args, **kwargs)
        return patch.object(Path, "unlink", fail)

    def test_published_blob_cleanup_retries_without_rewriting_target(self):
        self.record.stage(b"latest")
        blob = self.record.blob
        with self.fail_unlink_once(blob), patch("twodrive_office.local_save.atomic_write", wraps=atomic_write) as write:
            self.now = 180
            self.queue.tick()
            saved = fingerprint(self.target)
            self.assertEqual(self.target.read_bytes(), b"latest")
            self.assertFalse(self.record.manifest.exists())
            self.assertTrue(blob.exists())
            self.assertFalse(self.queue.pending())
            self.assertEqual((self.record.error, self.record.failures, self.record.retry_at), ("", 0, 0))
            self.assertFalse(self.queue.has_runnable_work())
            self.now = 182
            self.assertTrue(self.queue.has_runnable_work())
            for self.now in (182, 186, 194, 210):
                self.queue.tick()
                self.assertEqual(fingerprint(self.target), saved)
        write.assert_called_once()
        self.assertFalse(blob.exists())
        self.assertFalse(self.queue.has_runnable_work())

    def test_manifest_cleanup_retries_without_reinvoking_the_writer(self):
        self.record.stage(b"latest")
        def writer():
            self.target.write_bytes(b"native")
            return fingerprint(self.target)
        with self.fail_unlink_once(self.record.manifest):
            self.record.writer = writer
            self.now = 180
            self.queue.tick()
            self.assertTrue(self.queue.pending())
            self.assertTrue(self.record.manifest.exists())
            self.assertEqual(self.target.read_bytes(), b"native")
            self.record.writer = lambda: self.fail("native save repeated during cleanup")
            self.now = 182
            self.queue.tick()
        self.assertFalse(self.queue.pending())
        self.assertFalse(self.record.manifest.exists())
        self.assertFalse(list(self.record.directory.glob("*.document")))

    def test_new_stage_after_manifest_cleanup_failure_still_publishes(self):
        self.record.stage(b"first")
        with self.fail_unlink_once(self.record.manifest), self.assertRaises(OSError):
            self.record.publish(force=True)
        self.record.stage(b"second")
        self.record.publish(force=True)
        self.assertEqual(self.target.read_bytes(), b"second")
        self.assertFalse(self.queue.pending())

    def test_native_save_with_busy_manifest_never_republishes_superseded_body(self):
        self.record.stage(b"pending")
        self.target.write_bytes(b"native")
        saved = fingerprint(self.target)
        with self.fail_unlink_once(self.record.manifest), self.assertRaises(OSError):
            self.record.native_saved()
        self.now = 180
        self.queue.tick()
        self.assertEqual(fingerprint(self.target), saved)
        self.assertEqual(self.target.read_bytes(), b"native")
        self.assertFalse(self.queue.pending())
        self.record.stage(b"next")
        self.queue.close(self.record)
        self.assertEqual(self.target.read_bytes(), b"next")

    def test_manifest_sync_failure_after_rename_blocks_stale_publication(self):
        self.record.stage(b"A")
        def fail_after_replace(path, content):
            durable_replace(path, content)
            if path == self.record.manifest:
                raise OSError("directory sync failed")
        with patch("twodrive_office.local_save.durable_replace", fail_after_replace), self.assertRaises(OSError):
            self.record.stage(b"B")
        manifest = self.record.manifest.read_bytes()
        self.queue.close(self.record)
        self.assertEqual(self.target.read_bytes(), b"original")
        self.assertEqual(self.record.manifest.read_bytes(), manifest)
        self.queue.shutdown()
        queue = self.make_queue()
        self.assertTrue(queue.pending())
        queue.allow_recovery()
        queue.tick()
        self.assertEqual(self.target.read_bytes(), b"B")
        self.assertFalse(queue.pending())

    def test_native_save_cleanup_cannot_remove_reused_pending_content(self):
        self.record.stage(b"first")
        blob = self.record.blob
        self.target.write_bytes(b"native")
        with self.fail_unlink_once(blob):
            self.record.native_saved()
        self.assertFalse(self.queue.pending())
        self.record.stage(b"first")
        self.now = 10
        self.queue.tick()
        self.assertEqual(blob.read_bytes(), b"first")
        self.assertTrue(self.queue.pending())
        self.assertEqual(self.target.read_bytes(), b"native")
        self.queue.close(self.record)
        self.assertEqual(self.target.read_bytes(), b"first")
        self.assertFalse(self.queue.pending())

    def test_permission_failures_release_temporary_descriptors_on_every_retry(self):
        self.record.settings = replace(self.settings, sync_interval_seconds=1)
        self.record.stage(b"latest")
        mkstemp, stat = tempfile.mkstemp, Path.stat
        temporary = []
        leaked = []

        def track(**options):
            temporary.append(mkstemp(**options))
            return temporary[-1]

        def fail_mode_read(path, *args, **kwargs):
            # Allow preflight validation, fail only once the upload file exists.
            if temporary and path == self.target:
                raise OSError("stat failed")
            return stat(path, *args, **kwargs)

        for operation in ["fchmod"] * 10 + ["stat"]:
            self.now = max(self.record.due_at, self.record.retry_at)
            fault = (patch.object(Path, "stat", fail_mode_read) if operation == "stat"
                     else patch("os.fchmod", side_effect=OSError("fchmod failed")))
            with patch("tempfile.mkstemp", track), fault:
                self.queue.tick()
            fd, path = temporary.pop()
            try:
                os.fstat(fd)
            except OSError as exc:
                self.assertEqual(exc.errno, errno.EBADF)
            else:
                os.close(fd)
                leaked.append(operation)
            self.assertFalse(os.path.exists(path))
            self.assertEqual(self.record.error, f"{operation} failed")
            self.assertEqual(self.target.read_bytes(), b"original")
            self.assertEqual(self.record.blob.read_bytes(), b"latest")
            self.assertTrue(self.record.manifest.exists())

        self.now = self.record.retry_at
        self.queue.tick()
        self.assertEqual(self.target.read_bytes(), b"latest")
        self.assertFalse(self.queue.pending())
        self.assertEqual(leaked, [])

    def test_failed_close_retains_local_revision_and_restart_recovers_it(self):
        self.record.stage(b"latest")
        with patch("twodrive_office.local_save.atomic_write", side_effect=OSError("offline")):
            self.queue.close(self.record)
        self.assertEqual(self.target.read_bytes(), b"original")
        blob = self.record.blob
        self.assertEqual(blob.read_bytes(), b"latest")
        self.queue.shutdown()
        queue = self.make_queue()
        self.assertTrue(queue.pending())
        queue.tick()
        self.assertEqual(self.target.read_bytes(), b"original", 'Crash recovery must not replace an already open old model')
        queue.allow_recovery()
        queue.tick()
        self.assertEqual(self.target.read_bytes(), b"latest")
        self.assertFalse(blob.exists())

    def test_mount_disconnect_and_external_edits_never_discard_or_overwrite(self):
        self.record.stage(b"pending")
        self.record.settings = replace(self.settings, require_mount=True)
        with patch("os.path.ismount", return_value=False), self.assertRaises(SaveError):
            self.record.publish(force=True)
        self.assertEqual(self.record.blob.read_bytes(), b"pending")
        self.record.settings = self.settings
        self.target.write_bytes(b"other editor")
        self.queue.close(self.record)
        self.assertEqual(self.target.read_bytes(), b"other editor")
        self.assertEqual(self.record.blob.read_bytes(), b"pending")
        self.queue.shutdown()
        queue = self.make_queue()
        queue.allow_recovery()
        queue.tick()
        self.assertTrue(queue.pending())
        self.assertEqual(self.target.read_bytes(), b"other editor")
        with self.assertRaises(SaveError):
            queue.open(self.plan, fingerprint(self.target))

    def test_second_editor_cannot_take_over_target_and_native_save_supersedes_pending(self):
        second = self.make_queue()
        with self.assertRaises(SaveError):
            second.open(self.plan, fingerprint(self.target))
        self.record.stage(b"staged")
        self.target.write_bytes(b"explicit Ctrl+S")
        self.record.native_saved()
        self.now = 1000
        self.queue.tick()
        self.assertEqual(self.target.read_bytes(), b"explicit Ctrl+S")
        self.assertFalse(self.queue.pending())

    def test_locked_or_damaged_recovery_never_reports_no_pending_work(self):
        self.record.stage(b"retained")
        second = self.make_queue()
        self.assertTrue(second.pending())
        self.queue.shutdown()
        self.record.manifest.write_text('{"incomplete":true}')
        third = self.make_queue()
        self.assertTrue(third.pending())
        self.assertEqual(self.record.blob.read_bytes(), b"retained")

    def test_failed_manifest_commit_preserves_previous_revision(self):
        self.record.stage(b"previous")
        with patch("twodrive_office.local_save.durable_replace", side_effect=OSError("disk full")), self.assertRaises(OSError):
            self.record.stage(b"new")
        self.queue.shutdown()
        queue = self.make_queue()
        queue.allow_recovery()
        queue.tick()
        self.assertEqual(self.target.read_bytes(), b"previous")

    def test_closed_record_cannot_stage_or_acknowledge_a_new_sessions_data(self):
        self.queue.close(self.record)
        current = self.queue.open(self.plan, fingerprint(self.target))
        current.stage(b"current")
        manifest = current.manifest.read_bytes()
        with self.assertRaises(SaveError):
            self.record.stage(b"stale")
        with self.assertRaises(SaveError):
            self.record.native_saved()
        self.assertEqual(current.manifest.read_bytes(), manifest)
        self.assertEqual(current.blob.read_bytes(), b"current")

    def test_damaged_revision_cannot_invoke_custom_writer_or_discard_manifest(self):
        self.record.stage(b"valid")
        self.record.blob.write_bytes(b"wrong")
        self.record.writer = lambda: self.fail("writer invoked with corrupt recovery data")
        self.now = 180
        self.queue.tick()
        self.assertIn("校验失败", self.record.error)
        self.assertTrue(self.record.manifest.exists())
        self.assertTrue(self.queue.pending())
        self.assertEqual(self.target.read_bytes(), b"original")

    def test_new_edits_revalidate_replaced_directory(self):
        self.record.stage(b"retained")
        original = self.mount / "old.docx"
        self.target.rename(original)
        self.target.symlink_to(original)
        with self.assertRaises(SaveError):
            self.record.stage(b"must not save")
        self.assertEqual(self.record.blob.read_bytes(), b"retained")
