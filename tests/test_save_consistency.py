"""Failure boundaries between an active editor and the durable recovery queue."""
import hashlib
import io
import json
import os
import subprocess
import threading
import unittest
import zipfile
from concurrent.futures import ThreadPoolExecutor
from contextlib import redirect_stderr, redirect_stdout
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from test_core import docx
from twodrive_office import cli
from twodrive_office.bridge import Bridge
from twodrive_office.local_save import LocalSaveQueue
from twodrive_office.policy import SaveError, Settings, atomic_write, fingerprint
from twodrive_office.wine import complete_native_digest, prepare_native


class PausedLock:
    """Pause one acquisition after lookup, while close can still take the lock."""
    def __init__(self, lock, pause_at):
        self.lock = lock
        self.remaining = pause_at
        self.waiting = threading.Event()
        self.resume = threading.Event()

    def __enter__(self):
        self.remaining -= 1
        if not self.remaining:
            self.waiting.set()
            if not self.resume.wait(5):
                raise TimeoutError("close did not finish")
        self.lock.acquire()

    def __exit__(self, *args):
        self.lock.release()


class SaveConsistencyTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        env = patch.dict(os.environ, {"XDG_STATE_HOME": str(self.root / "state")})
        env.start()
        self.addCleanup(env.stop)
        mount = self.root / "mount"
        mount.mkdir()
        self.settings = Settings(mount, mount / "copies", require_mount=False, bridge_token="t" * 48)
        self.target = mount / "test.docx"
        self.target.write_bytes(docx("original"))
        self.bridge = Bridge(self.settings)
        self.addCleanup(self.bridge.local_saves.shutdown)

    def open(self, target=None, *, native=False):
        return self.bridge.create({"source_path": str(target or self.target), "confirm_source": True,
                                   "native_publish": native})["session_id"]

    def recover(self):
        self.bridge.local_saves.shutdown()
        queue = LocalSaveQueue(self.settings)
        self.addCleanup(queue.shutdown)
        queue.allow_recovery()
        queue.tick()
        return queue

    def test_replace_during_publication_keeps_external_edit_and_pending_body(self):
        key = self.open()
        record = self.bridge.sessions[key].local
        baseline = record.expected
        self.bridge.save(key, docx("A"), revision=1, defer=True)
        manifest = record.manifest.read_bytes()
        external = self.target.with_name("external.docx")
        external.write_bytes(docx("B"))
        real_replace = os.replace

        def interleave(source, target):
            real_replace(source, target)
            self.assertEqual(self.target.read_bytes(), docx("A"))
            real_replace(external, target)

        with patch("os.replace", side_effect=interleave), self.assertRaises(SaveError):
            self.bridge.flush(key)
        self.assertEqual(record.expected, baseline)
        self.assertEqual(record.manifest.read_bytes(), manifest)
        self.assertEqual(record.blob.read_bytes(), docx("A"))
        self.assertTrue(record.error)
        self.assert_rejects_follow_up_writes(key)
        self.assertTrue(self.recover().pending())
        self.assertEqual(self.target.read_bytes(), docx("B"))

    def test_replace_after_publication_blocks_duplicate_and_new_edits(self):
        key = self.open()
        self.bridge.save(key, docx("A"), revision=1, defer=True)
        self.bridge.flush(key)
        self.assertFalse(self.bridge.local_saves.pending())
        self.assertEqual(self.bridge.sessions[key].local.expected, fingerprint(self.target))
        external = self.target.with_name("external.docx")
        external.write_bytes(docx("B"))
        os.replace(external, self.target)
        self.assert_rejects_follow_up_writes(key)

    def assert_rejects_follow_up_writes(self, key):
        for edit in ("A", "C"):
            with self.assertRaises(SaveError):
                self.bridge.save(key, docx(edit), revision=2, defer=True)
            self.assertEqual(self.bridge.sessions[key].last_revision, 1)
            self.assertEqual(self.target.read_bytes(), docx("B"))

    def test_incomplete_main_xml_preserves_revision_and_pending_document(self):
        key = self.open()
        session = self.bridge.sessions[key]
        self.bridge.save(key, docx("A"), revision=1, defer=True)
        record = session.local
        manifest = record.manifest.read_bytes()
        baseline = fingerprint(self.target)
        for main in (None, b"", b"<document>truncated", b"<document/>trailing"):
            with self.subTest(main=main):
                package = io.BytesIO()
                with zipfile.ZipFile(package, "w") as archive:
                    archive.writestr("[Content_Types].xml", "<Types/>")
                    if main is not None:
                        archive.writestr("word/document.xml", main)
                with self.assertRaises(SaveError):
                    self.bridge.save(key, package.getvalue(), revision=2, defer=True)
                self.assertEqual(session.last_revision, 1)
                self.assertEqual(fingerprint(self.target), baseline)
                self.assertEqual(self.target.read_bytes(), docx("original"))
                self.assertEqual(record.manifest.read_bytes(), manifest)
                self.assertEqual(record.blob.read_bytes(), docx("A"))
        self.bridge.flush(key)
        self.assertEqual(self.target.read_bytes(), docx("A"))

    def test_undo_after_failed_publication_replaces_pending_edit(self):
        key = self.open()
        session = self.bridge.sessions[key]
        self.bridge.save(key, docx("A"), revision=1)
        with patch("twodrive_office.local_save.atomic_write", side_effect=OSError("offline")), \
                self.assertRaisesRegex(OSError, "offline"):
            self.bridge.save(key, docx("B"), revision=2)
        self.assertEqual(session.last_revision, 1)
        self.assertEqual(session.local.blob.read_bytes(), docx("B"))
        self.assertEqual(self.target.read_bytes(), docx("A"))
        with patch("twodrive_office.local_save.atomic_write", wraps=atomic_write) as write:
            result = self.bridge.save(key, docx("A"), revision=3)
            self.bridge.flush(key)
        self.assertEqual(result["status"], "saved_local")
        self.assertFalse(result["unchanged"])
        self.assertEqual(result["cloud_status"], "managed_by_twodrive")
        self.assertEqual(result["sync_error"], "")
        self.assertFalse(self.bridge.local_saves.pending())
        self.assertEqual(self.target.read_bytes(), docx("A"))
        write.assert_called_once()
        self.assertEqual(write.call_args.args[2], docx("A"))

    def test_undo_after_old_blob_cleanup_failure_reuses_A_safely(self):
        key = self.open()
        record = self.bridge.sessions[key].local
        self.bridge.save(key, docx("A"), defer=True)
        first = record.blob
        with patch.object(Path, "unlink", autospec=True, side_effect=OSError("busy")) as unlink:
            changed = self.bridge.save(key, docx("B"), defer=True)
        unlink.assert_called_once_with(first, missing_ok=True)
        self.assertEqual(changed["status"], "saved_local")
        self.assertEqual(record.blob.read_bytes(), docx("B"))
        result = self.bridge.save(key, docx("A"), defer=True)
        self.assertFalse(result["unchanged"])
        self.assertEqual(result["cloud_status"], "pending_interval")
        self.assertEqual(Path(result["local_path"]), first)
        self.assertEqual(json.loads(record.manifest.read_text())["blob"], first.name)
        self.assertEqual(self.target.read_bytes(), docx("original"))
        with patch("twodrive_office.local_save.atomic_write", wraps=atomic_write) as write:
            self.bridge.local_saves.tick()
            self.assertEqual(first.read_bytes(), docx("A"))
            self.bridge.flush(key)
            self.bridge.flush(key)
        write.assert_called_once()
        self.assertFalse(self.bridge.local_saves.pending())
        self.assertEqual(self.target.read_bytes(), docx("A"))
        self.assertFalse(list(record.directory.glob("*.document")))

    def test_failed_publication_invalidates_previous_native_snapshot(self):
        key = self.open()
        def snapshot(revision):
            return json.dumps({"revision": revision, "source_path": str(self.target), "binary": "A"}).encode()
        with patch("twodrive_office.converter.convert_snapshot", return_value=docx("A")) as convert:
            self.bridge.save_snapshot(key, snapshot(1))
            with patch("twodrive_office.local_save.atomic_write", side_effect=OSError("offline")), \
                    self.assertRaises(OSError):
                self.bridge.save(key, docx("B"), revision=2)
            result = self.bridge.save_snapshot(key, snapshot(3))
            self.assertEqual(convert.call_count, 2)
            self.bridge.save_snapshot(key, snapshot(4))
            self.assertEqual(convert.call_count, 2)
        self.assertEqual(Path(result["local_path"]).read_bytes(), docx("A"))
        self.assertFalse(self.recover().pending())
        self.assertEqual(self.target.read_bytes(), docx("A"))

    def close_during_request(self, key, operation, pause_at=1):
        session = self.bridge.sessions[key]
        gate = session.lock = PausedLock(session.lock, pause_at)
        with ThreadPoolExecutor(max_workers=1) as executor:
            request = executor.submit(operation)
            try:
                self.assertTrue(gate.waiting.wait(5))
                self.bridge.close(key)
                new = self.open()
                self.bridge.save(new, docx("new"), revision=1, defer=True)
            finally:
                gate.resume.set()
            error = request.exception(timeout=5)
        record = self.bridge.sessions[new].local
        self.assertEqual(json.loads(record.manifest.read_text())["blob"], record.blob.name)
        self.assertEqual(record.blob.read_bytes(), docx("new"))
        self.assertFalse(self.recover().pending())
        self.assertEqual(self.target.read_bytes(), docx("new"))
        self.assertFalse(list(record.directory.glob("*.document")))
        self.assertIsInstance(error, SaveError)

    def test_closed_snapshot_cannot_replace_reopened_manifest_after_conversion(self):
        key = self.open()
        payload = json.dumps({"revision": 2, "source_path": str(self.target), "binary": "old"}).encode()
        with patch("twodrive_office.converter.convert_snapshot", return_value=docx("old")):
            self.close_during_request(key, lambda: self.bridge.save_snapshot(key, payload), pause_at=2)

    def test_close_during_conversion_rejects_late_result_at_lookup(self):
        key = self.open()
        payload = json.dumps({"revision": 2, "source_path": str(self.target), "binary": "old"}).encode()
        def convert(*args):
            self.bridge.close(key)
            self.bridge.save(self.open(), docx("new"), revision=1, defer=True)
            return docx("old")
        with patch("twodrive_office.converter.convert_snapshot", side_effect=convert), self.assertRaises(SaveError):
            self.bridge.save_snapshot(key, payload)
        self.assertFalse(self.recover().pending())
        self.assertEqual(self.target.read_bytes(), docx("new"))

    def test_close_rejects_late_duplicate(self):
        key = self.open()
        payload = json.dumps({"revision": 1, "source_path": str(self.target)}).encode()
        with patch("twodrive_office.converter.convert_snapshot", return_value=docx("original")):
            self.bridge.save_snapshot(key, payload)
            self.close_during_request(key, lambda: self.bridge.save_snapshot(key, payload))

    def test_close_rejects_late_flush(self):
        key = self.open()
        self.close_during_request(key, lambda: self.bridge.flush(key))

    def test_converter_timeout_preserves_last_recoverable_snapshot(self):
        key = self.open()
        self.bridge.save(key, docx("earlier"), 1, defer=True)
        payload = json.dumps({"revision": 2, "source_path": str(self.target)}).encode()
        timeout = subprocess.TimeoutExpired("converter", 45)
        with patch("twodrive_office.converter.convert_snapshot", side_effect=timeout), \
                self.assertRaises(subprocess.TimeoutExpired):
            self.bridge.save_snapshot(key, payload)
        self.assertEqual(self.bridge.sessions[key].last_revision, 1)
        self.assertFalse(self.recover().pending())
        self.assertEqual(self.target.read_bytes(), docx("earlier"))

    def test_close_rejects_native_prepare(self):
        key = self.open(native=True)
        self.close_during_request(key, lambda: prepare_native(self.bridge, key))

    def test_late_native_confirmation_cannot_delete_new_manifest(self):
        key = self.open(native=True)
        token = prepare_native(self.bridge, key)["native_token"]
        digest = hashlib.sha256(self.target.read_bytes()).hexdigest().encode()
        self.close_during_request(key, lambda: complete_native_digest(self.bridge, key, digest, token))

    def test_corrupt_publication_never_replaces_target_live_or_after_restart(self):
        edited = docx("edited")
        for index, damaged in enumerate((edited[:23], docx("entire other document"), edited[:-1] + b"!")):
            with self.subTest(index=index):
                target = self.target.with_name(f"test{index}.docx")
                target.write_bytes(docx("original"))
                key = self.open(target)
                self.bridge.save(key, edited, revision=1, defer=True)
                record = self.bridge.sessions[key].local
                manifest = record.manifest.read_bytes()
                record.blob.write_bytes(damaged)
                with self.assertRaises(SaveError):
                    self.bridge.flush(key)
                self.assertTrue(record.error)
                self.assertTrue(self.bridge.local_saves.pending())
                self.assertEqual(target.read_bytes(), docx("original"))
                self.assertTrue(self.recover().pending())
                self.assertEqual(record.manifest.read_bytes(), manifest)
                self.assertEqual(record.blob.read_bytes(), damaged)
                self.assertEqual(target.read_bytes(), docx("original"))

    def test_corrupt_blob_cannot_be_reused_or_acknowledged_as_unchanged(self):
        key = self.open()
        self.bridge.save(key, docx("first"), revision=1, defer=True)
        record = self.bridge.sessions[key].local
        manifest = record.manifest.read_bytes()
        second = docx("second")
        collision = record.directory / (hashlib.sha256(second).hexdigest() + ".document")
        collision.write_bytes(b"corrupt")
        with self.assertRaises(SaveError):
            self.bridge.save(key, second, revision=2, defer=True)
        self.assertEqual(record.manifest.read_bytes(), manifest)
        self.assertEqual(record.blob.read_bytes(), docx("first"))
        record.blob.write_bytes(b"corrupt")
        with self.assertRaises(SaveError):
            self.bridge.save(key, docx("first"), revision=3, defer=True)
        self.assertEqual(self.bridge.sessions[key].last_revision, 1)

    def cli(self, settings, command, exit_code=0):
        config = self.root / "settings.json"
        settings.save(config)
        out = io.StringIO()
        with patch("sys.argv", ["twodrive-office", "--config", str(config), command]), \
                patch("twodrive_office.lifecycle.OfficePresence.running", return_value=False), \
                redirect_stdout(out), redirect_stderr(out):
            try:
                cli.main()
            except SystemExit as exc:
                self.assertEqual(exc.code, exit_code)
            else:
                self.assertEqual(exit_code, 0, out.getvalue())
        return out.getvalue()

    def test_recover_reports_foreign_root_mixed_queue_and_success(self):
        self.bridge.save(self.open(), docx("pending"), 1, defer=True)
        self.bridge.local_saves.shutdown()
        other = self.root / "other"
        other.mkdir()
        settings = replace(self.settings, mount_root=other, copy_directory=other / "copies")
        output = self.cli(settings, "recover", 1)
        self.assertIn("已提交 0，异根跳过 1，其他未完成 0", output)
        self.assertEqual(self.target.read_bytes(), docx("original"))
        self.assertFalse(list(other.iterdir()))
        self.bridge = Bridge(settings)
        self.addCleanup(self.bridge.local_saves.shutdown)
        for name in ("ok", "conflict"):
            target = other / (name + ".docx")
            target.write_bytes(docx("original"))
            self.bridge.save(self.open(target), docx("current"), 1, defer=True)
        self.bridge.local_saves.shutdown()
        target.write_bytes(docx("external"))
        self.assertIn("已提交 1，异根跳过 1，其他未完成 1", self.cli(settings, "recover", 1))
        self.assertEqual((other / "ok.docx").read_bytes(), docx("current"))
        self.assertEqual(target.read_bytes(), docx("external"))
        self.assertEqual(len(self.cli(settings, "pending").splitlines()), 2)
        self.assertIn("已提交 1，异根跳过 1，其他未完成 0", self.cli(self.settings, "recover", 1))
        self.assertEqual(self.target.read_bytes(), docx("pending"))
        self.assertEqual(len(self.cli(settings, "pending").splitlines()), 1)

    def test_same_root_cli_recovery(self):
        self.bridge.save(self.open(), docx("pending"), 1, defer=True)
        self.bridge.local_saves.shutdown()
        self.assertIn("已提交 1，异根跳过 0，其他未完成 0", self.cli(self.settings, "recover"))
        self.assertEqual(self.target.read_bytes(), docx("pending"))
        self.assertEqual(self.cli(self.settings, "pending"), "")
