import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from scripts.install_artcraft import check
from twodrive_office import artcraft_plugin as plugin
from twodrive_office.policy import SaveError, Settings, fingerprint

ROOT = Path(__file__).resolve().parents[1]


def package(extension="docx", text="saved"):
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w") as archive:
        main = {"docx": "word/document.xml", "xlsx": "xl/workbook.xml", "pptx": "ppt/presentation.xml"}.get(extension)
        if main:
            archive.writestr(zipfile.ZipInfo("[Content_Types].xml"), "<Types/>")
            archive.writestr(zipfile.ZipInfo(main), "<document>" + text + "</document>")
        else:
            kind = {"odt": "text", "ods": "spreadsheet", "odp": "presentation"}[extension]
            archive.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument." + kind)
            archive.writestr(zipfile.ZipInfo("content.xml"), "<document>" + text + "</document>")
    return output.getvalue()


def initialization(app="wordcraft"):
    return {"protocolVersion": 1, "host": {"id": app, "protocol": "2.2", "features": ["dialogs", "events", "document"]}}


class PluginTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory(prefix="twodrive-plugin-test-")
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.mount = self.root / "mock-mount"
        self.mount.mkdir()
        self.source = self.root / "slides.docx"
        self.source.write_bytes(package())
        self.settings = Settings(self.mount, self.mount / "Copies", require_mount=False, sync_interval_seconds=5)
        self.now = 0
        self.runtime = plugin.Plugin(self.settings, root=self.root / "revisions", clock=lambda: self.now)
        self.runtime.handle("initialize", initialization())
        self.addCleanup(self.runtime.shutdown)

    def info(self, **fields):
        return {"id": "doc-1", "path": str(self.source), "name": self.source.name, **fields}

    def command(self, command, args=None, info=None):
        return self.runtime.handle("commands/run", {"command": command, "params": args or {},
                                   "context": {"document": info or self.info()}})

    def enable(self, **options):
        info = options.pop("info", self.info())
        form = self.command("settings", info=info)["dialog"]
        return self.command("apply", {**form["params"], "fields": {
            "enabled": True, "directory": str(self.settings.copy_directory), "interval": 5, **options}}, info=info)

    def state(self):
        return self.runtime.manager().active["doc-1"]

    def test_forms_bind_to_document_and_never_issue_editor_commands(self):
        before = fingerprint(self.source)
        form = self.command("settings", info=self.info(dirty=True))
        self.assertIn(plugin.SAVED_ONLY, form["dialog"]["prompt"])
        self.assertEqual(form["dialog"]["fields"][0]["kind"], "checkbox")
        with self.assertRaisesRegex(SaveError, "文档已切换"):
            self.command("apply", {**form["dialog"]["params"], "fields": {"enabled": True}}, self.info(id="doc-2"))
        results = [form, self.enable(), self.command("sync", info=self.info(dirty=True)),
                   self.command("status"), self.command("pending"), self.command("pause")]
        for result in results:
            self.assertFalse({"commands", "open", "host/sync"}.intersection(result))
        self.assertEqual(fingerprint(self.source), before)

    def test_all_six_formats_copy_without_writing_editor_source(self):
        self.runtime.shutdown()
        for app, extensions in plugin.APPS.items():
            for extension in extensions:
                with self.subTest(app=app, extension=extension):
                    self.source = self.root / (app + "." + extension)
                    self.source.write_bytes(package(extension))
                    self.runtime = plugin.Plugin(self.settings, root=self.root / extension, clock=lambda: self.now)
                    self.runtime.handle("initialize", initialization(app))
                    self.enable()
                    self.runtime.tick()
                    state = self.state()
                    self.assertFalse(state.plan.in_place)
                    self.assertNotEqual(state.plan.target, self.source)
                    self.now += 5
                    self.runtime.tick()
                    self.assertEqual(state.plan.target.read_bytes(), self.source.read_bytes())
                    self.assertFalse(state.manifest.exists())
                    self.runtime.shutdown()

    def test_source_on_mount_is_still_copy_only_and_dirty_not_saved(self):
        self.source = self.mount / "source.docx"
        self.source.write_bytes(package())
        before = fingerprint(self.source)
        self.enable(info=self.info(dirty=True))
        self.runtime.tick()
        self.command("sync", info=self.info(dirty=True))
        self.runtime.tick()
        self.assertEqual(fingerprint(self.source), before)
        self.assertNotEqual(self.state().plan.target, self.source)
        self.assertTrue(self.command("status")["result"]["saved_versions_only"])

    def test_timer_detects_native_autosave_without_saved_event(self):
        self.enable()
        self.runtime.tick()
        self.now = 5
        self.runtime.tick()
        state = self.state()
        before = fingerprint(state.plan.target)
        self.runtime.tick()
        self.assertEqual(fingerprint(state.plan.target), before)
        newer = package(text="native autosave changed disk, no event")
        self.source.write_bytes(newer)
        self.runtime.tick()
        self.assertEqual(state.record.blob.read_bytes(), newer)
        self.now = 10
        self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), newer)

    def test_changing_interval_keeps_the_start_of_the_pending_batch(self):
        for old, new in ((180, 5), (5, 180), (5, 5)):
            with self.subTest(old=old, new=new):
                directory = str(self.mount / f"{old}-{new}")
                self.now = 0
                self.enable(interval=old, directory=directory)
                self.runtime.tick()
                target = self.state().plan.target
                self.now = 1
                self.enable(interval=new, directory=directory)
                self.assertEqual(self.command("status")["result"]["interval"], new)
                latest = package(text=directory)
                self.source.write_bytes(latest)
                for self.now in range(2, new):
                    self.runtime.tick()
                    self.assertFalse(target.exists(), self.now)
                self.now = new
                self.runtime.tick()
                self.assertEqual(target.read_bytes(), latest)
                self.command("pause")
                self.runtime.tick()

    def test_shortened_interval_does_not_bypass_publication_backoff(self):
        self.enable(interval=5)
        self.runtime.tick()
        self.now = 5
        with patch("twodrive_office.local_save.atomic_write", side_effect=OSError("busy")):
            self.runtime.tick()
        self.assertIn("busy", self.state().error)
        self.now = 6
        self.enable(interval=1)
        self.runtime.tick()
        self.assertFalse(self.state().plan.target.exists())
        self.now = 7
        self.runtime.tick()
        self.assertEqual(self.state().plan.target.read_bytes(), self.source.read_bytes())

    def fail_cleanup(self, path):
        unlink = Path.unlink
        def fail(current, *args, **kwargs):
            if current == path:
                raise OSError("busy")
            return unlink(current, *args, **kwargs)
        return patch.object(Path, "unlink", fail)

    def test_queue_manifest_cleanup_failure_does_not_hide_undo(self):
        state = self.revert_before_deadline()
        original = self.source.read_bytes()
        self.source.write_bytes(package(text="B"))
        self.now = 10
        with self.fail_cleanup(state.record.manifest):
            self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), package(text="B"))
        self.assertTrue(state.record.manifest.exists())
        self.source.write_bytes(original)
        self.now = 12
        self.runtime.tick()
        self.assertFalse(state.error)
        self.assertEqual(state.plan.target.read_bytes(), original)
        self.assertFalse(self.command("status")["result"]["pending"])

    def test_redo_reactivates_body_retired_by_undo_before_manifest_cleanup(self):
        state = self.revert_before_deadline()
        original = self.source.read_bytes()
        edit = package(text="B")
        with self.fail_cleanup(state.record.manifest):
            self.runtime.tick()
        self.assertTrue(state.error)
        self.assertEqual(state.plan.target.read_bytes(), original)
        self.assertEqual(state.record.blob.read_bytes(), edit)
        self.assertTrue(state.record.manifest.exists())
        self.source.write_bytes(edit)
        self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), original)
        self.assertTrue(self.command("status")["result"]["pending"])
        self.now = 10
        self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), edit)
        self.assertFalse(state.error)
        self.assertFalse(self.command("status")["result"]["pending"])
        self.assertFalse(state.record.manifest.exists())
        self.assertFalse(state.manifest.exists())
        published = fingerprint(state.plan.target)
        self.now = 15
        self.runtime.tick()
        self.assertEqual(fingerprint(state.plan.target), published)

    def test_cleanup_after_publication_retries_without_writing_again(self):
        self.enable()
        self.runtime.tick()
        state = self.state()
        for kind in ("queue manifest", "queue body", "capture manifest", "capture body"):
            with self.subTest(kind=kind):
                self.source.write_bytes(package(text=kind))
                self.runtime.tick()
                path = {"queue manifest": state.record.manifest, "queue body": state.record.blob,
                        "capture manifest": state.manifest,
                        "capture body": state.blob}[kind]
                self.now += 5
                with self.fail_cleanup(path):
                    self.runtime.tick()
                current = fingerprint(state.plan.target)
                self.assertEqual(state.plan.target.read_bytes(), self.source.read_bytes())
                self.assertTrue(path.exists())
                self.now += 2
                self.runtime.tick()
                self.assertFalse(path.exists())
                self.assertFalse(state.error)
                self.assertFalse(self.command("status")["result"]["pending"])
                self.assertEqual(fingerprint(state.plan.target), current)

    def test_delayed_cleanup_keeps_recaptured_body(self):
        self.enable()
        self.runtime.tick()
        state = self.state()
        first = state.blob
        original = self.source.read_bytes()
        self.source.write_bytes(package(text="B"))
        with self.fail_cleanup(first):
            self.runtime.tick()
        self.source.write_bytes(original)
        self.runtime.tick()
        self.now = 2
        self.runtime.tick()
        self.assertEqual(first.read_bytes(), original)
        self.assertFalse(state.error)
        self.now = 5
        self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), original)
        self.assertFalse(self.command("status")["result"]["pending"])

    def test_offline_capture_retries_and_keeps_recovery_after_shutdown(self):
        self.enable()
        state = self.state()
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")):
            self.runtime.tick()
            self.assertTrue(state.manifest.exists())
            self.assertEqual(state.blob.read_bytes(), self.source.read_bytes())
            self.assertIsNone(state.record.blob)
            self.runtime.shutdown()
        other = plugin.Copies(self.settings, root=self.root / "revisions")
        self.addCleanup(other.shutdown)
        with self.assertRaisesRegex(SaveError, "保留修订"):
            other.enable(self.info(), "wordcraft", str(self.settings.copy_directory), 5)
        self.assertTrue(state.manifest.exists())

    def test_mount_and_target_are_revalidated_even_when_content_unchanged(self):
        self.enable()
        self.runtime.tick()
        state = self.state()
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")) as guard:
            self.runtime.tick()
            self.assertTrue(guard.called)
            self.assertIn("offline", state.error)
        external = package(text="external target")
        state.plan.target.write_bytes(external)
        self.now = 500
        self.runtime.tick()
        self.assertTrue(state.error)
        self.assertEqual(state.plan.target.read_bytes(), external)
        self.assertTrue(state.manifest.exists())

    def test_symlink_target_is_never_followed(self):
        self.enable()
        self.runtime.tick()
        state = self.state()
        outside = self.root / "untouched.docx"
        outside.write_bytes(package(text="outside"))
        state.plan.target.symlink_to(outside)
        self.now = 5
        self.runtime.tick()
        self.assertEqual(outside.read_bytes(), package(text="outside"))
        self.assertTrue(state.error)
        self.assertTrue(state.manifest.exists())

    def revert_before_deadline(self):
        self.enable()
        self.runtime.tick()
        self.now = 5
        self.runtime.tick()
        state = self.state()
        original = self.source.read_bytes()
        self.assertEqual(state.plan.target.read_bytes(), original)
        self.source.write_bytes(package(text="B"))
        self.runtime.tick()
        self.assertEqual(state.record.blob.read_bytes(), self.source.read_bytes())
        self.source.write_bytes(original)
        return state

    def test_revert_to_published_content_supersedes_pending_newer_revision(self):
        state = self.revert_before_deadline()
        before = fingerprint(state.plan.target)
        self.runtime.tick()
        self.now = 10
        self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), self.source.read_bytes())
        self.assertEqual(fingerprint(state.plan.target), before)
        self.assertFalse(self.command("status")["result"]["pending"])
        self.assertFalse(state.error)
        self.assertIsNone(state.record.blob)
        self.assertFalse(state.record.manifest.exists())
        self.assertFalse(state.manifest.exists())
        for directory in (state.directory, state.record.directory):
            self.assertFalse(list(directory.glob("*.document")))
        self.command("pause")
        self.runtime.tick()
        self.assertFalse(self.runtime.manager().retired)
        self.runtime.shutdown()
        other = plugin.Copies(self.settings, root=self.root / "revisions")
        self.addCleanup(other.shutdown)
        reopened = other.enable(self.info(), "wordcraft", str(self.settings.copy_directory), 5)
        self.assertEqual(reopened.plan.target, state.plan.target)

    def test_revert_keeps_both_revisions_until_mount_and_target_verified(self):
        state = self.revert_before_deadline()
        before = fingerprint(state.plan.target)
        self.now = 10
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")):
            self.runtime.tick()
            self.assertIn("offline", state.error)
            self.assertEqual(state.record.blob.read_bytes(), package(text="B"))
            self.assertEqual(state.blob.read_bytes(), self.source.read_bytes())
        # Even an unchanged fingerprint cannot stand in for the actual bytes.
        with patch.object(plugin, "saved_snapshot", return_value=(package(text="external"), before)):
            self.runtime.tick()
            self.assertTrue(state.error)
            self.assertTrue(state.record.manifest.exists())
            self.assertTrue(state.manifest.exists())
        self.runtime.tick()
        self.assertFalse(self.command("status")["result"]["pending"])
        self.assertEqual(fingerprint(state.plan.target), before)

    def test_revert_target_conflict_preserves_recovery_on_close(self):
        state = self.revert_before_deadline()
        external = package(text="external")
        state.plan.target.write_bytes(external)
        self.runtime.shutdown()
        self.assertTrue(state.error)
        self.assertEqual(state.plan.target.read_bytes(), external)
        self.assertEqual(state.record.blob.read_bytes(), package(text="B"))
        self.assertEqual(state.blob.read_bytes(), self.source.read_bytes())
        self.assertTrue(state.record.manifest.exists())
        self.assertTrue(state.manifest.exists())

    def test_revert_cannot_discard_replaced_queue_manifest(self):
        state = self.revert_before_deadline()
        unrelated = json.loads(state.record.manifest.read_text())
        unrelated["blob"] = "a" * 64 + ".document"
        state.record.manifest.write_text(json.dumps(unrelated))
        self.runtime.shutdown()
        self.assertTrue(state.error)
        self.assertEqual(json.loads(state.record.manifest.read_text()), unrelated)
        self.assertEqual(state.record.blob.read_bytes(), package(text="B"))
        self.assertTrue(state.manifest.exists())

    def test_revert_preserves_unregistered_recovery_data_on_close(self):
        state = self.revert_before_deadline()
        orphan = state.directory / ("a" * 64 + ".document")
        orphan.write_bytes(package(text="interrupted"))
        self.command("pause")
        self.runtime.tick()
        self.assertEqual(orphan.read_bytes(), package(text="interrupted"))
        self.assertTrue(self.command("status")["result"]["pending"])
        self.assertIn(state, self.runtime.manager().retired)
        self.assertFalse(state.record.manifest.exists())
        self.assertFalse(state.manifest.exists())
        self.assertEqual(self.runtime.manager().pending()[0]["label"], "修订写入中断")

    def test_revert_preserves_mismatched_unregistered_blob(self):
        state = self.revert_before_deadline()
        orphan = state.directory / (state.published + ".document")
        orphan.write_bytes(package(text="interrupted"))
        self.now = 10
        self.runtime.tick()
        self.assertIn("校验失败", state.error)
        self.assertEqual(orphan.read_bytes(), package(text="interrupted"))
        self.assertEqual(state.record.blob.read_bytes(), package(text="B"))
        self.assertEqual(state.plan.target.read_bytes(), self.source.read_bytes())

    def test_failed_revert_capture_cannot_publish_obsolete_queue(self):
        state = self.revert_before_deadline()
        self.now = 10
        with patch.object(plugin, "durable_replace", side_effect=OSError("disk full")):
            self.runtime.tick()
            self.assertIn("disk full", state.error)
            self.assertEqual(state.plan.target.read_bytes(), self.source.read_bytes())
            self.assertTrue(state.record.manifest.exists())
        self.runtime.tick()
        self.assertFalse(self.command("status")["result"]["pending"])

    def test_revert_without_a_queue_entry_after_offline_xlsx_capture(self):
        self.source = self.root / "sheet.xlsx"
        original = package("xlsx")
        self.source.write_bytes(original)
        manager = self.runtime.manager()
        state = manager.enable(self.info(), "gridcraft", str(self.settings.copy_directory), 5)
        manager.tick()
        self.now = 5
        manager.tick()
        before = fingerprint(state.plan.target)
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")):
            self.source.write_bytes(package("xlsx", "B"))
            manager.tick()
            self.assertTrue(state.manifest.exists())
            self.assertIsNone(state.record.blob)
            self.source.write_bytes(original)
            manager.tick()
            self.assertTrue(state.manifest.exists())
            self.assertIn("offline", state.error)
        manager.tick()
        self.assertFalse(manager.status("doc-1")["pending"])
        self.assertFalse(state.error)
        self.assertEqual(fingerprint(state.plan.target), before)

    def test_damaged_offline_capture_cannot_enter_queue(self):
        self.enable()
        state = self.state()
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")):
            self.runtime.tick()
        state.blob.write_bytes(package(text="damaged"))
        self.runtime.shutdown()
        self.assertTrue(state.error)
        self.assertTrue(state.manifest.exists())
        self.assertEqual(state.blob.read_bytes(), package(text="damaged"))
        self.assertFalse(state.plan.target.exists())
        self.assertIsNone(state.record.blob)

    def test_local_persistence_failure_retries_same_source(self):
        self.enable()
        with patch.object(plugin, "durable_replace", side_effect=OSError("disk full")):
            self.runtime.tick()
        self.assertIsNone(self.state().last_source)
        self.runtime.tick()
        self.assertTrue(self.state().manifest.exists())
        self.assertEqual(self.state().record.blob.read_bytes(), self.source.read_bytes())

    def test_source_replaced_during_read_does_not_adopt_new_baseline(self):
        original = fingerprint(self.source)
        real = plugin.fingerprint
        def changing(path):
            if path == self.source and real(path) == original:
                self.source.write_bytes(package(text="changed during read registration"))
                return original
            return real(path)
        with patch.object(plugin, "fingerprint", side_effect=changing):
            with self.assertRaisesRegex(SaveError, "正在保存"):
                plugin.saved_snapshot(self.source)

    def test_target_change_during_source_read_keeps_external_and_pending_bytes(self):
        self.enable()
        state = self.state()
        real = plugin.saved_snapshot
        external = package(text="external copy changed while source was read")
        def race(path):
            content = real(path)
            state.plan.target.write_bytes(external)
            return content
        with patch.object(plugin, "saved_snapshot", side_effect=race):
            self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), external)
        self.assertEqual(state.blob.read_bytes(), package())
        self.assertIsNone(state.record.blob)

    def test_interruption_before_manifest_keeps_orphan_and_blocks_reopen(self):
        self.enable()
        state = self.state()
        real = plugin.durable_replace
        def interrupted(path, data):
            if path == state.manifest:
                raise OSError("manifest write interrupted")
            real(path, data)
        with patch.object(plugin, "durable_replace", side_effect=interrupted):
            self.runtime.tick()
            self.runtime.shutdown()
        blobs = list(state.directory.glob("*.document"))
        self.assertEqual(len(blobs), 1)
        self.assertEqual(blobs[0].read_bytes(), package())
        self.assertFalse(state.manifest.exists())
        other = plugin.Copies(self.settings, root=self.root / "revisions")
        self.addCleanup(other.shutdown)
        with self.assertRaisesRegex(SaveError, "保留修订"):
            other.enable(self.info(), "wordcraft", str(self.settings.copy_directory), 5)
        self.assertEqual(other.pending()[0]["label"], "修订写入中断")

    def test_pause_and_close_flush_early_then_respect_publication_backoff(self):
        for action in ("pause", "close"):
            for interval in (1, 180):
                with self.subTest(action=action, interval=interval):
                    self.now = 0
                    self.enable(interval=interval, directory=str(self.mount / f"{action}-{interval}"))
                    self.runtime.tick()
                    state = self.state()
                    if action == "pause":
                        self.command("pause")
                    else:
                        self.runtime.handle("events/documentClosed", self.info())
                    attempts = []

                    def fail(*args):
                        attempts.append(self.now)
                        raise OSError("disk full")

                    with patch("twodrive_office.local_save.atomic_write", side_effect=fail):
                        for self.now in range(1, 32):
                            self.runtime.tick()
                    self.assertIn("disk full", state.error)
                    self.assertEqual(state.record.blob.read_bytes(), self.source.read_bytes())
                    self.assertTrue(state.manifest.exists())
                    self.assertTrue(state.record.manifest.exists())
                    self.assertIn(state, self.runtime.manager().retired)
                    self.assertEqual(attempts, [1, 3, 7, 15, 31])
                    self.now = 62
                    self.runtime.tick()
                    self.assertFalse(state.plan.target.exists())
                    self.now = 63
                    self.runtime.tick()
                    self.assertEqual(state.plan.target.read_bytes(), self.source.read_bytes())
                    self.assertFalse(state.manifest.exists())
                    self.assertFalse(state.record.manifest.exists())
                    self.assertNotIn(state, self.runtime.manager().retired)

    def test_pause_and_close_keep_failed_final_capture_across_multiple_ticks(self):
        for action in ("pause", "close"):
            with self.subTest(action=action):
                runtime = plugin.Plugin(self.settings, root=self.root / action, clock=lambda: self.now)
                runtime.handle("initialize", initialization())
                self.addCleanup(runtime.shutdown)
                manager = runtime.manager()
                state = manager.enable(self.info(), "wordcraft", str(self.mount / action), 5)
                if action == "pause":
                    manager.disable("doc-1")
                else:
                    runtime.handle("events/documentClosed", self.info())
                real = plugin.durable_replace
                def interrupted(path, content):
                    if path == state.manifest:
                        raise OSError("interrupted final manifest")
                    real(path, content)
                with patch.object(plugin, "durable_replace", side_effect=interrupted):
                    for _ in range(5):
                        runtime.tick()
                        self.assertTrue(state.final_capture)
                        self.assertIn("interrupted final manifest", state.error)
                        self.assertEqual(len(list(state.directory.glob("*.document"))), 1)
                        self.assertTrue(manager.status("doc-1")["pending"])
                        self.assertIn(state, manager.retired)
                # A successful final capture clears the failure and permits cleanup.
                runtime.tick()
                self.assertFalse(state.final_capture)
                self.assertEqual(state.error, "")
                self.assertEqual(state.plan.target.read_bytes(), package())
                self.assertFalse(state.directory.exists())
                self.assertNotIn(state, manager.retired)
                runtime.shutdown()

    def test_retired_cleanup_preserves_unregistered_blob_after_later_success(self):
        self.enable()
        state = self.state()
        self.command("pause")
        real = plugin.durable_replace
        def interrupted(path, content):
            if path == state.manifest:
                raise OSError("first manifest interrupted")
            real(path, content)
        with patch.object(plugin, "durable_replace", side_effect=interrupted):
            self.runtime.tick()
        orphan = next(state.directory.glob("*.document"))
        before = orphan.read_bytes()
        newer = package(text="newer native save after failed final capture")
        self.source.write_bytes(newer)
        for _ in range(5):
            self.runtime.tick()
            self.assertEqual(orphan.read_bytes(), before)
            self.assertIn(state, self.runtime.manager().retired)
        self.assertFalse(state.final_capture)
        self.assertFalse(state.manifest.exists())
        self.assertEqual(state.plan.target.read_bytes(), newer)
        self.assertTrue(self.runtime.manager().status("doc-1")["pending"])

    def test_save_as_retirement_does_not_clear_prior_capture_failure(self):
        self.enable()
        state = self.state()
        with patch.object(plugin, "durable_replace", side_effect=OSError("disk full")):
            self.runtime.tick()
        self.runtime.handle("events/documentSaved", self.info(path=str(self.root / "other.docx")))
        for _ in range(3):
            self.runtime.tick()
            self.assertIn("disk full", state.error)
            self.assertIn(state, self.runtime.manager().retired)

    def test_corrupt_source_and_changed_recovery_digest_are_refused(self):
        self.enable()
        state = self.state()
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")):
            self.runtime.tick()
            self.runtime.shutdown()
        state.blob.write_bytes(b"damaged recovery")
        with self.assertRaisesRegex(SaveError, "校验失败"):
            plugin.export_revision(state.directory.name, self.root / "new.docx", root=self.root / "revisions")
        self.assertTrue(state.manifest.exists())
        self.assertFalse((self.root / "new.docx").exists())
        self.source.write_bytes(b"unfinished ZIP")
        with self.assertRaises(SaveError):
            plugin.saved_snapshot(self.source)

    def test_macro_and_encrypted_odf_disk_revisions_never_publish(self):
        self.enable()
        data = io.BytesIO(package())
        with zipfile.ZipFile(data, "a") as archive:
            archive.writestr("word/vbaProject.bin", b"macro")
        self.source.write_bytes(data.getvalue())
        self.runtime.tick()
        self.assertIn("宏", self.state().error)
        self.assertFalse(self.state().plan.target.exists())
        odf = self.root / "encrypted.odt"
        data = io.BytesIO(package("odt"))
        with zipfile.ZipFile(data, "a") as archive:
            archive.writestr("META-INF/manifest.xml", "<manifest><encryption-data/></manifest>")
        odf.write_bytes(data.getvalue())
        with self.assertRaisesRegex(SaveError, "加密"):
            plugin.saved_snapshot(odf)

    def test_paused_offline_status_still_reports_retained_data(self):
        self.enable()
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")):
            self.runtime.tick()
            self.command("pause")
            self.runtime.tick()
        status = self.command("status")["result"]
        self.assertFalse(status["enabled"])
        self.assertTrue(status["pending"])
        self.assertIn("offline", status["error"])
        self.assertIn("已暂停", status["status"])

    def test_save_as_pauses_without_retargeting_and_close_flushes(self):
        self.enable()
        self.runtime.tick()
        state = self.state()
        self.runtime.handle("events/documentSaved", self.info(path=str(self.root / "new.docx")))
        self.assertFalse(self.command("status", info=self.info(path=str(self.root / "new.docx")))["result"]["enabled"])
        self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), package())
        self.enable()
        newer = package(text="final disk version")
        self.source.write_bytes(newer)
        state = self.state()
        self.runtime.handle("events/documentClosed", self.info())
        self.runtime.tick()
        self.assertEqual(state.plan.target.read_bytes(), newer)
        self.assertFalse(self.runtime.manager().retired)

    def test_same_target_cannot_be_owned_by_another_process_session(self):
        self.enable()
        other = plugin.Copies(self.settings, root=self.root / "revisions")
        self.addCleanup(other.shutdown)
        with self.assertRaises(SaveError):
            other.enable(self.info(id="doc-2"), "wordcraft", str(self.settings.copy_directory), 5)

    def test_export_never_overwrites_or_discards_either_pending_revision(self):
        self.enable()
        state = self.state()
        with patch.object(Settings, "check_mount", side_effect=SaveError("offline")):
            self.runtime.tick()
            self.runtime.shutdown()
        content_a = state.blob.read_bytes()
        # A different/older state root can have another pending version for the same target.
        other = plugin.Copies(self.settings, root=self.root / "older-root", queue_root=self.root / "other-queue")
        self.addCleanup(other.shutdown)
        self.source.write_bytes(package(text="distinct pending B"))
        state_b = other.enable(self.info(), "wordcraft", str(self.settings.copy_directory), 5)
        other.tick()
        pending_b = state_b.record.blob.read_bytes()
        output = self.root / "recovered.docx"
        plugin.export_revision(state.directory.name, output, root=self.root / "revisions")
        self.assertEqual(output.read_bytes(), content_a)
        self.assertEqual(output.stat().st_mode & 0o777, 0o600)
        with self.assertRaises(FileExistsError):
            plugin.export_revision(state.directory.name, output, root=self.root / "revisions")
        with self.assertRaisesRegex(SaveError, "挂载目录外"):
            plugin.export_revision(state.directory.name, self.mount / "recovered.docx", root=self.root / "revisions")
        self.assertEqual(state_b.record.blob.read_bytes(), pending_b)
        self.assertEqual(state.blob.read_bytes(), content_a)

    def test_bad_host_and_unsaved_or_invalid_apply_fail_closed(self):
        for host in (None, [], {"features": {}}, {"id": "wordcraft", "protocol": "2.1", "features": []}):
            with self.subTest(host=host), self.assertRaises(SaveError):
                plugin.Plugin(self.settings).handle("initialize", {"protocolVersion": 1, "host": host})
        for interval in (True, 0, 3601, float("nan")):
            with self.subTest(interval=interval), self.assertRaises(SaveError):
                self.enable(interval=interval)
        with self.assertRaisesRegex(SaveError, "先在编辑器保存"):
            self.enable(info=self.info(path=None))
        self.assertFalse(self.runtime.manager().active)

    def test_jsonrpc_errors_notifications_shutdown_and_frame_limit(self):
        frames = [b"bad json\n", b"[]\n", b'{"jsonrpc":"2.0","id":[],"method":"status"}\n',
                  json.dumps({"jsonrpc": "2.0", "id": 1, "method": "unknown"}).encode() + b"\n",
                  b'{"jsonrpc":"2.0","method":"events/documentOpened","params":{}}\n',
                  b'{"jsonrpc":"2.0","id":8,"result":{}}\n',
                  b'{"jsonrpc":"2.0","method":"shutdown"}\n']
        output = io.BytesIO()
        plugin.serve(io.BytesIO(b"".join(frames)), output, self.runtime)
        responses = [json.loads(line) for line in output.getvalue().splitlines()]
        self.assertEqual([r["error"]["code"] for r in responses], [-32700, -32600, -32600, -32601])
        output = io.BytesIO()
        plugin.serve(io.BytesIO(b"x" * (plugin.MAX_LINE + 1)), output, self.runtime)
        self.assertEqual(output.getvalue(), b"")

    def test_host_checker_does_not_install_or_start_gui(self):
        before = set(self.root.rglob("*"))
        completed = subprocess.CompletedProcess([], 0, "plugins.list\nplugins.load\n")
        with patch("scripts.install_artcraft.subprocess.run", return_value=completed) as run:
            result = check({"wordcraft": "/mock/cli"})
        self.assertTrue(result["wordcraft"]["host_commands"])
        self.assertFalse(result["deckcraft"]["host_commands"])
        self.assertEqual(run.call_args.args[0], ["/mock/cli", "commands"])
        self.assertNotIn("DISPLAY", run.call_args.kwargs["env"])
        self.assertFalse(Path(run.call_args.kwargs["env"]["XDG_CONFIG_HOME"]).exists())
        self.assertEqual(set(self.root.rglob("*")), before)

    def test_real_subprocess_all_hosts_exit_on_eof_or_shutdown(self):
        for app in plugin.APPS:
            with self.subTest(app=app):
                env = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "XDG_CONFIG_HOME": str(self.root / "config"),
                       "XDG_STATE_HOME": str(self.root / app)}
                self.settings.save(self.root / "config/twodrive-office/settings.json")
                for shutdown in (False, True):
                    frames = [{"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": initialization(app)}]
                    if shutdown:
                        frames.append({"jsonrpc": "2.0", "method": "shutdown"})
                    completed = subprocess.run([sys.executable, "-B", str(ROOT / "artcraft/main.py")],
                        input=b"".join(json.dumps(f).encode() + b"\n" for f in frames), env=env,
                        capture_output=True, timeout=5, check=True)
                    response = json.loads(completed.stdout)
                    self.assertEqual(response["result"]["protocolVersion"], 1)
                    self.assertEqual(completed.stderr, b"")


if __name__ == "__main__":
    unittest.main()
