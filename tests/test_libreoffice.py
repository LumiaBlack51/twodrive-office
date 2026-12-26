"""Exercise the UNO event adapter with temporary documents, without loading an editor."""
import gc
import importlib.util
import io
import json
import os
import stat
import sys
import tempfile
import unittest
import weakref
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch
from urllib.parse import unquote, urlsplit

from twodrive_office.local_save import LocalSaveQueue, read_verified_blob
from twodrive_office.policy import SaveError, Settings, fingerprint


def load_adapter():
    modules = {
        "uno": SimpleNamespace(createUnoStruct=lambda name: SimpleNamespace(),
                               systemPathToFileUrl=lambda path: Path(path).as_uri(),
                               fileUrlToSystemPath=lambda url: unquote(urlsplit(url).path)),
        "unohelper": SimpleNamespace(Base=type("Base", (), {}),
                                     ImplementationHelper=lambda: SimpleNamespace(addImplementation=lambda *args: None)),
    }
    for package, names in {
        "awt": "XCallback", "document": "XDocumentEventListener",
        "frame": "XDispatch XDispatchProvider XStatusListener FeatureStateEvent",
        "lang": "XInitialization XServiceInfo", "task": "XJob XJobExecutor XInteractionHandler",
        "util": "XModifyListener",
    }.items():
        modules["com.sun.star." + package] = SimpleNamespace(**{name: type(name, (), {}) for name in names.split()})
    path = Path(__file__).resolve().parents[1] / "libreoffice" / "AutoSave.py"
    spec = importlib.util.spec_from_file_location("autosave_test", path)
    module = importlib.util.module_from_spec(spec)
    with patch.dict(sys.modules, modules), patch.object(sys, "path", list(sys.path)):
        spec.loader.exec_module(module)
    return module


def workbook(version, year=2020):
    stream = io.BytesIO()
    with zipfile.ZipFile(stream, "w") as package:
        for name, data in (("[Content_Types].xml", "<Types/>"), ("xl/workbook.xml", "<workbook/>"),
                           ("xl/worksheets/sheet1.xml", f"<worksheet><f>1+{version}</f></worksheet>")):
            package.writestr(zipfile.ZipInfo(name, (year, 1, 1, 0, 0, 0)), data)
    return stream.getvalue()


class Model(SimpleNamespace):
    """Weak-referenceable UNO stand-in."""


class LibreOfficeEvents(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        root = Path(temp.name)
        mount = root / "mount"
        mount.mkdir()
        self.original = mount / "book.xlsx"
        self.original.write_bytes(workbook(1))
        self.now = 0
        adapter = self.adapter = load_adapter()
        adapter.time = SimpleNamespace(monotonic=lambda: self.now)
        settings = Settings(mount, mount / "copies")
        config = patch.object(Settings, "load", return_value=settings)
        config.start()
        self.addCleanup(config.stop)
        mounted = patch("os.path.ismount", return_value=True)
        self.mounted = mounted.start()
        self.addCleanup(mounted.stop)
        manager = self.manager = adapter._manager = adapter.Manager.__new__(adapter.Manager)
        manager.dispatchers, manager.states, manager.settings = [], [], settings
        manager.local_saves = LocalSaveQueue(settings, root / "state", lambda: self.now)
        self.addCleanup(manager.local_saves.shutdown)
        doc = self.doc = Model(path=self.original, modified=False, content=workbook(1))
        doc.getURL = lambda: doc.path.as_uri()
        doc.getTitle = lambda: doc.path.name
        doc.isModified = lambda: doc.modified
        doc.setModified = lambda value: setattr(doc, "modified", value)
        doc.isReadonly = lambda: False
        doc.getArgs = lambda: ()
        doc.addModifyListener = lambda listener: None
        doc.storeToURL = lambda url, args: Path(adapter.uno.fileUrlToSystemPath(url)).write_bytes(doc.content)
        doc.storeSelf = lambda args: doc.path.write_bytes(doc.content)
        self.state = adapter.DocumentState(manager, doc)
        manager.states.append(self.state)
        self.state.enable()

    def edit(self, content):
        self.doc.content, self.doc.modified = content, True
        self.state.modified(None)

    def tick(self):
        self.now += 2
        self.manager.notify(None)

    def event(self, name):
        self.manager.documentEventOccured(SimpleNamespace(EventName=name, Source=self.doc))

    def run_timer(self, seconds):
        deadline = self.now + seconds
        callbacks = []

        def sleep(delay):
            self.now += delay
            self.manager.running = self.now < deadline

        def deliver(target, data):
            callbacks.append(self.now)
            target.notify(data)

        self.adapter.time.sleep = sleep
        self.manager.callback = SimpleNamespace(addCallback=deliver)
        self.manager.queued, self.manager.running = False, True
        self.manager.timer()
        self.assertEqual(self.now, deadline)
        return callbacks

    def test_timer_skips_closed_original_awaiting_recovery(self):
        self.edit(workbook(2))
        self.tick()
        self.mounted.return_value = False
        self.event("OnPrepareUnload")
        self.state.disposing(None)
        self.mounted.return_value = True
        self.assertEqual(len(self.run_timer(600)), 0)
        self.assertTrue(self.manager.local_saves.pending())
        self.assertEqual(self.original.read_bytes(), workbook(1))
        self.assertEqual(self.state.local.blob.read_bytes(), workbook(2))

    def test_failed_close_releases_model_and_waits_for_recovery_after_restart(self):
        self.edit(workbook(2))
        self.tick()
        record = self.state.local
        state, model = weakref.ref(self.state), weakref.ref(self.doc)
        self.mounted.return_value = False
        self.event("OnPrepareUnload")
        self.state.disposing(None)
        del self.state, self.doc
        gc.collect()
        self.mounted.return_value = True
        with patch("twodrive_office.local_save.read_verified_blob", wraps=read_verified_blob) as read:
            for _ in range(2400):
                self.now += 0.25
                self.manager.notify(None)
            self.assertEqual(read.call_count, 0)
        self.assertIsNone(state())
        self.assertIsNone(model())
        self.assertFalse(record.guard.closed)
        with self.assertRaises(SaveError):
            record.publish(force=True)
        self.assertEqual(self.original.read_bytes(), workbook(1))
        self.assertTrue(record.manifest.exists())
        self.assertEqual(record.blob.read_bytes(), workbook(2))

        queue = self.manager.local_saves
        queue.shutdown()
        restarted = LocalSaveQueue(queue.settings, queue.root, lambda: self.now)
        self.addCleanup(restarted.shutdown)
        restarted.tick()
        self.assertEqual(self.original.read_bytes(), workbook(1))
        restarted.allow_recovery()
        restarted.tick()
        self.assertEqual(self.original.read_bytes(), workbook(2))
        self.assertFalse(restarted.pending())

    def test_disposed_model_during_final_save_preserves_revision_and_detaches(self):
        self.edit(workbook(2))
        self.tick()
        record = self.state.local
        self.doc.isModified = Mock(side_effect=RuntimeError("model disposed"))
        self.state.disposing(None)
        self.assertNotIn(self.state, self.manager.states)
        self.assertFalse(record.auto_publish)
        self.assertTrue(record.manifest.exists())
        self.assertEqual(record.blob.read_bytes(), workbook(2))
        self.assertEqual(self.original.read_bytes(), workbook(1))

    def test_paused_original_does_not_retry_after_failed_final_save(self):
        self.edit(workbook(2))
        self.tick()
        record = self.state.local
        self.mounted.return_value = False
        self.state.disable()
        self.mounted.return_value = True
        self.now += 200
        with patch.object(record, "verify_blob", wraps=record.verify_blob) as verify:
            self.manager.notify(None)
            verify.assert_not_called()
        with self.assertRaises(SaveError):
            record.publish(force=True)
        self.assertTrue(record.manifest.exists())
        self.assertEqual(self.original.read_bytes(), workbook(1))

    def test_closed_copy_still_retries_on_reconnect(self):
        self.doc.path = self.original.parent.parent / "outside.xlsx"
        self.doc.path.write_bytes(workbook(1))
        self.state.enable()
        self.edit(workbook(2))
        self.tick()
        record = self.state.local
        self.mounted.return_value = False
        self.state.disposing(None)
        self.assertTrue(record.manifest.exists())
        self.assertEqual(self.run_timer(180), [record.due_at])
        self.assertTrue(record.manifest.exists())
        self.mounted.return_value = True
        retry_at = record.retry_at
        self.assertEqual(self.run_timer(60), [retry_at])
        self.assertEqual(record.plan.target.read_bytes(), workbook(2))
        self.assertEqual(self.doc.path.read_bytes(), workbook(1))
        self.assertFalse(self.manager.local_saves.pending())

    def test_idle_dispatchers_release_frames_and_stop_querying_controllers(self):
        url = SimpleNamespace(Protocol="twodrive:", Path="Toggle", Complete="twodrive:Toggle")
        listener = SimpleNamespace(statusChanged=lambda event: None)
        query = Mock(return_value=SimpleNamespace(getModel=lambda: None))
        frames = []
        for i in range(101):
            frame = Model(getController=query)
            frames.append(weakref.ref(frame))
            dispatcher = self.adapter.AutoSave(None)
            dispatcher.initialize((frame,))
            self.assertIs(dispatcher.queryDispatch(url, "", 0), dispatcher)
            if i:  # Leave one dispatcher without any subscription.
                dispatcher.addStatusListener(listener, url)
                dispatcher.removeStatusListener(listener, url)
            del dispatcher, frame
        gc.collect()
        query.reset_mock()
        for _ in range(20):
            self.manager.refresh()
        self.assertEqual(query.call_count, 0)
        self.assertFalse(any(frame() for frame in frames))

    def test_status_registration_tracks_active_listeners_and_handles_failed_callbacks(self):
        url = SimpleNamespace(Protocol="twodrive:", Path="Toggle", Complete="twodrive:Toggle")
        dispatcher = self.adapter.AutoSave(None).queryDispatch(url, "", 0)
        active, failed = Mock(), Mock()
        failed.statusChanged.side_effect = RuntimeError("disposed")
        dispatcher.addStatusListener(active, url)
        dispatcher.addStatusListener(failed, url)
        self.assertEqual(self.manager.dispatchers, [dispatcher])
        dispatcher.removeStatusListener(active, url)
        self.assertEqual(self.manager.dispatchers, [])
        dispatcher.addStatusListener(failed, url)
        self.assertEqual(self.manager.dispatchers, [])
        dispatcher.addStatusListener(active, url)
        active.statusChanged.reset_mock()
        self.manager.refresh()
        active.statusChanged.assert_called_once()
        dispatcher.removeStatusListener(active, url)
        self.assertEqual(self.manager.dispatchers, [])

    def test_undo_after_native_save_restages_even_when_only_zip_dates_changed(self):
        self.edit(workbook(2))
        self.tick()
        self.assertEqual(self.state.local.blob.read_bytes(), workbook(2))
        self.edit(workbook(3))
        self.doc.storeSelf(())
        self.doc.modified = False
        self.event("OnSaveDone")
        self.assertFalse(self.state.local.manifest.exists())
        self.assertEqual(self.original.read_bytes(), workbook(3))
        undo = workbook(2, year=2024)
        self.edit(undo)
        self.tick()
        self.assertTrue(self.state.local.blob)
        self.assertEqual(self.state.local.blob.read_bytes(), undo)
        self.assertFalse(self.doc.modified)
        self.event("OnPrepareUnload")
        self.assertEqual(self.original.read_bytes(), undo)
        self.assertFalse(self.manager.local_saves.pending())

    def test_undo_after_manifest_directory_sync_failure_survives_recovery(self):
        queue, record = self.manager.local_saves, self.state.local
        self.edit(workbook(2))
        self.tick()
        record.publish(force=True)
        self.assertIsNone(record.blob)
        self.assertEqual(self.original.read_bytes(), workbook(2))

        fsync = os.fsync
        def fail_after_rename(fd):
            if stat.S_ISDIR(os.fstat(fd).st_mode) and record.manifest.exists():
                raise OSError("directory sync failed")
            fsync(fd)

        self.edit(workbook(3))
        with patch("os.fsync", fail_after_rename):
            self.tick()
        self.assertTrue(self.doc.modified)
        self.assertIn("保存失败", self.state.status)
        failed = record.directory / json.loads(record.manifest.read_text())["blob"]
        self.assertEqual(failed.read_bytes(), workbook(3))
        self.assertTrue(queue.pending())

        self.edit(workbook(2))
        self.tick()
        self.assertFalse(self.doc.modified)
        self.assertIn("待同步", self.state.status)
        self.assertTrue(queue.pending())
        self.assertEqual(record.verify_blob(), workbook(2))
        self.event("OnPrepareUnload")
        self.state.disposing(None)
        queue.shutdown()
        restarted = LocalSaveQueue(queue.settings, queue.root, lambda: self.now)
        self.addCleanup(restarted.shutdown)
        restarted.allow_recovery()
        restarted.tick()
        self.assertEqual(self.original.read_bytes(), workbook(2))
        self.assertFalse(restarted.pending())

    def test_save_as_does_not_acknowledge_old_target_or_redirect_its_writer(self):
        self.edit(workbook(2))
        self.tick()
        previous = self.state.local
        self.doc.path = self.original.with_name("renamed.xlsx")
        self.edit(workbook(3))
        self.doc.storeSelf(())
        self.doc.modified = False
        self.event("OnSaveAsDone")
        self.assertFalse(self.state.enabled)
        self.assertEqual(previous.blob.read_bytes(), workbook(2))
        self.assertTrue(previous.manifest.exists())
        self.state.enable()
        self.edit(workbook(4))
        self.tick()
        self.now += 200
        self.manager.notify(None)
        self.assertEqual(self.original.read_bytes(), workbook(1))
        self.assertEqual(previous.blob.read_bytes(), workbook(2))
        self.assertEqual(self.doc.path.read_bytes(), workbook(4))

    def test_failed_reopen_detaches_the_released_record(self):
        previous = self.state.local
        queue = self.manager.local_saves
        self.edit(workbook(2))
        self.tick()
        with patch.object(queue, "open", side_effect=SaveError("target unavailable")), self.assertRaises(SaveError):
            self.state.enable()
        self.assertTrue(previous.closed)
        self.assertFalse(self.state.enabled)
        self.assertIsNone(self.state.local)
        self.assertEqual(self.original.read_bytes(), workbook(2))
        current = queue.open(previous.plan, fingerprint(self.original))
        current.stage(workbook(3))
        self.edit(workbook(4))
        self.tick()
        self.event("OnPrepareUnload")
        self.assertTrue(self.doc.modified)
        self.assertTrue(current.manifest.exists())
        self.assertEqual(current.blob.read_bytes(), workbook(3))
        self.assertEqual(self.original.read_bytes(), workbook(2))

    def test_reopening_uses_the_target_identity_after_final_publication(self):
        self.edit(workbook(2))
        self.tick()
        self.state.enable()
        self.assertEqual(self.original.read_bytes(), workbook(2))
        self.edit(workbook(3))
        self.tick()
        self.assertFalse(self.state.error)
        self.assertEqual(self.state.local.blob.read_bytes(), workbook(3))

    def test_pending_and_failed_edits_never_show_previous_publication_as_current(self):
        self.edit(workbook(2))
        self.tick()
        self.edit(workbook(3))
        self.doc.storeSelf(())
        self.doc.modified = False
        self.event("OnSaveDone")
        self.edit(workbook(4))
        self.tick()
        self.assertEqual(self.state.local.blob.read_bytes(), workbook(4))
        self.state.local.publish(force=True)
        self.manager.notify(None)
        self.assertIn("已提交", self.state.status)
        self.edit(workbook(5))
        self.manager.notify(None)
        self.assertIn("待保存", self.state.status)
        self.mounted.return_value = False
        self.tick()
        self.assertIn("挂载已断开", self.state.status)
        self.assertTrue(self.doc.modified)
        self.assertLess(self.state.pending.saved_revision, self.state.pending.revision)
        self.assertEqual(self.original.read_bytes(), workbook(4))
        self.mounted.return_value = True
        self.tick()
        self.assertIn("待同步", self.state.status)
        self.assertFalse(self.doc.modified)
        self.assertEqual(self.state.local.blob.read_bytes(), workbook(5))
        self.now += 180
        self.manager.notify(None)
        self.assertEqual(self.original.read_bytes(), workbook(5))
        self.assertIn("已提交", self.state.status)

    def test_invalid_export_and_failed_stage_keep_dirty_and_report_failure(self):
        self.edit(workbook(2))
        self.tick()
        self.state.local.publish(force=True)
        self.edit(b"invalid export")
        self.tick()
        self.assertIn("完整的办公文档", self.state.status)
        self.assertTrue(self.doc.modified)
        self.edit(workbook(3))
        with patch.object(self.state.local, "stage", side_effect=OSError("disk full")):
            self.tick()
        self.assertIn("保存失败", self.state.status)
        self.assertTrue(self.doc.modified)
        self.assertEqual(self.original.read_bytes(), workbook(2))

    def test_same_content_does_not_acknowledge_unexpected_manifest(self):
        self.edit(workbook(2))
        self.tick()
        self.state.local.publish(force=True)
        self.state.local.manifest.write_bytes(b"{}")
        self.edit(workbook(2))
        self.tick()
        self.assertTrue(self.doc.modified)
        self.assertIn("暂存清单", self.state.status)
        self.assertEqual(self.state.local.manifest.read_bytes(), b"{}")
        self.assertTrue(self.manager.local_saves.pending())

    def test_same_content_does_not_acknowledge_damaged_pending_file(self):
        self.edit(workbook(2))
        self.tick()
        self.state.local.blob.write_bytes(b"damaged")
        self.edit(workbook(2, year=2024))
        self.tick()
        self.assertTrue(self.doc.modified)
        self.assertEqual(self.state.status, self.state.error)
        self.assertIn("校验失败", self.state.error)
        self.assertTrue(self.state.local.manifest.exists())
        self.assertEqual(self.original.read_bytes(), workbook(1))
