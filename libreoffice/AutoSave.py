"""UNO extension entrypoint. Model operations run only on LibreOffice's UI thread."""
import sys
import os
import threading
import time
import uuid
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import uno
import unohelper
from com.sun.star.awt import XCallback
from com.sun.star.document import XDocumentEventListener
from com.sun.star.frame import XDispatch, XDispatchProvider, XStatusListener, FeatureStateEvent
from com.sun.star.lang import XInitialization, XServiceInfo
from com.sun.star.task import XJob, XJobExecutor, XInteractionHandler
from com.sun.star.util import XModifyListener

from twodrive_office.policy import Settings, SaveError, check_source, fingerprint, plan_save, prepare_target, normalized, within
from twodrive_office.scheduler import PendingSave
from twodrive_office.local_save import LocalSaveQueue
from twodrive_office.bridge import validate_document, document_content_digest

IMPLEMENTATION = "org.twodrive.office.AutoSave"
PROTOCOL = "twodrive:"
_manager = None


def prop(name, value):
    result = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    result.Name, result.Value = name, value
    return result


def closed_original():
    raise SaveError("原位保存会话已结束，请在退出编辑器后恢复本地版本")


class AbortInteraction(unohelper.Base, XInteractionHandler):
    def handle(self, request):
        # Never display password, overwrite, format or network dialogs on a timer.
        for continuation in request.getContinuations():
            abort = continuation.queryInterface(uno.getTypeByName("com.sun.star.task.XInteractionAbort"))
            if abort:
                abort.select()
                return


class DocumentState(unohelper.Base, XModifyListener):
    def __init__(self, manager, document):
        self.manager, self.document = manager, document
        self.document_id = str(uuid.uuid4())
        self.enabled = self.saving = self.closed = False
        self.plan = self.local = None
        self.content_digest = None
        self.error = ""
        self.status = "自动保存：关"
        self.auto_source = None
        self.manually_disabled = False
        self.pending = PendingSave(manager.settings.debounce_seconds, manager.settings.max_wait_seconds)
        document.addModifyListener(self)

    def modified(self, event):
        if self.enabled and not self.saving and not self.closed:
            self.pending.changed(time.monotonic())

    def disposing(self, event):
        if self.local:
            self.close_local(self.local)
        self.closed = True
        self.enabled = False
        self.manager.states = [state for state in self.manager.states if state is not self]

    def source(self):
        url = self.document.getURL()
        if not url:
            return None
        if not url.startswith("file:"):
            raise SaveError("此文档不是本地文件，请先保存为本地文件")
        return Path(uno.fileUrlToSystemPath(url))

    def format(self):
        source = self.source()
        if source:
            return source.suffix.lstrip(".").lower()
        if self.document.supportsService("com.sun.star.text.TextDocument"):
            return "odt"
        if self.document.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
            return "ods"
        if self.document.supportsService("com.sun.star.presentation.PresentationDocument"):
            return "odp"
        raise SaveError("目前支持 Writer、Calc、Impress")

    def auto_enable(self):
        if self.enabled or self.closed or self.manually_disabled:
            return
        try:
            source = self.source()
            if not source or source == self.auto_source:
                return
            settings = Settings.load()
            if os.environ.get("TWODRIVE_OFFICE_DEBUG") == "1":
                print("TwoDrive auto-enable check:", source, settings.mount_root, flush=True)
            if not within(normalized(source), normalized(settings.mount_root)):
                self.auto_source = source
                return
            self.enable()
            self.auto_source = source
            if not self.document.isModified():
                self.pending.succeeded(self.pending.revision, time.monotonic())
                self.status = "自动保存：开（TwoDrive 内文档），等待修改"
        except Exception as exc:
            self.enabled = False
            self.status = "自动保存未开启：" + (str(exc) if isinstance(exc, SaveError) else "请检查 TwoDrive 设置")
            if os.environ.get("TWODRIVE_OFFICE_DEBUG") == "1":
                print("TwoDrive auto-enable failed:", repr(exc), flush=True)

    def close_local(self, record):
        self.manager.local_saves.close(record)
        with record.lock:
            if record.plan.in_place and record.blob:
                # The native writer can no longer save this model. Keep its lock
                # and revision for recovery. A missing writer would allow replace.
                record.auto_publish = False
                record.writer = closed_original

    def disable(self):
        record = self.local
        try:
            self.close_local(record)
        finally:
            # Even if reopening fails, never use a record whose lock was released.
            self.local = self.content_digest = None
            self.enabled, self.manually_disabled = False, True
            self.status = "自动保存：关；本地待同步版本已保留" if record.blob else "自动保存：关"

    def enable(self, copy_directory=None):
        settings = Settings.load()
        source = self.source()
        plan = plan_save(settings, source, self.document.getTitle(),
                         self.document_id, self.format(), copy_directory)
        if plan.in_place and self.document.isReadonly():
            raise SaveError("当前文档只读，请以可编辑方式打开")
        # Existing encryption credentials cannot be retained in a standalone exported copy.
        if any(p.Name in ("Password", "EncryptionData") and p.Value for p in self.document.getArgs()):
            raise SaveError("加密文档暂不支持自动保存，请手动保存")
        if self.local:
            self.disable()
        self.manager.local_saves.settings = self.manager.settings = settings
        # Closing can publish the previous revision and change this fingerprint.
        self.local = self.manager.local_saves.open(plan, fingerprint(plan.target))
        self.plan = plan
        if self.plan.in_place:
            # A failed publication can outlive this session and its document URL.
            self.local.writer = lambda record=self.local: self.publish_original(record)
        self.content_digest = None
        self.enabled_source = source
        self.pending = PendingSave(self.manager.settings.debounce_seconds, self.manager.settings.max_wait_seconds)
        self.enabled, self.manually_disabled, self.error = True, False, ""
        self.pending.changed(time.monotonic())
        self.status = "自动保存：开，待保存"

    def checked_source(self):
        source = self.source()
        if source != self.enabled_source or (self.plan.in_place and normalized(source) != self.plan.target):
            self.enabled = False
            self.manually_disabled = True
            raise SaveError("文档已另存为新文件，请重新开启自动保存")
        return source

    def native_saved(self):
        # Save As to another URL must never acknowledge the old file's revision.
        self.checked_source()
        if not self.plan.in_place:
            return
        prepare_target(self.local.settings, self.plan)
        verified = fingerprint(self.plan.target)
        if verified is None:
            raise SaveError("原文件已移动或删除，保存已停止")
        # Ctrl+S may have written a different model since our last export.
        # Undo to that export must stage it again before clearing the dirty flag.
        self.content_digest = None
        self.local.native_saved(verified)
        self.pending.succeeded(self.pending.revision, time.monotonic())
        self.status, self.error = "已本地保存，云端由 TwoDrive 同步", ""

    def publish_original(self, record):
        # Keep LibreOffice's native medium/file identity current. Replacing its
        # file behind its back would make the next Ctrl+S ask about an external
        # modification. This callback is invoked only on the UNO UI thread.
        was_saving = self.saving
        try:
            # Even read-only UNO calls can fail as the model is being disposed.
            if (record is not self.local or record.plan != self.plan or self.closed or not self.enabled
                    or self.document.isModified()):
                raise SaveError("新修改仍待本地保存；已有本地版本继续保留")
            self.checked_source()
            self.saving = True
            self.document.storeSelf((prop("InteractionHandler", AbortInteraction()),))
            return fingerprint(self.plan.target)
        except SaveError:
            raise
        except Exception as exc:
            raise SaveError("提交 TwoDrive 失败；本地版本继续保留") from exc
        finally:
            self.saving = was_saving

    def save(self):
        if not self.enabled or self.closed or self.saving:
            return
        now, revision = time.monotonic(), self.pending.revision
        self.saving = True
        try:
            check_source(self.checked_source())
            self.local.validate()
            common = (prop("InteractionHandler", AbortInteraction()),)
            filters = {"odt": "writer8", "ods": "calc8", "odp": "impress8",
                       "docx": "Office Open XML Text", "xlsx": "Calc MS Excel 2007 XML",
                       "pptx": "Impress MS PowerPoint 2007 XML"}
            args = common + (prop("Overwrite", True), prop("FilterName", filters[self.plan.extension]))
            was_modified = self.document.isModified()
            with tempfile.TemporaryDirectory(prefix="export-", dir=self.local.directory) as directory:
                target = Path(directory) / ("current." + self.plan.extension)
                try:
                    self.document.storeToURL(uno.systemPathToFileUrl(str(target)), args)
                finally:
                    # Preserve the original's state even if an export filter changes it.
                    if self.document.isModified() != was_modified:
                        self.document.setModified(was_modified)
                content = target.read_bytes()
                validate_document(content, self.plan.extension)
                digest = document_content_digest(content, self.plan.extension)
                if digest != self.content_digest:
                    # Directory sync may fail after pending.json was replaced.
                    # A subsequent undo must then stage the model again.
                    self.content_digest = None
                    self.local.stage(content)
                    self.content_digest = digest
                elif self.local.blob:
                    self.local.verify_blob()
                elif self.local.manifest.exists():
                    raise SaveError("暂存清单与当前版本不符，已保留恢复数据")
            if self.plan.in_place:
                self.document.setModified(False)
            self.pending.succeeded(revision, now)
            self.status, self.error = "已保存本地待同步版本；定时及关闭时提交 TwoDrive", ""
        except Exception as exc:
            if os.environ.get("TWODRIVE_OFFICE_DEBUG") == "1":
                import traceback
                traceback.print_exc()
            self.error = str(exc) if isinstance(exc, SaveError) else "保存失败，修改仍待保存；请检查挂载、权限和文件格式"
            self.status = self.error
            self.pending.failed(now)
        finally:
            self.saving = False
            self.manager.refresh()


class Manager(unohelper.Base, XCallback, XDocumentEventListener):
    def __init__(self, context):
        self.context = context
        self.settings = Settings.load()
        self.local_saves = LocalSaveQueue(self.settings)
        services = context.ServiceManager
        self.desktop = services.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        self.callback = services.createInstanceWithContext("com.sun.star.awt.AsyncCallback", context)
        self.broadcaster = services.createInstanceWithContext("com.sun.star.frame.GlobalEventBroadcaster", context)
        self.broadcaster.addDocumentEventListener(self)
        self.states, self.dispatchers = [], []
        self.queued, self.running = False, True
        components = self.desktop.getComponents().createEnumeration()
        while components.hasMoreElements():
            self.track(components.nextElement())
        self.thread = threading.Thread(target=self.timer, name="TwoDrive-AutoSave", daemon=True)
        self.thread.start()

    def track(self, document):
        try:
            supported = any(document.supportsService(s) for s in (
                "com.sun.star.text.TextDocument", "com.sun.star.sheet.SpreadsheetDocument",
                "com.sun.star.presentation.PresentationDocument"))
            if supported and not any(s.document == document for s in self.states):
                state = DocumentState(self, document)
                self.states.append(state)
                state.auto_enable()
        except Exception:
            pass

    def state_for(self, document):
        self.track(document)
        return next((s for s in self.states if s.document == document), None)

    def current(self, frame=None):
        controller = frame.getController() if frame else None
        document = controller.getModel() if controller else self.desktop.getCurrentComponent()
        return self.state_for(document) if document else None

    def timer(self):
        while self.running:
            time.sleep(0.25)
            if not self.queued and (any(s.enabled for s in self.states) or self.local_saves.has_runnable_work()):
                self.queued = True
                try:
                    self.callback.addCallback(self, None)
                except Exception:
                    self.running = False

    def notify(self, data):
        self.queued = False
        now = time.monotonic()
        for state in list(self.states):
            if state.enabled and not state.closed and state.pending.due(now):
                state.save()
        self.local_saves.tick()
        changed = False
        for state in self.states:
            if not state.enabled or not state.local:
                continue
            previous = state.status
            if state.error:
                state.status = state.error
            elif state.pending.revision > state.pending.saved_revision:
                state.status = "自动保存：开，待保存"
            elif state.local.error:
                state.status = "本地版本已保留；提交 TwoDrive 失败：" + state.local.error
            elif not state.local.blob and state.content_digest:
                state.status = "已提交 TwoDrive，等待云端同步"
            changed |= previous != state.status
        if changed:
            self.refresh()

    def documentEventOccured(self, event):
        if event.EventName in ("OnLoad", "OnNew", "OnViewCreated"):
            self.track(event.Source)
            state = next((s for s in self.states if s.document == event.Source), None)
            if state:
                state.auto_enable()
        elif event.EventName == "OnPrepareUnload":
            state = next((s for s in self.states if s.document == event.Source), None)
            if state and state.enabled and state.pending.revision > state.pending.saved_revision:
                state.save()
            if state and state.local:
                try:
                    state.local.publish(force=True)
                except (SaveError, OSError):
                    pass
        elif event.EventName in ("OnSaveDone", "OnSaveAsDone"):
            state = next((s for s in self.states if s.document == event.Source), None)
            if state and not state.enabled:
                state.auto_enable()
            if state and state.enabled and not state.saving:
                try:
                    state.native_saved()
                except (SaveError, OSError) as exc:
                    state.status = state.error = str(exc)
        self.refresh()

    def disposing(self, event):
        self.running = False

    def refresh(self):
        for dispatcher in list(self.dispatchers):
            dispatcher.update_status()

    def choose_directory(self, initial):
        self.settings.check_mount()
        initial.mkdir(parents=True, exist_ok=True)
        picker = self.context.ServiceManager.createInstanceWithContext("com.sun.star.ui.dialogs.FolderPicker", self.context)
        picker.setTitle("选择 TwoDrive 中的自动保存副本目录")
        picker.setDisplayDirectory(uno.systemPathToFileUrl(str(initial)))
        return Path(uno.fileUrlToSystemPath(picker.getDirectory())) if picker.execute() else None

    def message(self, state, message):
        # Explicit user actions only. Automatic saves report through status, never dialogs.
        try:
            window = state.document.getCurrentController().getFrame().getContainerWindow()
            box_type = uno.Enum("com.sun.star.awt.MessageBoxType", "INFOBOX")
            window.getToolkit().createMessageBox(window, box_type, 1, "TwoDrive 自动保存", message).execute()
        except Exception:
            pass


def manager(context):
    global _manager
    if _manager is None:
        _manager = Manager(context)
    return _manager


class AutoSave(unohelper.Base, XJob, XJobExecutor, XDispatchProvider, XDispatch, XInitialization, XServiceInfo):
    def __init__(self, context):
        self.context, self.frame = context, None
        self.listeners = []

    def initialize(self, arguments):
        if arguments:
            self.frame = arguments[0]

    def execute(self, arguments):
        manager(self.context)
        return None

    def trigger(self, event):
        manager(self.context)

    def queryDispatch(self, url, target, flags):
        if url.Protocol == PROTOCOL:
            manager(self.context)
            return self
        return None

    def queryDispatches(self, descriptors):
        return tuple(self.queryDispatch(d.FeatureURL, d.FrameName, d.SearchFlags) for d in descriptors)

    def dispatch(self, url, arguments):
        instance = manager(self.context)
        state = instance.current(self.frame)
        if state is None:
            return
        try:
            action = url.Path
            if action == "Toggle":
                if state.enabled:
                    if state.pending.revision > state.pending.saved_revision:
                        state.save()
                    state.disable()
                else:
                    source = state.source()
                    plan = plan_save(instance.settings, source, state.document.getTitle(), state.document_id, state.format())
                    directory = None
                    if not plan.in_place:
                        directory = instance.choose_directory(instance.settings.copy_directory)
                        if directory is None:
                            return
                    state.enable(directory)
            elif action == "ChooseDestination":
                directory = instance.choose_directory(instance.settings.copy_directory)
                if directory:
                    state.enable(directory)
            elif action == "SaveNow":
                if state.enabled:
                    state.pending.changed(time.monotonic())
                    state.save()
                    if not state.error:
                        state.local.publish(force=True)
                        state.status = "已提交 TwoDrive，等待云端同步"
            elif action == "Status":
                target = str(state.plan.target) if state.plan else "尚未开启"
                instance.message(state, state.status + "\n\n保存位置：" + target)
        except Exception as exc:
            instance.message(state, str(exc) if isinstance(exc, SaveError) else "操作失败，请检查 TwoDrive 设置")
        instance.refresh()

    def addStatusListener(self, listener, url):
        if not self.listeners:
            manager(self.context).dispatchers.append(self)
        self.listeners.append((listener, url))
        self.update_status()

    def removeStatusListener(self, listener, url):
        if not self.listeners:
            return
        self.listeners = [(l, u) for l, u in self.listeners if l != listener or u.Complete != url.Complete]
        if not self.listeners:
            manager(self.context).dispatchers.remove(self)

    def update_status(self):
        if not self.listeners:
            return
        try:
            state = manager(self.context).current(self.frame)
        except Exception:
            state = None
        for listener, url in list(self.listeners):
            event = FeatureStateEvent()
            event.Source, event.FeatureURL = self, url
            event.IsEnabled = state is not None
            event.Requery = False
            event.FeatureDescriptor = state.status if state else "TwoDrive 自动保存"
            event.State = bool(state and state.enabled) if url.Path == "Toggle" else event.FeatureDescriptor
            try:
                listener.statusChanged(event)
            except Exception:
                self.removeStatusListener(listener, url)

    def getImplementationName(self):
        return IMPLEMENTATION

    def supportsService(self, name):
        return name in self.getSupportedServiceNames()

    def getSupportedServiceNames(self):
        return (IMPLEMENTATION, "com.sun.star.frame.ProtocolHandler")


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(AutoSave, IMPLEMENTATION, (IMPLEMENTATION, "com.sun.star.frame.ProtocolHandler"))
