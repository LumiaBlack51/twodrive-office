"""Authenticated loopback bridge for the ONLYOFFICE plugin. Never fetches URLs."""
from __future__ import annotations

import io
import hashlib
import json
import posixpath
import secrets
import subprocess
import threading
import time
import zipfile
import zlib
from contextlib import contextmanager
from dataclasses import dataclass, field
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import xml.etree.ElementTree as ET
from xml.parsers import expat

from .policy import Settings, SaveError, SavePlan, check_source, fingerprint, normalized, plan_save, target_digest
from .lifecycle import Activity, BridgePublisher
from .local_save import LocalSaveQueue

MAX_CONTENT = 128 * 1024 * 1024
PLUGIN_ORIGINS = ("null", "file://", "onlyoffice://plugin")


def document_content_digest(content: bytes, extension: str):
    """Compare all package content, excluding serialization-only timestamps."""
    checksum = hashlib.sha256()
    with zipfile.ZipFile(io.BytesIO(content)) as archive:
        for item in sorted(archive.infolist(), key=lambda item: item.filename):
            name = item.filename.encode()
            checksum.update(len(name).to_bytes(8, "big"))
            checksum.update(name)
            volatile = set()
            if extension in ("docx", "xlsx", "pptx") and item.filename == "docProps/core.xml":
                volatile.add("{http://purl.org/dc/terms/}modified")
                if extension == "pptx":
                    volatile.add("{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}revision")
            if extension == "pptx" and item.filename == "docProps/app.xml":
                volatile.add("{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}TotalTime")
            if volatile and item.file_size <= 1024 * 1024:
                data = archive.read(item)
                try:
                    root = ET.fromstring(data, parser=ET.XMLParser(target=ET.TreeBuilder(insert_comments=True, insert_pis=True)))
                    for child in list(root):
                        if child.tag in volatile:
                            root.remove(child)
                    data = ET.tostring(root, encoding="utf-8")
                except ET.ParseError:
                    pass
                checksum.update(len(data).to_bytes(8, "big"))
                checksum.update(data)
            else:
                checksum.update(item.file_size.to_bytes(8, "big"))
                with archive.open(item) as member:
                    while block := member.read(256 * 1024):
                        checksum.update(block)
    return checksum.hexdigest()


def validate_document(content: bytes, extension: str):
    """Reject HTML error pages, empty exports, and mismatched document containers."""
    if not content or len(content) > MAX_CONTENT:
        raise SaveError("导出文件为空或超过 128 MiB")
    validate_package(io.BytesIO(content), extension)


def validate_main_xml(archive, name):
    # Parse through EOF without building a tree for large Writer documents.
    # A duplicate part could make the editor read different bytes than we did.
    if archive.namelist().count(name) != 1:
        raise SaveError("导出文档的主 XML 部件缺失或重复")

    def reject_doctype(*args):
        raise SaveError("导出文档的主 XML 包含不支持的文档类型声明")

    parser = expat.ParserCreate(namespace_separator="}")
    parser.StartDoctypeDeclHandler = reject_doctype
    with archive.open(name) as part:
        try:
            while block := part.read(256 * 1024):
                parser.Parse(block, False)
            parser.Parse(b"", True)
        except (expat.ExpatError, LookupError, ValueError) as exc:
            raise SaveError("导出文档的主 XML 无效或不完整，已停止保存") from exc


def validate_package(source, extension):
    try:
        with zipfile.ZipFile(source) as archive:
            names = set(archive.namelist())
            main = {"docx": "word/document.xml", "xlsx": "xl/workbook.xml",
                    "pptx": "ppt/presentation.xml"}.get(extension)
            if main:
                if "[Content_Types].xml" not in names:
                    raise SaveError("导出格式不符合保存目标")
                validate_main_xml(archive, main)
                for name in names:
                    if not name.endswith(".rels"):
                        continue
                    if archive.getinfo(name).file_size > 8 * 1024 * 1024:
                        raise SaveError("文档关系文件过大")
                    base = posixpath.dirname(posixpath.dirname(name))
                    for relation in ET.fromstring(archive.read(name)):
                        if relation.get("TargetMode") == "External":
                            continue
                        target = relation.get("Target", "")
                        resolved = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join(base, target))
                        if resolved.startswith("../") or resolved not in names:
                            raise SaveError("导出文件缺少图片或关联内容，已停止保存")
            else:
                types = {"odt": "text", "ods": "spreadsheet", "odp": "presentation"}
                if archive.getinfo("mimetype").file_size > 200:
                    raise SaveError("ODF 文件类型无效")
                if archive.read("mimetype").decode() != "application/vnd.oasis.opendocument." + types[extension]:
                    raise SaveError("ODF 导出格式不匹配")
                validate_main_xml(archive, "content.xml")
    except (zipfile.BadZipFile, zlib.error, EOFError, KeyError, UnicodeError, ET.ParseError, RuntimeError) as exc:
        # ZipFile.open raises RuntimeError for encrypted or unsupported parts.
        raise SaveError("编辑器没有返回完整的办公文档") from exc


@dataclass
class Session:
    plan: SavePlan
    expected: tuple | None
    source: Path | None = None
    last_revision: int = 0
    snapshot_digest: str | None = None
    content_digest: str | None = None
    touched: float = field(default_factory=time.monotonic)
    lock: threading.Lock = field(default_factory=threading.Lock)
    local: object = None
    native_publish: bool = False
    native_token: str = ""
    native_revision: int = 0
    native_receipt: tuple | None = None

    @contextmanager
    def active(self):
        # Lookup and lock acquisition are separate. Close may already have
        # handed the target and its recovery directory to another session.
        with self.lock:
            if self.local.closed:
                raise SaveError("自动保存会话已结束，请重新开启")
            yield


def target_version(plan: SavePlan, expected, digest):
    """Keep nanosecond timestamps and inode numbers out of JS floating point."""
    identity = json.dumps([str(plan.target), plan.in_place, expected, digest], separators=(",", ":"))
    return hashlib.sha256(identity.encode()).hexdigest()


class Bridge:
    def __init__(self, settings: Settings, *, state_root=None, clock=time.monotonic):
        settings.validate()
        if len(settings.bridge_token) < 32:
            raise SaveError("请先执行 configure，生成本地服务凭据")
        self.settings = settings
        self.sessions: dict[str, Session] = {}
        self.lock = threading.RLock()
        self.local_saves = LocalSaveQueue(settings, state_root, clock)

    def create(self, data):
        plan = plan_save(self.settings, data.get("source_path"), data.get("title", "Untitled"),
                         data.get("document_id", ""), data.get("extension", "docx"),
                         data.get("copy_directory"))
        if plan.in_place and data.get("confirm_source") is not True:
            raise SaveError("请确认选择的原文件就是当前打开的文档")
        native_publish = data.get("native_publish") is True and plan.in_place
        expected = fingerprint(plan.target)
        if plan.in_place and expected is None:
            raise SaveError("原文件已移动或删除，请重新加载文档或另存副本")
        # Keep potentially slow mount reads outside the session registry lock.
        digest = target_digest(plan.target, expected) if plan.in_place and not native_publish else None
        version = target_version(plan, expected, digest)
        if "resume_version" in data and data["resume_version"] != version:
            raise SaveError("保存目标已变化，自动保存已停止，请重新加载文档或另存副本")
        with self.lock:
            self.prune()
            if any(s.plan.target == plan.target for s in self.sessions.values()):
                raise SaveError("另一文档会话正在保存此目标")
            if len(self.sessions) >= 100:
                raise SaveError("打开的自动保存会话过多")
            key = secrets.token_urlsafe(24)
            local = self.local_saves.open(plan, expected)
            local.expected_digest = digest
            local.auto_publish = not native_publish
            self.sessions[key] = Session(plan, expected, normalized(data["source_path"]) if data.get("source_path") else None,
                                         local=local, native_publish=native_publish)
        return {"session_id": key, "target": str(plan.target), "in_place": plan.in_place, "target_version": version,
                "extension": plan.extension, "sync_interval_seconds": self.settings.sync_interval_seconds}

    def prune(self):
        now = time.monotonic()
        with self.lock:
            for key, session in list(self.sessions.items()):
                if now - session.touched <= 3600 or not session.lock.acquire(blocking=False):
                    continue
                try:
                    if self.local_saves.try_retire(session.local, require_recovery=session.native_publish):
                        del self.sessions[key]
                finally:
                    session.lock.release()

    def save(self, key: str, content: bytes, revision: int | None = None, *, snapshot_digest: str | None = None, defer=False):
        with self.lock:
            session = self.sessions.get(key)
            if not session:
                raise SaveError("自动保存会话已结束，请重新开启")
            session.touched = time.monotonic()
        with session.active():
            if revision is not None and revision <= session.last_revision:
                return {"status": "already_saved_newer", "target": str(session.plan.target)}
            check_source(session.source)
            validate_document(content, session.plan.extension)
            content_digest = document_content_digest(content, session.plan.extension)
            unchanged = content_digest == session.content_digest
            if unchanged:
                self.validate_unchanged_target(session)
            else:
                session.local.settings = self.settings
                # A failed stage may already have replaced the local revision.
                # Neither fast path may acknowledge the previous one.
                session.snapshot_digest = session.content_digest = None
                session.local.stage(content)
            # These identify the durable content, even if publication fails.
            # Only advance the request number after the requested work succeeds.
            session.snapshot_digest = snapshot_digest
            session.content_digest = content_digest
            if not defer:
                session.local.publish(force=True)
            if revision is not None:
                session.last_revision = revision
            return dict(self.saved_result(session), unchanged=unchanged)

    def saved_result(self, session):
        with session.local.lock:
            # Only our own successful publication may advance the baseline.
            # A heartbeat must never adopt an external replacement by stat'ing it.
            return {"status": "saved_local", "target": str(session.plan.target),
                    "target_version": target_version(session.plan, session.local.expected,
                                                     session.local.expected_digest),
                    "local_path": str(session.local.blob) if session.local.blob else str(session.plan.target),
                    "sync_error": session.local.error,
                    "cloud_status": "pending_interval" if session.local.blob else "managed_by_twodrive"}

    def validate_unchanged_target(self, session: Session):
        # A no-op still has to detect disconnected mounts, symlink changes,
        # deleted originals and external edits before acknowledging the save.
        with session.local.lock:
            session.local.settings = self.settings
            session.local.validate()
            if session.local.blob:
                session.local.verify_blob()
        check_source(session.source)

    def save_snapshot(self, key: str, payload: bytes):
        from .converter import convert_snapshot
        with self.lock:
            session = self.sessions.get(key)
            if not session:
                raise SaveError("自动保存会话已结束，请重新开启")
        snapshot = json.loads(payload)
        if not isinstance(snapshot, dict):
            raise SaveError("编辑器快照无效")
        revision = snapshot.get("revision")
        if type(revision) is not int or not 1 <= revision <= 2**53:
            raise SaveError("快照版本号无效")
        source = normalized(snapshot["source_path"]) if snapshot.get("source_path") else None
        if source != session.source:
            raise SaveError("快照与当前保存会话的源文件不一致")
        check_source(source)
        # Revision orders HTTP attempts; it is not part of document content.
        # Hash the native model AND media before conversion, since converters
        # can emit different ZIP timestamps for the very same model.
        model = {name: value for name, value in snapshot.items() if name != "revision"}
        checksum = hashlib.sha256(json.dumps(model, sort_keys=True, separators=(",", ":")).encode()).hexdigest()
        with session.active():
            if revision <= session.last_revision:
                return {"status": "already_saved_newer", "target": str(session.plan.target)}
            if checksum == session.snapshot_digest:
                self.validate_unchanged_target(session)
                session.last_revision = revision
                return self.saved_result(session)
        return self.save(key, convert_snapshot(snapshot, session.plan.extension), revision=revision, snapshot_digest=checksum, defer=True)

    def flush(self, key):
        with self.lock:
            session = self.sessions.get(key)
        if not session:
            raise SaveError("自动保存会话已结束")
        if session.native_publish:
            raise SaveError("请在 Office 中使用立即保存，以保留原生文档状态")
        with session.active():
            session.local.publish(force=True)
            return self.saved_result(session)

    def close(self, key):
        with self.lock:
            session = self.sessions.pop(key, None)
        if not session:
            return {"status": "disabled"}
        # The queue still owns the destination until the last write finishes.
        # Waiting here must not lock the session registry for other documents.
        with session.lock:
            if session.native_publish and session.local.blob:
                # Native Save failed/Office disappeared. Preserve the
                # revision until no editor can hold an older model.
                session.local.retire(require_recovery=True)
            else:
                self.local_saves.close(session.local)
            return self.saved_result(session)


class BridgeServer(ThreadingHTTPServer):
    def __init__(self, *args, listener=None, **kwargs):
        self.activity = Activity()
        self.publisher = None
        super().__init__(*args, bind_and_activate=listener is None, **kwargs)
        if listener is not None:
            self.socket.close()
            self.socket = listener
            self.server_address = listener.getsockname()
            self.server_name, self.server_port = "localhost", self.server_address[1]

    def get_request(self):
        connection, address = super().get_request()
        connection.settimeout(30)
        return connection, address

    def process_request(self, request, client_address):
        # Count before spawning the handler so shutdown cannot race an accepted request.
        self.activity.begin()
        try:
            super().process_request(request, client_address)
        except Exception:
            self.activity.end()
            raise

    def process_request_thread(self, request, client_address):
        try:
            super().process_request_thread(request, client_address)
        finally:
            self.activity.end()

    def service_actions(self):
        # serve_forever() calls this hook. The on-demand loop owns its own worker.
        if self.publisher is None:
            self.publisher = BridgePublisher(self.bridge.local_saves)
        self.publisher.schedule()

    def server_close(self):
        try:
            if self.publisher is not None:
                self.publisher.close()
        finally:
            super().server_close()


def make_server(bridge: Bridge, port: int | None = None, *, listener=None):
    class Handler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def log_message(self, *args):
            # Do not put document names, tokens or session IDs in server access logs.
            pass

        def valid_origin(self):
            return self.headers.get("Origin") in (None, *PLUGIN_ORIGINS)

        def respond(self, status, data):
            payload = json.dumps(data, ensure_ascii=False).encode()
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(payload)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("Connection", "close")
            if self.headers.get("Origin") in PLUGIN_ORIGINS:
                self.send_header("Access-Control-Allow-Origin", self.headers["Origin"])
                self.send_header("Vary", "Origin")
            self.end_headers()
            try:
                self.wfile.write(payload)
            except (BrokenPipeError, ConnectionResetError):
                # A closing editor may leave before reading DELETE's reply.
                # The durable close/publication already completed above.
                pass
            self.close_connection = True

        def trusted_host(self):
            return self.headers.get("Host") == f"127.0.0.1:{self.server.server_port}"

        def authorized(self):
            expected = "Bearer " + bridge.settings.bridge_token
            allowed = self.valid_origin() and self.trusted_host() and secrets.compare_digest(
                self.headers.get("Authorization", ""), expected)
            if allowed:
                self.server.activity.touch()
            return allowed

        def do_OPTIONS(self):
            if not self.valid_origin() or not self.trusted_host():
                return self.respond(403, {"error": "origin_or_host_rejected"})
            self.send_response(204)
            self.send_header("Access-Control-Allow-Origin", self.headers.get("Origin", "null"))
            self.send_header("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "Authorization, Content-Type")
            self.send_header("Access-Control-Allow-Private-Network", "true")
            self.send_header("Content-Length", "0")
            self.end_headers()

        def do_GET(self):
            if not self.authorized():
                return self.respond(401, {"error": "unauthorized"})
            if self.path.startswith("/sessions/"):
                with bridge.lock:
                    session = bridge.sessions.get(self.path.removeprefix("/sessions/"))
                if session:
                    session.touched = time.monotonic()
                    with session.local.lock:
                        return self.respond(200, bridge.saved_result(session))
                return self.respond(404, {"error": "session_closed"})
            if self.path != "/settings":
                return self.respond(404, {"error": "not_found"})
            return self.respond(200, {"mount_root": str(bridge.settings.mount_root),
                                      "copy_directory": str(bridge.settings.copy_directory),
                                      "sync_interval_seconds": bridge.settings.sync_interval_seconds})

        def read_body(self, limit):
            if self.headers.get("Transfer-Encoding"):
                raise SaveError("不支持分块请求")
            size = int(self.headers.get("Content-Length", "-1"))
            if size < 0 or size > limit:
                raise SaveError("请求大小无效")
            self.connection.settimeout(30)
            data = self.rfile.read(size)
            if len(data) != size:
                raise SaveError("请求内容不完整")
            return data

        def do_POST(self):
            if self.path == "/close":
                # A simple text beacon survives renderer teardown without a
                # new DELETE/Authorization CORS preflight. Never put tokens in
                # URLs, and authenticate this narrowly scoped operation itself.
                if not self.valid_origin() or not self.trusted_host():
                    return self.respond(401, {"error": "unauthorized"})
                try:
                    data = json.loads(self.read_body(16384))
                    if (not isinstance(data, dict) or not isinstance(data.get("token"), str)
                            or not secrets.compare_digest(data["token"].encode(), bridge.settings.bridge_token.encode())
                            or not isinstance(data.get("session_id"), str)):
                        return self.respond(401, {"error": "unauthorized"})
                    self.server.activity.touch()
                    return self.respond(200, bridge.close(data["session_id"]))
                except (SaveError, ValueError, OSError):
                    return self.respond(409, {"error": "close_request_rejected"})
            if not self.authorized():
                return self.respond(401, {"error": "unauthorized"})
            if self.path.startswith("/sessions/"):
                with bridge.lock:
                    if self.path.split("/")[2] not in bridge.sessions:
                        return self.respond(404, {"error": "session_closed"})
            try:
                if self.path.startswith("/sessions/") and self.path.endswith("/office"):
                    from .wine import save_office
                    key = self.path.removeprefix("/sessions/").removesuffix("/office")
                    source = bytes.fromhex(self.headers.get("X-TwoDrive-Source", "")).decode("utf-8")
                    result = save_office(bridge, key, self.read_body(MAX_CONTENT),
                                         int(self.headers.get("X-TwoDrive-Revision", "0")), source,
                                         self.headers.get("X-TwoDrive-Encoding"))
                elif self.path.startswith("/sessions/") and self.path.endswith(("/native-prepare", "/native-explicit")):
                    from .wine import prepare_native
                    self.read_body(16384)
                    result = prepare_native(bridge, self.path.split("/")[2], explicit=self.path.endswith("/native-explicit"))
                elif self.path.startswith("/sessions/") and self.path.endswith("/native-digest"):
                    from .wine import complete_native_digest
                    result = complete_native_digest(bridge, self.path.split("/")[2], self.read_body(64),
                                                    self.headers.get("X-TwoDrive-Native-Token", ""))
                elif self.path.startswith("/sessions/") and self.path.endswith("/native-complete"):
                    from .wine import complete_native
                    result = complete_native(bridge, self.path.removeprefix("/sessions/").removesuffix("/native-complete"),
                                             self.read_body(MAX_CONTENT), self.headers.get("X-TwoDrive-Native-Token", ""))
                elif self.path.startswith("/sessions/") and self.path.endswith("/flush"):
                    key = self.path.removeprefix("/sessions/").removesuffix("/flush")
                    self.read_body(16384)
                    result = bridge.flush(key)
                elif self.path.startswith("/sessions/") and self.path.endswith("/snapshot"):
                    key = self.path.removeprefix("/sessions/").removesuffix("/snapshot")
                    result = bridge.save_snapshot(key, self.read_body(MAX_CONTENT))
                elif self.path.startswith("/sessions/"):
                    result = bridge.save(self.path.removeprefix("/sessions/"), self.read_body(MAX_CONTENT))
                else:
                    data = json.loads(self.read_body(16384))
                    if not isinstance(data, dict):
                        raise SaveError("请求格式无效")
                    if self.path == "/sessions":
                        result = bridge.create(data)
                    elif self.path == "/wine-path":
                        from .wine import resolve_wine_path
                        result = {"path": resolve_wine_path(data.get("prefix", ""), data.get("source", ""))}
                    elif self.path == "/pick-directory":
                        result = {"path": pick_path(bridge.settings.copy_directory, True)}
                    elif self.path == "/pick-source":
                        result = {"path": pick_path(bridge.settings.mount_root, False)}
                    else:
                        return self.respond(404, {"error": "not_found"})
                self.respond(200, result)
            except (SaveError, ValueError, OSError, subprocess.SubprocessError) as exc:
                # Return an actionable error without leaking file content or system traces.
                message = str(exc) if isinstance(exc, SaveError) else "本地保存失败，请检查目录权限或服务状态"
                self.respond(409, {"error": message})

        def do_DELETE(self):
            if not self.authorized():
                return self.respond(401, {"error": "unauthorized"})
            if not self.path.startswith("/sessions/"):
                return self.respond(404, {"error": "not_found"})
            result = bridge.close(self.path.removeprefix("/sessions/"))
            self.respond(200, result)

    server = BridgeServer(("127.0.0.1", bridge.settings.bridge_port if port is None else port), Handler, listener=listener)
    server.bridge = bridge
    server.daemon_threads = True
    return server


def pick_path(start: Path, directory: bool):
    # Called ONLY by an explicit Choose button, never by an autosave timer.
    args = ["zenity", "--file-selection", "--title=TwoDrive：选择副本目录" if directory
            else "--title=TwoDrive：选择当前打开文档的原文件", "--filename=" + str(start) + "/"]
    if directory:
        args.append("--directory")
    result = subprocess.run(args, capture_output=True, text=True, timeout=180)
    if result.returncode == 1:
        return None
    if result.returncode != 0:
        raise SaveError("无法打开目录选择器，可直接输入完整路径")
    return result.stdout.strip() or None
