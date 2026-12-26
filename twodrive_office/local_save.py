"""Durable local revisions, with bounded publication to the TwoDrive mount.

This is user data, not a disposable cache. Keep failed publications across
editor/bridge exits. flock also excludes another editor saving the same target.
"""
from __future__ import annotations

import fcntl
import hashlib
import json
import os
import re
import tempfile
import threading
import time
from pathlib import Path

from .policy import SaveError, SavePlan, Settings, atomic_write, fingerprint, prepare_target, target_digest


def state_directory():
    base = Path(os.environ.get("XDG_STATE_HOME", str(Path.home() / ".local/state")))
    return base / "twodrive-office" / "pending"


def durable_replace(path: Path, content: bytes):
    fd, name = tempfile.mkstemp(dir=path.parent, prefix=".local-")
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(content)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(name, path)
        fd = os.open(path.parent, os.O_RDONLY | os.O_DIRECTORY)
        try:
            os.fsync(fd)
        finally:
            os.close(fd)
    finally:
        if os.path.exists(name):
            os.unlink(name)


def read_manifest(path: Path):
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("暂存清单格式无效")
    target, name = data.get("target"), data.get("blob")
    if not isinstance(target, str) or "\0" in target or not Path(target).is_absolute():
        raise ValueError("暂存清单目标路径无效")
    target.encode("utf-8")  # JSON escapes can introduce lone surrogates.
    if not isinstance(name, str) or not re.fullmatch(r"[0-9a-f]{64}\.document", name):
        raise ValueError("暂存清单正文文件名无效")
    if "expected_digest" in data and (not isinstance(data["expected_digest"], str)
                                       or not re.fullmatch(r"[0-9a-f]{64}", data["expected_digest"])):
        raise ValueError("暂存清单目标摘要无效")
    return data


def read_verified_blob(path: Path) -> bytes:
    content = path.read_bytes()
    if hashlib.sha256(content).hexdigest() + ".document" != path.name:
        raise SaveError("暂存正文校验失败，已保留恢复数据")
    return content


class BlobCleanup:
    """Retry only known obsolete bodies, never scan for unregistered recovery data."""
    def __init__(self, clock):
        self.clock = clock
        self.paths = set()
        self.retry_at = float("inf")

    def keep(self, blob):
        # Undo can reuse a content-addressed path before cleanup succeeds.
        self.paths.discard(blob)
        if not self.paths:
            self.retry_at = float("inf")

    def discard(self, blob):
        try:
            blob.unlink(missing_ok=True)
        except OSError:
            if not self.paths:
                self.retry_at = self.clock() + 2
            self.paths.add(blob)

    def retry(self, *, force=False):
        if not self.paths or (not force and self.clock() < self.retry_at):
            return
        for blob in self.paths.copy():
            try:
                blob.unlink(missing_ok=True)
            except OSError:
                continue
            self.paths.remove(blob)
        self.retry_at = self.clock() + 60 if self.paths else float("inf")


class LocalRevision:
    def __init__(self, settings, plan, expected, root, clock=time.monotonic):
        self.settings, self.plan, self.expected = settings, plan, expected
        self.expected_digest = None
        self.clock, self.lock = clock, threading.RLock()
        self.directory = root / hashlib.sha256(str(plan.target).encode()).hexdigest()
        self.directory.mkdir(parents=True, exist_ok=True, mode=0o700)
        self.guard = (self.directory / "lock").open("a+b")
        os.chmod(self.directory / "lock", 0o600)
        try:
            fcntl.flock(self.guard, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError as exc:
            self.guard.close()
            raise SaveError("另一编辑器正在保存此目标") from exc
        self.manifest = self.directory / "pending.json"
        self.blob = None
        self.cleanup_only = False
        self.cleanup = BlobCleanup(clock)
        self.closed = False
        self.error = ""
        self.due_at = clock() + settings.sync_interval_seconds
        self.retry_at = 0
        self.failures = 0
        self.writer = None
        self.recovered = False
        self.auto_publish = True

    def validate(self, *, check_content=True):
        prepare_target(self.settings, self.plan)
        if (fingerprint(self.plan.target) != self.expected or
                (check_content and self.expected_digest is not None and
                 target_digest(self.plan.target, self.expected) != self.expected_digest)):
            raise SaveError("目标文件被其他程序修改；本地待同步版本已保留")

    def verify_blob(self):
        # A directory fsync may fail after the manifest rename. Never publish
        # or acknowledge the previous body against a newer recovery entry.
        try:
            data = read_manifest(self.manifest)
        except (ValueError, RecursionError) as exc:
            raise SaveError("暂存清单无效，已保留恢复数据") from exc
        if data["blob"] != self.blob.name or data["target"] != str(self.plan.target):
            raise SaveError("暂存清单与正文不符，已保留恢复数据")
        return read_verified_blob(self.blob)

    def _finish(self):
        # Retire the recovery entry first. A leftover body must never make
        # the scheduler repeat a successful write or undo an explicit Save.
        self.manifest.unlink(missing_ok=True)
        old, self.blob = self.blob, None
        self.cleanup_only = False
        self.error, self.failures, self.retry_at = "", 0, 0
        self.due_at = self.clock() + self.settings.sync_interval_seconds
        if old:
            self.cleanup.discard(old)

    def stage(self, content):
        with self.lock:
            if self.closed:
                raise SaveError("自动保存会话已结束，请重新开启")
            self.validate()
            old = self.blob
            blob = self.directory / (hashlib.sha256(content).hexdigest() + ".document")
            self.cleanup.keep(blob)
            if blob.exists():
                read_verified_blob(blob)
            else:
                durable_replace(blob, content)
            data = {"target": str(self.plan.target), "in_place": self.plan.in_place,
                    "extension": self.plan.extension, "expected": self.expected,
                    "blob": blob.name, "mount_root": str(self.settings.mount_root)}
            if self.expected_digest is not None:
                data["expected_digest"] = self.expected_digest
            durable_replace(self.manifest, json.dumps(data, ensure_ascii=False).encode())
            self.blob = blob
            self.cleanup_only = False
            if old is None:
                self.due_at = self.clock() + self.settings.sync_interval_seconds
            if old and old != blob:
                self.cleanup.discard(old)

    def publish(self, force=False):
        with self.lock:
            if not self.guard.closed:
                self.cleanup.retry()
            if not self.blob:
                return
            if not force and not self.auto_publish:
                return
            now = self.clock()
            if not force and now < max(self.due_at, self.retry_at):
                return
            try:
                # Closed revisions may still be published by recovery, but
                # only while this queue holds the destination lock.
                if self.guard.closed:
                    raise SaveError("自动保存会话已结束，请重新开启")
                # atomic_write checks the digest immediately before replacement.
                self.validate(check_content=self.cleanup_only or self.writer is not None)
                content = self.verify_blob()
                if not self.cleanup_only:
                    if self.writer:
                        self.expected = self.writer()
                    else:
                        self.expected = atomic_write(self.settings, self.plan, content, self.expected,
                                                     self.expected_digest)
                        if self.expected_digest is not None:
                            # verify_blob and atomic_write both checked these bytes.
                            self.expected_digest = self.blob.stem
                    # If retiring pending.json fails, retry just that step.
                    self.cleanup_only = True
                self._finish()
            except (SaveError, OSError) as exc:
                self.error = str(exc)
                self.failures += 1
                self.retry_at = now + min(60, 2 ** min(self.failures, 6))
                if force:
                    raise

    def retire(self, *, require_recovery):
        """Hand a closed document to the queue without doing any mount I/O."""
        with self.lock:
            self.closed = True
            self.recovered = require_recovery
            self.due_at = float("inf") if require_recovery else self.clock()
            self.auto_publish = True

    def release(self):
        with self.lock:
            self.closed = True
            if not self.guard.closed:
                self.cleanup.retry(force=True)
                self.guard.close()

    def __del__(self):
        if hasattr(self, "guard"):
            self.guard.close()

    def native_saved(self, verified=None):
        """An editor's successful explicit Save supersedes its staged revision."""
        with self.lock:
            if self.closed:
                raise SaveError("自动保存会话已结束，请重新开启")
            self.expected = verified if verified is not None else fingerprint(self.plan.target)
            self.cleanup_only = self.blob is not None
            self._finish()


class LocalSaveQueue:
    def __init__(self, settings: Settings, root=None, clock=time.monotonic):
        self.settings, self.clock = settings, clock
        self.root = Path(root) if root else state_directory()
        self.root.mkdir(parents=True, exist_ok=True, mode=0o700)
        self.records = []
        self.foreign = set()
        self.lock = threading.RLock()
        self.recover()

    def recover(self):
        for manifest in self.root.glob("*/pending.json"):
            if any(record.manifest == manifest for record in self.records):
                continue
            record = None
            self.foreign.discard(manifest)
            try:
                data = read_manifest(manifest)
                if data["mount_root"] != str(self.settings.mount_root):
                    self.foreign.add(manifest)
                    continue
                plan = SavePlan(Path(data["target"]), data["in_place"], data["extension"])
                expected = tuple(data["expected"]) if data["expected"] is not None else None
                record = LocalRevision(self.settings, plan, expected, self.root, self.clock)
                record.expected_digest = data.get("expected_digest")
                # Until flock was acquired another editor could replace the
                # manifest. Never publish or unlink a different revision.
                if record.directory != manifest.parent or read_manifest(manifest) != data:
                    raise ValueError("mismatched revision identity")
                record.blob = record.directory / data["blob"]
                record.verify_blob()
                # An editor may already have loaded the old mount contents.
                # Do not publish a crash-recovered revision behind that model.
                # Recovery is permitted only after all editors have exited.
                record.retire(require_recovery=True)
                self.records.append(record)
            except (KeyError, TypeError, ValueError, OSError, RecursionError, SaveError):
                if record:
                    record.release()
                # Preserve unrecognized/damaged data for explicit recovery.

    def open(self, plan, expected):
        with self.lock:
            if any(r.plan.target == plan.target for r in self.records):
                raise SaveError("此目标仍有本地待同步版本，请先处理待同步状态")
            record = LocalRevision(self.settings, plan, expected, self.root, self.clock)
            if record.manifest.exists():
                record.release()
                raise SaveError("此目标有未完成的本地版本，请先处理待同步状态")
            self.records.append(record)
            return record

    def close(self, record):
        with record.lock:
            record.closed = True
            try:
                record.publish(force=True)
            except (SaveError, OSError):
                pass  # Durable revision remains queued, including after restart.
        self._release_if_done(record)

    def try_retire(self, record, *, require_recovery):
        # An in-flight write owns the record. Leave that session for a later
        # prune rather than waiting for the mount on the new opener's thread.
        with self.lock:
            if not record.lock.acquire(blocking=False):
                return False
            try:
                record.retire(require_recovery=require_recovery)
                self._release_if_done(record)
                return True
            finally:
                record.lock.release()

    def _release_if_done(self, record):
        # Close and the periodic worker may both observe the last publication.
        with self.lock:
            if record.closed and not record.blob and record in self.records:
                record.release()
                self.records.remove(record)

    def tick(self):
        # Each revision serializes its own I/O. Do not block unrelated opens
        # or closes on the queue lock while the mount is slow.
        with self.lock:
            records = list(self.records)
        for record in records:
            record.publish()
            self._release_if_done(record)

    def has_runnable_work(self):
        """Timer hint only. publish() checks eligibility again under the record lock."""
        with self.lock:
            now = self.clock()
            return any(now >= record.cleanup.retry_at or
                       (record.blob and record.auto_publish and now >= max(record.due_at, record.retry_at))
                       for record in self.records)

    def pending(self):
        # A failed directory sync can leave a new manifest without a live blob.
        return any(self.recovery_counts())

    def recovery_counts(self):
        """Count manifests once, including revisions we cannot open here."""
        with self.lock:
            remaining = set(self.root.glob("*/pending.json"))
            remaining.update(record.manifest for record in self.records if record.blob)
            skipped = remaining & self.foreign
            return len(skipped), len(remaining - skipped)

    def allow_recovery(self):
        """Caller must establish that no editor has an old model open."""
        with self.lock:
            self.recover()
            for record in self.records:
                if record.recovered:
                    record.recovered = False
                    record.due_at = self.clock()

    def shutdown(self):
        with self.lock:
            for record in self.records:
                record.release()
            self.records.clear()
