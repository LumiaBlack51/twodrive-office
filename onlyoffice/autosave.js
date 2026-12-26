(function (root) {
    "use strict";
    function equalBytes(a, b) {
        if (!a || a.byteLength !== b.byteLength) return false;
        const left = new Uint8Array(a), right = new Uint8Array(b);
        for (let i = 0; i < left.length; i++) if (left[i] !== right[i]) return false;
        return true;
    }
    class AutoSave {
        constructor(exportDocument, writeDocument, report, now = () => Date.now(), didSave = () => "已本地保存，云端由 TwoDrive 同步") {
            this.exportDocument = exportDocument;
            this.writeDocument = writeDocument;
            this.report = report;
            this.now = now;
            this.didSave = didSave;
            this.enabled = this.busy = false;
            this.generation = this.revision = this.savedRevision = 0;
            this.firstChange = this.dueAt = null;
            this.failures = 0;
            this.retryAt = 0;
            this.lastBytes = null;
            this.lastResult = null;
            this.pendingFlush = null;
            this.forceNext = false;
        }
        start(dirty = true, pendingFlush = null) {
            this.generation++;
            this.enabled = true;
            this.lastBytes = null;
            this.lastResult = null;
            this.pendingFlush = pendingFlush;
            this.forceNext = false;
            this.failures = this.retryAt = 0;
            if (dirty) this.changed();
            else { this.savedRevision = this.revision; this.firstChange = this.dueAt = null; }
        }
        stop() {
            this.generation++;
            this.enabled = false;
            this.firstChange = this.dueAt = null;
            this.pendingFlush = null;
            this.forceNext = false;
        }
        changed() {
            if (!this.enabled) return;
            const now = this.now();
            this.revision++;
            if (this.firstChange === null) this.firstChange = now;
            this.dueAt = Math.min(now + 1000, this.firstChange + 5000);
        }
        saveNow(flush) {
            if (!this.enabled) return;
            this.changed();
            this.pendingFlush = flush;
            if (this.busy) {
                this.forceNext = true;
                return;
            }
            return this.tick(true);
        }
        async tick(force = false) {
            if (!this.enabled || this.busy) return;
            const now = this.now();
            if (!force && (this.dueAt === null || now < Math.max(this.dueAt, this.retryAt))) return;
            const generation = this.generation, revision = this.revision;
            this.busy = true;
            let flushing = false;
            try {
                this.report("正在保存当前内容…");
                const bytes = await this.exportDocument();
                if (!this.enabled || generation !== this.generation) return;
                if (!(bytes instanceof ArrayBuffer) || !bytes.byteLength) throw new Error("编辑器返回的导出文件为空");
                const result = equalBytes(this.lastBytes, bytes) ? this.lastResult : await this.writeDocument(bytes);
                if (!this.enabled || generation !== this.generation) return;
                let message = this.didSave(bytes, result);
                this.lastBytes = bytes;
                this.lastResult = result;
                this.savedRevision = revision;
                // didSave may discover newer edits even without a change event.
                // Retain the click across retries until the latest revision is committed.
                if (this.pendingFlush && this.revision === revision) {
                    flushing = true;
                    message = await this.pendingFlush();
                    if (!this.enabled || generation !== this.generation) return;
                    if (this.revision === revision) this.pendingFlush = null;
                }
                this.failures = this.retryAt = 0;
                if (this.revision === revision) this.firstChange = this.dueAt = null;
                else { this.firstChange = this.now(); this.dueAt = this.now() + 1000; }
                this.report(this.revision === revision ? message : "上一版本已本地保存；新修改仍待保存，云端同步由 TwoDrive 处理");
            } catch (error) {
                if (!this.enabled || generation !== this.generation) return;
                this.failures++;
                this.retryAt = this.now() + Math.min(30000, 1000 * (2 ** Math.min(this.failures, 5)));
                this.report((flushing ? "本地版本已保留；提交 TwoDrive 失败：" : "保存失败，修改仍待保存：") + error.message);
            } finally {
                this.busy = false;
                if (this.forceNext) {
                    this.forceNext = false;
                    await this.tick(true);
                }
            }
        }
    }
    root.TwoDriveAutoSave = {AutoSave, equalBytes};
    if (typeof module !== "undefined") module.exports = root.TwoDriveAutoSave;
})(typeof window === "undefined" ? globalThis : window);
