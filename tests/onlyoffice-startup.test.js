const test = require("node:test");
const assert = require("node:assert/strict");
const {readFileSync} = require("node:fs");
const {join} = require("node:path");
const vm = require("node:vm");
const {AutoSave} = require("../onlyoffice/autosave.js");

async function startup({source = "/mount/deck.pptx", inPlace = true, failure = null, beacon = null,
    expireOnPoll = 0, reopenFailure = null, onSave = null, version = () => "A"} = {}) {
    const controls = new Map(), calls = [], events = {}, timers = [], openings = [];
    let engine, polls = 0;
    function control(id) {
        if (!controls.has(id)) controls.set(id, {
            value: id === "title" ? "Untitled" : "", checked: false, disabled: false,
            listeners: {}, addEventListener(name, listener) { this.listeners[name] = listener; },
            dispatchEvent(event) { this.listeners[event.type]?.(event); }
        });
        return controls.get(id);
    }
    const plugin = {info: {editorType: "slide"}, guid: "test-guid", attachEvent(name, callback) { events[name] = callback; },
        attachToolbarMenuClickEvent() {}, executeMethod() {}};
    const editor = {binary: "PPTY;v1;1;MQ==", isDocumentModified: () => false,
        asc_nativeGetFile() { return this.binary; }};
    const window = {Asc: {plugin}, TWODRIVE_BRIDGE: {url: "http://127.0.0.1:19836", token: "test-token"},
        parent: {AscDesktopEditor: {LocalFileGetSaved: () => !!source, LocalFileGetSourcePath: () => source,
            isFileCrypt: () => false}, AscCommon: {}, Asc: {editor}},
        TwoDriveNativeState: {markSaved: (_, binary) => binary === editor.binary ? "saved" : "pending"},
        TwoDriveAutoSave: {AutoSave: class extends AutoSave { constructor(...args) { super(...args); engine = this; } }},
        navigator: beacon ? {sendBeacon: beacon} : undefined,
        addEventListener(name, callback) { events[name] = callback; }};
    vm.runInNewContext(readFileSync(join(__dirname, "../onlyoffice/plugin.js"), "utf8"), {
        window, document: {getElementById: control}, crypto: {randomUUID: () => "document-id"},
        URL, AbortSignal, Event, TextEncoder, TextDecoder, atob,
        setInterval(callback) { timers.push(callback); return timers.length; }, clearInterval() {},
        async fetch(url, options) {
            const path = new URL(url).pathname;
            calls.push({path, method: options.method || "GET"});
            if (path === "/sessions") openings.push(JSON.parse(options.body));
            if (onSave && (path.endsWith("/snapshot") || path.endsWith("/flush"))) {
                const data = await onSave(path, options.body);
                return {ok: !data.error, json: async () => data};
            }
            if (path === "/sessions/session-id" && !options.method && ++polls === expireOnPoll) {
                return {ok: false, json: async () => ({error: "session_closed"})};
            }
            if (reopenFailure && path === "/sessions" && calls.filter(c => c.path === "/sessions").length > 1)
                return {ok: false, json: async () => ({error: reopenFailure})};
            const data = path === "/settings" ? {copy_directory: "/mount/Copies"} :
                failure && path === "/sessions" ? {error: failure} :
                {session_id: "session-id", target: "/mount/deck.pptx", in_place: inPlace, extension: "pptx",
                    target_version: version()};
            return {ok: !(failure && path === "/sessions"), json: async () => data};
        }
    });
    plugin.init();
    await new Promise(setImmediate);
    return {controls, calls, events, timers, engine, editor, parent: window.parent, openings};
}

const staged = {status: "saved_local", target: "/mount/deck.pptx", cloud_status: "pending_interval"};
const published = {...staged, cloud_status: "managed_by_twodrive"};

test("Save Now clicks during a snapshot flush only the newest acknowledged version", async () => {
    const writes = [], publications = [];
    let release;
    const state = await startup({onSave: async (path, body) => {
        if (path.endsWith("/flush")) {
            publications.push(writes.at(-1));
            return published;
        }
        writes.push(JSON.parse(new TextDecoder().decode(body)).binary);
        if (writes.length === 1) await new Promise(resolve => { release = resolve; });
        return staged;
    }});
    let now = 0;
    state.engine.now = () => now;
    state.engine.changed();
    now = 1001;
    const first = state.timers[0]();
    await new Promise(setImmediate);
    const click = state.controls.get("save-now").listeners.click;
    state.editor.binary = "PPTY;v1;1;Mg==";
    await click();
    await click();
    assert.deepEqual(publications, []);
    release();
    await first;
    now += 1200;
    await state.timers[0]();
    assert.deepEqual(writes, ["PPTY;v1;1;MQ==", state.editor.binary]);
    assert.deepEqual(publications, [state.editor.binary]);
    assert.match(state.controls.get("status").textContent, /已提交/);
    state.engine.changed();
    now += 1200;
    await state.timers[0]();
    assert.equal(publications.length, 1, "ordinary saves do not inherit the click");
});

test("Save Now survives failed staging and failed flush without claiming success", async () => {
    let attempts = 0, flushes = 0, now = 0;
    const state = await startup({onSave: async path => {
        if (path.endsWith("/flush")) return ++flushes === 1 ? {error: "offline"} : published;
        return ++attempts === 1 ? {error: "disk full"} : staged;
    }});
    state.engine.now = () => now;
    await state.controls.get("save-now").listeners.click();
    assert.equal(flushes, 0);
    assert.match(state.controls.get("status").textContent, /disk full/);
    now += 2000;
    await state.timers[0]();
    assert.equal(flushes, 1);
    assert.match(state.controls.get("status").textContent, /提交 TwoDrive 失败.*offline/);
    await state.timers[0]();
    assert.equal(flushes, 1);
    now += 4000;
    await state.timers[0]();
    assert.equal(flushes, 2);
    assert.match(state.controls.get("status").textContent, /已提交/);
});

test("disabling cancels a queued Save Now before another session starts", async () => {
    let release, attempts = 0;
    const state = await startup({onSave: async () => {
        if (++attempts === 1) await new Promise(resolve => { release = resolve; });
        return staged;
    }});
    const first = state.engine.tick(true);
    await new Promise(setImmediate);
    await state.controls.get("save-now").listeners.click();
    const enabled = state.controls.get("enabled");
    enabled.checked = false;
    enabled.dispatchEvent(new Event("change"));
    await new Promise(setImmediate);
    enabled.checked = true;
    enabled.dispatchEvent(new Event("change"));
    await new Promise(setImmediate);
    release();
    await first;
    assert.equal(state.engine.enabled, true);
    await state.engine.tick(true);
    assert.equal(attempts, 2);
    assert.equal(state.calls.some(c => c.path.endsWith("/flush")), false);
});

test("a previous session's delayed flush cannot update the new session's target or status", async () => {
    let release;
    const state = await startup({onSave: async path => {
        if (path.endsWith("/snapshot")) return staged;
        return new Promise(resolve => { release = resolve; });
    }});
    const request = state.controls.get("save-now").listeners.click();
    await new Promise(setImmediate);
    const enabled = state.controls.get("enabled");
    for (const checked of [false, true]) {
        enabled.checked = checked;
        enabled.dispatchEvent(new Event("change"));
        await new Promise(setImmediate);
    }
    const target = state.controls.get("target").textContent;
    const status = state.controls.get("status").textContent;
    release(published);
    await request;
    assert.equal(state.controls.get("target").textContent, target);
    assert.equal(state.controls.get("status").textContent, status);
});

test("TwoDrive startup enables an unchanged document without any snapshot writes", async () => {
    const state = await startup();
    assert.equal(state.engine.enabled, true);
    assert.equal(state.controls.get("enabled").checked, true);
    for (let i = 0; i < 20; i++) for (const timer of state.timers) await timer();
    assert.equal(state.engine.dueAt, null);
    assert.deepEqual(state.calls.slice(0, 2).map(call => call.path), ["/settings", "/sessions"]);
    assert.equal(state.calls.filter(call => call.path === "/sessions/session-id").length, 20);
    assert.equal(state.calls.some(call => call.path.endsWith("/snapshot")), false);
});

test("resuming a clean document checks the baseline and never exports on idle or close", async () => {
    const state = await startup({expireOnPoll: 1});
    let now = 0;
    state.engine.now = () => now;
    await state.timers[1]();
    assert.deepEqual(state.openings.map(data => data.resume_version), [undefined, "A"]);
    assert.equal(state.engine.enabled, true);
    assert.equal(state.controls.get("enabled").checked, true);
    now = 1001;
    await state.timers[0]();
    state.events.beforeunload();
    assert.equal(state.calls.at(-1).method, "DELETE");
    assert.equal(state.calls.some(call => call.path.endsWith("/snapshot")), false);
});

test("a stale editor cannot send a later edit after the bridge changes or omits its version", async () => {
    for (const changed of ["B", undefined]) {
        let version = "A";
        const state = await startup({expireOnPoll: 1, version: () => version});
        version = changed;
        await state.timers[1]();
        assert.equal(state.engine.enabled, false);
        assert.equal(state.calls.at(-1).method, "DELETE");
        assert.match(state.controls.get("status").textContent, /重新加载/);
        state.editor.isDocumentModified = () => true;
        state.events.onParagraphText();
        const enabled = state.controls.get("enabled");
        enabled.checked = true;
        enabled.dispatchEvent(new Event("change"));
        await new Promise(setImmediate);
        assert.equal(state.openings.at(-1).resume_version, "A");
        assert.equal(state.engine.enabled, false);
        await state.engine.tick(true);
        state.events.beforeunload();
        assert.equal(state.calls.some(call => call.path.endsWith("/snapshot")), false);
    }
    const legacy = await startup({expireOnPoll: 1, version: () => undefined});
    await legacy.timers[1]();
    assert.equal(legacy.engine.enabled, false);
    assert.equal(legacy.openings.length, 1);
});

test("reconnect follows our own publication received by heartbeat or Save Now, then accepts new edits", async () => {
    for (const immediate of [false, true]) {
        let version = "A";
        const state = await startup({expireOnPoll: immediate ? 1 : 2, version: () => version,
            onSave: path => {
                if (path.endsWith("/snapshot")) return {...staged, target_version: version};
                version = "B";
                return {...published, target_version: version};
            }});
        if (immediate) await state.controls.get("save-now").listeners.click();
        else {
            await state.engine.tick(true);
            version = "B";
            await state.timers[1]();
        }
        await state.timers[1]();
        assert.equal(state.openings[1].resume_version, "B");
        assert.equal(state.engine.enabled, true);
        assert.equal(state.engine.dueAt, null);
        state.editor.isDocumentModified = () => true;
        state.events.onParagraphText();
        state.engine.now = () => state.engine.dueAt;
        await state.timers[0]();
        assert.equal(state.calls.filter(call => call.path.endsWith("/snapshot")).length, 2);
    }
});

test("Save Now still stages and flushes after the first request finds an expired session", async () => {
    let attempts = 0;
    const state = await startup({onSave: path => {
        if (!attempts++) return {error: "session_closed"};
        return path.endsWith("/snapshot") ? staged : published;
    }});
    await state.controls.get("save-now").listeners.click();
    assert.equal(state.openings[1].resume_version, "A");
    state.engine.now = () => state.engine.dueAt;
    await state.timers[0]();
    assert.equal(state.calls.at(-1).path, "/sessions/session-id/flush");
    assert.match(state.controls.get("status").textContent, /已提交/);
});

test("retained recovery data blocks reopening an old editor model", async () => {
    const state = await startup({expireOnPoll: 1, reopenFailure: "此目标有未完成的本地版本，请先处理待同步状态"});
    await state.timers[1]();
    assert.equal(state.engine.enabled, false);
    assert.equal(state.controls.get("enabled").checked, false);
    assert.match(state.controls.get("status").textContent, /本地版本/);
    assert.equal(state.calls.some(call => call.path.endsWith("/snapshot")), false);
});

test("canonical bridge classification rejects automatic copy sessions and closes them", async () => {
    // Includes aliases whose displayed path looks inside the mount but resolves
    // outside it. Only the bridge's canonical in_place decision is trusted.
    const state = await startup({inPlace: false});
    assert.equal(state.engine.enabled, false);
    assert.equal(state.controls.get("enabled").checked, false);
    assert.deepEqual(state.calls.at(-1), {path: "/sessions/session-id", method: "DELETE"});
    assert.equal(state.calls.some(call => call.path.endsWith("/snapshot")), false);
});

test("idle copy polls rescan both UTF-16 alignments and send fresh revisions even for media-only edits", async () => {
    const source = "/outside/deck.pptx", root = "file:///tmp/recover/deck";
    const writes = [];
    const state = await startup({source, inPlace: false, onSave: (_, body) => {
        writes.push(JSON.parse(new TextDecoder().decode(body)));
        return staged;
    }});
    const model = Buffer.alloc(256, 13);
    model.write(" img1.png ", 16, "utf16le");
    model.write(" photo.bmp ", 129, "utf16le");
    const binary = "PPTY;v1;256;" + model.toString("base64");
    state.editor.binary = binary;
    const media = {"img1.png": "AQ==", "photo.bmp": "Ag=="};
    state.parent.AscCommon.registry = {urls: {}, root};
    state.parent.AscDesktopEditor.GetImageBase64 = url => media[url.replace(root + "/media/", "")];
    let now = 0;
    state.engine.now = () => now;
    const enabled = state.controls.get("enabled");
    enabled.checked = true;
    enabled.dispatchEvent(new Event("change"));
    await new Promise(setImmediate);
    for (let revision = 1; revision <= 3; ++revision) {
        if (revision === 3) media["photo.bmp"] = "Aw==";
        now = (revision - 1) * 9000;
        if (revision > 1) await state.timers[1]();
        now += 1000;
        await state.timers[0]();
        assert.deepEqual(writes[revision - 1], {binary, media, source_path: source, revision});
    }
    assert.equal(writes.length, 3);
});

test("untitled documents and rejected mounts never start automatic writes", async () => {
    const blank = await startup({source: ""});
    assert.equal(blank.engine.enabled, false);
    assert.equal(blank.calls.some(call => call.path === "/sessions"), false);
    const rejected = await startup({failure: "TwoDrive 挂载已断开"});
    assert.equal(rejected.engine.enabled, false);
    assert.match(rejected.controls.get("status").textContent, /挂载已断开/);
    assert.equal(rejected.calls.some(call => call.path.endsWith("/snapshot")), false);
});

test("manual pause survives later content-ready events and timer polling", async () => {
    const state = await startup();
    const enabled = state.controls.get("enabled");
    enabled.checked = false;
    enabled.dispatchEvent(new Event("change"));
    await new Promise(setImmediate);
    state.events.onDocumentContentReady();
    for (const timer of state.timers) await timer();
    assert.equal(state.engine.enabled, false);
    assert.equal(state.calls.filter(call => call.path === "/sessions").length, 1);
});


test("unload posts an authenticated simple beacon and falls back if the queue refuses it", async () => {
    const beacons = [];
    const state = await startup({beacon: (url, body) => { beacons.push({url, data: JSON.parse(body)}); return true; }});
    state.events.beforeunload();
    assert.deepEqual(beacons, [{url: "http://127.0.0.1:19836/close", data: {token: "test-token", session_id: "session-id"}}]);
    assert.equal(state.calls.some(call => call.method === "DELETE"), false);
    const refused = await startup({beacon: () => false});
    refused.events.beforeunload();
    await new Promise(setImmediate);
    assert.deepEqual(refused.calls.at(-1), {path: "/sessions/session-id", method: "DELETE"});
});
