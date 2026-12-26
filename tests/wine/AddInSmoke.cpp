// Fault-injection tests of the real COM wrapper and add-in callbacks. No Office.
#define TWODRIVE_TEST_ACCESS
#include "../../wine/AddIn.cpp"

void require(bool value, const char *message) {
  if (!value) throw std::runtime_error(message);
}
struct FakeDispatch : IDispatch {
  ULONG refs = 1;
  long alerts = -1;
  int exports = 0, deferred = 0, nativeSaves = 0;
  int invalidations = 0;
  bool saved = false;
  std::wstring model, path;
  std::wstring fileName = L"Synthetic.docx";
  IDispatch *activeDocument = nullptr;
  std::vector<IDispatch *> documents;
  HRESULT exportError = DISP_E_EXCEPTION;
  std::vector<std::wstring> names;
  HRESULT STDMETHODCALLTYPE QueryInterface(REFIID id, void **out) override {
    if (id != IID_IUnknown && id != IID_IDispatch) return E_NOINTERFACE;
    *out = this; AddRef(); return S_OK;
  }
  ULONG STDMETHODCALLTYPE AddRef() override { return ++refs; }
  ULONG STDMETHODCALLTYPE Release() override { return --refs; }
  HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT *n) override { *n = 0; return S_OK; }
  HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT, LCID, ITypeInfo **) override { return E_NOTIMPL; }
  HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID, LPOLESTR *items, UINT count, LCID, DISPID *ids) override {
    for (UINT i = 0; i < count; ++i) {
      if (!wcscmp(items[i], L"Permission")) return DISP_E_UNKNOWNNAME;
      names.emplace_back(items[i]); ids[i] = (DISPID)names.size();
    }
    return S_OK;
  }
  static HRESULT STDMETHODCALLTYPE fill(EXCEPINFO *info) {
    auto self = (FakeDispatch *)info->pvReserved;
    ++self->deferred;
    info->scode = (SCODE)0x800a1066;
    info->bstrSource = SysAllocString(L"Synthetic Word");
    info->bstrDescription = SysAllocString(L"Synthetic serializer failure 汉字");
    info->bstrHelpFile = SysAllocString(L"synthetic.chm");
    return S_OK;
  }
  HRESULT STDMETHODCALLTYPE Invoke(DISPID id, REFIID, LCID, WORD flags, DISPPARAMS *params,
                                   VARIANT *result, EXCEPINFO *info, UINT *) override {
    auto name = names.at(id - 1);
    if (name == L"Documents" || name == L"Item" || name == L"ActiveDocument") {
      IDispatch *object = this;
      if (name == L"Item") object = documents.at(params->rgvarg[0].lVal - 1);
      if (name == L"ActiveDocument") object = activeDocument;
      result->vt = VT_DISPATCH;
      result->pdispVal = object;
      if (object) object->AddRef();
      return S_OK;
    }
    if (name == L"Count") {
      result->vt = VT_I4;
      result->lVal = (long)documents.size();
      return S_OK;
    }
    if (name == L"Invalidate") { ++invalidations; return S_OK; }
    if (name == L"WordOpenXML") {
      ++exports;
      if (exportError == S_OK) {
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(model.c_str());
      }
      if (exportError == DISP_E_EXCEPTION) {
        info->pvReserved = this;
        info->pfnDeferredFillIn = fill;
      }
      return exportError;
    }
    if (name == L"Save") { ++nativeSaves; return E_UNEXPECTED; }
    if (name == L"DisplayAlerts" && flags & DISPATCH_PROPERTYPUT) {
      alerts = V(*(V *)&params->rgvarg[0]).num(); return S_OK;
    }
    if (name == L"Path" || name == L"FullName" || name == L"Name") {
      result->vt = VT_BSTR;
      result->bstrVal = SysAllocString(name == L"Path" ? path.c_str() : fileName.c_str());
    } else {
      result->vt = VT_I4;
      result->lVal = name == L"ProtectionType" ? -1 : name == L"DisplayAlerts" ? alerts :
                     name == L"Saved" ? saved : 0;
    }
    return S_OK;
  }
};
struct AddInSmoke {
  static void connectEvents(AddIn &addin) {
    METHODDATA methods[3]{};
    methods[0].szName = const_cast<wchar_t *>(L"DocumentBeforeClose");
    methods[1].szName = const_cast<wchar_t *>(L"DocumentBeforeSave");
    methods[2].szName = const_cast<wchar_t *>(L"WorkbookBeforeClose");
    for (int i = 0; i < 3; ++i) {
      methods[i].dispid = i + 1; methods[i].iMeth = i;
      methods[i].cc = CC_STDCALL; methods[i].wFlags = DISPATCH_METHOD; methods[i].vtReturn = VT_EMPTY;
    }
    INTERFACEDATA description{methods, 3};
    ITypeInfo *coclass = nullptr;
    check(CreateDispTypeInfo(&description, LOCALE_USER_DEFAULT, &coclass));
    HREFTYPE reference;
    check(coclass->GetRefTypeOfImplType(0, &reference));
    check(coclass->GetRefTypeInfo(reference, &addin.eventType));
    coclass->Release();
  }
  static void checkCopy() {
    FakeDispatch app, document;
    D doc(&document);
    std::string staged, published;
    int flushes = 0;
    AddIn addin;
    connectEvents(addin);
    addin.app = D(&app); addin.host = L"Word"; addin.settingsReady = true;
    app.activeDocument = &document;
    document.path = L"Z:\\source";
    document.fileName = document.path + L"\\Synthetic.docx";
    auto &record = addin.records[doc.key()];
    record.identity = doc; record.session = "copy";
    record.source = "/source/Synthetic.docx";
    record.lastHeartbeat = GetTickCount64(); record.due = record.lastHeartbeat + 180000;
    addin.http.testRequest = [&](const std::string &path, const std::string &body) -> std::string {
      if (path == "/wine-path") return R"({"path":"/source/Synthetic.docx"})";
      if (path == "/sessions/copy/office") {
        staged = body;
        return R"({"unchanged":false})";
      }
      if (path == "/sessions/copy/flush") { published = staged; ++flushes; }
      return "{}";
    };
    VARIANT_BOOL cancelled = VARIANT_FALSE;
    V args[2]; args[0].vt = VT_BOOL | VT_BYREF; args[0].pboolVal = &cancelled; args[1] = V(doc.p);
    DISPPARAMS params{args, nullptr, 2, 0};
    document.exportError = S_OK;
    document.model = L"A";
    addin.stage(doc, record);
    document.model = L"B";
    addin.event(2, &params); // Ctrl+S while the first transfer is outstanding.
    document.saved = true;
    check(addin.Invoke(12, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, nullptr, nullptr, nullptr, nullptr));
    require(published == "B" && flushes == 1 && document.exports == 2,
            "Save now flushed an older copy after Ctrl+S");
    require(record.status.find("已保存至 TwoDrive") != std::string::npos && !document.nativeSaves,
            "Copy did not report successful publication independently of native Save");

    document.model = L"C";
    addin.event(2, &params);
    record.lastCaptureAttempt = 0; record.due = 0;
    addin.process(doc);
    addin.finishTransfer(record, true);
    addin.process(doc);
    require(published == "C" && flushes == 2, "Timer missed a native save on a clean source");

    document.model = L"D"; document.saved = false;
    addin.stage(doc, record);
    document.model = L"E"; document.saved = true; // Even if no event was delivered.
    addin.event(1, &params);
    require(!cancelled && published == "E" && flushes == 3, "Close flushed an unverified copy");
    document.exportError = E_FAIL;
    check(addin.Invoke(12, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, nullptr, nullptr, nullptr, nullptr));
    require(record.status.find("80004005") != std::string::npos && flushes == 3,
            "Failed copy export reported success or published an older snapshot");
    auto exports = document.exports;
    addin.host = L"Excel";
    addin.event(3, &params);
    require(cancelled && addin.closing.count(doc.key()), "Clean Excel copy did not defer its final SaveCopyAs");
    addin.closing.clear();
    MSG queued;
    PeekMessageW(&queued, nullptr, WM_APP + 1, WM_APP + 1, PM_REMOVE);
    record.inPlace = true;
    cancelled = VARIANT_FALSE;
    addin.event(3, &params);
    require(!cancelled && addin.closing.empty() && document.exports == exports,
            "Clean in-place Excel should close without export or deferral");
  }
  static void checkStatus(bool reverse) {
    FakeDispatch app, ribbon, a, b;
    a.fileName = L"A.docx";
    b.fileName = L"B.docx";
    app.documents = {&a, &b};
    if (reverse) std::reverse(app.documents.begin(), app.documents.end());
    app.activeDocument = &a;
    AddIn addin;
    addin.app = D(&app); addin.ribbon = D(&ribbon);
    addin.host = L"Word"; addin.settingsReady = true;
    for (auto doc : app.documents) {
      auto &record = addin.records[D(doc).key()];
      record.identity = D(doc);
      record.session = "offline";
      record.lastHeartbeat = GetTickCount64();
      record.due = GetTickCount64() + 180000;
      record.transfer = std::make_unique<SnapshotTransfer>();
      record.transfer->thread = CreateEventW(nullptr, TRUE, TRUE, nullptr);
      record.transfer->native = true;
      if (doc == &a)
        record.transfer->error = std::make_exception_ptr(std::runtime_error("A failed"));
    }
    auto statusFor = [&](IDispatch *doc) {
      app.activeDocument = doc;
      V result;
      check(addin.Invoke(13, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, nullptr, &result, nullptr, nullptr));
      return result.str();
    };
    addin.window = HWND_MESSAGE; // Satisfy the poll guard without creating a window.
    addin.poll();
    for (auto &entry : addin.records) entry.second.session.clear(); // No HTTP on teardown.
    addin.window = nullptr;
    require(ribbon.invalidations == 1, "Missing ribbon refresh");
    require(statusFor(&a) == L"A failed", "A lost its own failure");
    require(statusFor(&b).find(L"已保存至 TwoDrive") != std::wstring::npos, "B lost its own success");
    require(statusFor(&a) == L"A failed", "Selecting B changed A's status");
    require(statusFor(nullptr) == L"等待打开 TwoDrive 文档", "No active document leaked a status");
    app.activeDocument = &b;
    DISPPARAMS pause{};
    check(addin.Invoke(10, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &pause, nullptr, nullptr, nullptr));
    require(statusFor(&b).find(L"暂停") != std::wstring::npos && statusFor(&a) == L"A failed",
            "Pausing a document changed another document's status");
    app.documents.clear();
    addin.window = HWND_MESSAGE;
    addin.poll();
    addin.window = nullptr;
    require(addin.records.empty() && statusFor(&a) == L"等待打开 TwoDrive 文档",
            "A closed document leaked its status");
  }
  static void run() {
    checkCopy();
    checkStatus(false);
    checkStatus(true);
    Record pacing;
    pacing.dirtySince = 1000; pacing.due = 181000;
    require(!pacing.timerCaptureDue(1500, true), "Captured during a burst of input");
    require(pacing.timerCaptureDue(1500, false), "Idle first edit was not captured");
    require(pacing.timerCaptureDue(31000, true), "Continuous input starved the recovery capture");
    pacing.captureGap = 20000; pacing.lastCaptureAttempt = 1000;
    require(!pacing.timerCaptureDue(6100, false), "Slow export was repeated after only five seconds");
    require(pacing.timerCaptureDue(21100, false), "Idle slow document remained deferred");
    pacing.due = 8000;
    require(pacing.timerCaptureDue(8000, true), "Publication deadline was ignored");
    pacing.lastCaptureAttempt = 7000;
    require(!pacing.timerCaptureDue(8000, true), "Due publication caused an immediate retry");

    pacing.quietSnapshot = true; pacing.captureInput = 42; pacing.due = 180000;
    require(!pacing.timerCaptureDue(50000, false, 42), "Idle PowerPoint repeated an unchanged capture");
    require(pacing.timerCaptureDue(50000, false, 43), "New input failed to wake capture");
    require(pacing.timerCaptureDue(67000, false, 42), "Silent COM edits starved");
    for (int i = 0; i < 12; ++i) {
      auto now = pacing.retryAfter;
      pacing.deferRetry(now);
      require(pacing.retryAfter >= now + 5000 && pacing.retryAfter <= now + 60000,
              "Automatic errors retried without bounded backoff");
    }
    require(pacing.retryDelay == 60000, "Repeated errors did not back off");
    FakeDispatch application, document;
    D doc(&document);
    try { doc.str(L"WordOpenXML"); require(false, "Missing COM failure"); }
    catch (const ComError &error) {
      require(error.hresult == DISP_E_EXCEPTION && error.scode == (SCODE)0x800a1066,
              "Lost HRESULT or Office error code");
      require(std::string(error.what()).find("Synthetic serializer failure 汉字") != std::string::npos,
              "Lost deferred Unicode exception description");
      require(document.deferred == 1, "Deferred exception was not filled exactly once");
    }
    document.exportError = E_FAIL;
    try { doc.str(L"WordOpenXML"); require(false, "Missing generic COM failure"); }
    catch (const ComError &error) {
      require(std::string(error.what()) == "COM WordOpenXML error 80004005", "Generic COM failure changed");
    }
    document.exportError = DISP_E_EXCEPTION;
    AddIn addin;
    Record retry;
    auto lost = std::make_unique<SnapshotTransfer>();
    lost->native = true;
    lost->nativeToken = "pinned-save";
    lost->checksum = "its-digest";
    lost->thread = CreateEventW(nullptr, TRUE, TRUE, nullptr);
    lost->error = std::make_exception_ptr(BridgeUnavailable("lost reply"));
    retry.transfer = std::move(lost);
    try { addin.finishTransfer(retry, true); require(false, "Lost reply was acknowledged"); }
    catch (const BridgeUnavailable &) {}
    require(retry.savedFile && retry.savedFile->nativeToken == "pinned-save" &&
            retry.savedFile->checksum == "its-digest" && !retry.savedFile->error &&
            !retry.savedFile->thread, "Failed native receipt cannot retry the pinned save");

    addin.busy = true;
    addin.closing["test"] = doc;
    addin.finishClose();
    MSG queued;
    require(!PeekMessageW(&queued, nullptr, WM_APP + 1, WM_APP + 1, PM_NOREMOVE) &&
            addin.closing.count("test"), "Busy close reposted itself or discarded the request");
    addin.closing.clear();
    addin.busy = false;
    addin.app = D(&application); addin.host = L"Word"; addin.settingsReady = true;
    application.activeDocument = &document;
    auto &record = addin.records[doc.key()];
    record.identity = doc; record.session = "synthetic-session";
    record.lastHeartbeat = GetTickCount64(); record.due = GetTickCount64() + 180000;
    record.revision = 7; record.lastSnapshot = "earlier-durable-revision";
    struct KeepOffline { Record &record; ~KeepOffline() { record.session.clear(); } } offline{record};
    auto before = document.exports;
    try { addin.process(doc, true); require(false, "Serializer exception was swallowed"); }
    catch (const WordSnapshotError &) {}
    require(record.paused && document.exports == before + 1, "Failed serializer did not pause autosave");
    require(application.alerts == -1, "Word alerts were not restored after failure");
    require(record.revision == 7 && record.lastSnapshot == "earlier-durable-revision",
            "Export failure changed earlier durable revision");
    addin.process(doc);
    require(document.exports == before + 1, "Paused serializer kept retrying");
    require(document.nativeSaves == 0 && doc.num(L"Saved") == 0, "Export failure saved or acknowledged document");

    connectEvents(addin);
    BSTR eventName = nullptr;
    check(addin.eventType->GetDocumentation(1, &eventName, nullptr, nullptr, nullptr));
    require(eventName && std::wstring(eventName) == L"DocumentBeforeClose", "Synthetic event type has the wrong name");
    SysFreeString(eventName);
    VARIANT_BOOL cancelled = VARIANT_FALSE;
    V args[2]; args[0].vt = VT_BOOL | VT_BYREF; args[0].pboolVal = &cancelled; args[1] = V(doc.p);
    DISPPARAMS params{args, nullptr, 2, 0};
    // First serializer failure can happen inside BeforeClose itself.
    record.paused = false; record.lastCaptureAttempt = 0;
    addin.event(1, &params);
    require(cancelled == VARIANT_FALSE && record.paused, "Serializer failure trapped the user's close request");
    require(D(static_cast<Ext *>(&addin)).str(L"Status").find(L"800a1066") != std::wstring::npos,
            "Close lost detailed failure status");
    before = document.exports;
    cancelled = VARIANT_TRUE; // Never override another add-in/user's cancellation.
    addin.event(1, &params);
    require(cancelled == VARIANT_TRUE && document.exports == before, "Paused close modified native cancellation");

    record.paused = false; record.lastCaptureAttempt = 0; document.exportError = RPC_E_CALL_REJECTED;
    try { addin.process(doc, true); require(false, "Missing transient busy failure"); }
    catch (const ComError &) {}
    require(!record.paused, "Transient busy response permanently paused autosave");
    before = document.exports;
    addin.process(doc);
    require(document.exports == before, "Failed capture was retried before five seconds");
    puts("PASS copy after Ctrl+S, per-document status, COM errors, paused export, retained revision, native close and retry pacing");
  }
};
int main() {
  CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
  try { AddInSmoke::run(); CoUninitialize(); return 0; }
  catch (const std::exception &error) { fprintf(stderr, "FAIL %s\n", error.what()); CoUninitialize(); return 1; }
}
