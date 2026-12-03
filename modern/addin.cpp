// KeepOutlookRunning: native, per-user COM add-in for classic Outlook.
// No Outlook type libraries, MFC, ATL, network calls, or worker threads.
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <commctrl.h>
#include <oleauto.h>
#include <new>
#include <cwchar>

#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "uuid.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "advapi32.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "comctl32.lib")

static const CLSID CLSID_Connect = {0xaa9cdf1c,0xa41e,0x43c4,{0x81,0xc8,0x73,0x30,0xd6,0xa5,0x32,0x2e}};
static const IID IID_Extensibility = {0xb65ad801,0xabaf,0x11d0,{0xbb,0x8b,0x00,0xa0,0xc9,0x0f,0x27,0x44}};
static const wchar_t* const ProgId = L"KeepOutlookRunningCOMAddin.Connect";
static const wchar_t* const ClsidText = L"{AA9CDF1C-A41E-43C4-81C8-7330D6A5322E}";
static HMODULE g_module;
static volatile LONG g_objects = 0;
static volatile LONG g_locks = 0;

// ABI of Office's dual IDTExtensibility2 interface. Enums are 32-bit.
struct IExtensibility : IDispatch {
    virtual HRESULT STDMETHODCALLTYPE OnConnection(IDispatch*, int, IDispatch*, SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnDisconnection(int, SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnBeginShutdown(SAFEARRAY**) = 0;
};

class Addin : public IExtensibility {
    LONG refs_ = 1;
    HWND window_ = nullptr;
    HWND timerWindow_ = nullptr;
    unsigned attempts_ = 0;
    DWORD ownerThread_ = 0;
    static constexpr UINT_PTR SubclassId = 0x4b4f52;

    static LRESULT CALLBACK Subclass(HWND hwnd, UINT msg, WPARAM w, LPARAM l, UINT_PTR id, DWORD_PTR data) {
        auto self = reinterpret_cast<Addin*>(data);
        // Intercept only a user-initiated system Close (X/Alt+F4), not WM_CLOSE,
        // session shutdown, or Outlook's File > Exit command.
        if (msg == WM_SYSCOMMAND && (w & 0xfff0) == SC_CLOSE) {
            ShowWindow(hwnd, SW_MINIMIZE);
            return 0;
        }
        if (msg == WM_NCDESTROY) {
            RemoveWindowSubclass(hwnd, Subclass, id);
            self->window_ = nullptr;
            // The window owns one reference while the callback is installed.
            LRESULT result = DefSubclassProc(hwnd, msg, w, l);
            self->Release();
            return result;
        }
        return DefSubclassProc(hwnd, msg, w, l);
    }
    static BOOL CALLBACK FindWindowCallback(HWND hwnd, LPARAM arg) {
        auto result = reinterpret_cast<HWND*>(arg);
        wchar_t name[64] = {};
        if (!IsWindowVisible(hwnd) || GetWindow(hwnd, GW_OWNER)) return TRUE;
        if (GetClassNameW(hwnd, name, _countof(name)) && _wcsicmp(name, L"rctrl_renwnd32") == 0) {
            *result = hwnd;
            return FALSE;
        }
        return TRUE;
    }
    bool Attach() {
        if (window_ && IsWindow(window_)) return true;
        HWND found = nullptr;
        EnumThreadWindows(ownerThread_, FindWindowCallback, reinterpret_cast<LPARAM>(&found));
        if (!found) return false;
        DWORD_PTR existing = 0;
        if (GetWindowSubclass(found, Subclass, SubclassId, &existing)) return false;
        AddRef();
        if (!SetWindowSubclass(found, Subclass, SubclassId, reinterpret_cast<DWORD_PTR>(this))) {
            Release();
            OutputDebugStringW(L"KeepOutlookRunning: SetWindowSubclass failed.\n");
            return false;
        }
        window_ = found;
        return true;
    }
    static LRESULT CALLBACK TimerSubclass(HWND hwnd, UINT msg, WPARAM w, LPARAM l, UINT_PTR id, DWORD_PTR data) {
        auto self = reinterpret_cast<Addin*>(data);
        if (msg == WM_TIMER && w == 1) {
            self->AddRef(); // StopTimer can destroy this window and drop its reference.
            if (self->Attach() || ++self->attempts_ >= 60) {
                self->StopTimer();
                if (!self->window_) OutputDebugStringW(L"KeepOutlookRunning: no Outlook window found within 60 seconds.\n");
            }
            self->Release();
            return 0;
        }
        if (msg == WM_NCDESTROY) {
            RemoveWindowSubclass(hwnd, TimerSubclass, id);
            if (self->timerWindow_ == hwnd) self->timerWindow_ = nullptr;
            LRESULT result = DefSubclassProc(hwnd, msg, w, l);
            self->Release();
            return result;
        }
        return DefSubclassProc(hwnd, msg, w, l);
    }
    void StopTimer() {
        if (!timerWindow_) return;
        HWND hwnd = timerWindow_;
        KillTimer(hwnd, 1);
        // A window timer has no queued function pointer after the window is destroyed.
        if (!DestroyWindow(hwnd)) OutputDebugStringW(L"KeepOutlookRunning: timer window cleanup failed.\n");
    }
    void StartAttach() {
        if (Attach() || timerWindow_) return;
        attempts_ = 0;
        HWND hwnd = CreateWindowExW(0, L"STATIC", L"", 0, 0, 0, 0, 0, HWND_MESSAGE, nullptr, g_module, nullptr);
        if (!hwnd) { OutputDebugStringW(L"KeepOutlookRunning: timer window creation failed.\n"); return; }
        AddRef();
        if (!SetWindowSubclass(hwnd, TimerSubclass, SubclassId, reinterpret_cast<DWORD_PTR>(this))) {
            Release(); DestroyWindow(hwnd); return;
        }
        timerWindow_ = hwnd;
        if (!SetTimer(hwnd, 1, 1000, nullptr)) {
            OutputDebugStringW(L"KeepOutlookRunning: SetTimer failed.\n"); StopTimer();
        }
    }
    void Detach() {
        StopTimer();
        HWND hwnd = window_;
        if (hwnd && IsWindow(hwnd)) {
            if (RemoveWindowSubclass(hwnd, Subclass, SubclassId)) {
                window_ = nullptr;
                Release();
            } else {
                // Keep the window's reference, and therefore the DLL loaded,
                // rather than leave a callback pointing at unloaded code.
                OutputDebugStringW(L"KeepOutlookRunning: failed to remove subclass.\n");
            }
        } else { window_ = nullptr; }
    }
public:
    Addin() { InterlockedIncrement(&g_objects); }
    ~Addin() { InterlockedDecrement(&g_objects); }
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** out) override {
        if (!out) return E_POINTER;
        *out = nullptr;
        if (iid == IID_IUnknown || iid == IID_IDispatch || iid == IID_Extensibility) {
            *out = static_cast<IExtensibility*>(this); AddRef(); return S_OK;
        }
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return static_cast<ULONG>(InterlockedIncrement(&refs_)); }
    ULONG STDMETHODCALLTYPE Release() override {
        LONG n = InterlockedDecrement(&refs_); if (!n) delete this; return static_cast<ULONG>(n);
    }
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* count) override { if (!count) return E_POINTER; *count = 0; return S_OK; }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT, LCID, ITypeInfo**) override { return DISP_E_BADINDEX; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID iid, LPOLESTR* names, UINT count, LCID, DISPID* ids) override {
        if (iid != IID_NULL) return DISP_E_UNKNOWNINTERFACE;
        if (!names || !ids) return E_POINTER;
        const wchar_t* methodNames[] = {L"OnConnection", L"OnDisconnection", L"OnAddInsUpdate", L"OnStartupComplete", L"OnBeginShutdown"};
        HRESULT result = S_OK;
        for (UINT i=0; i<count; ++i) {
            ids[i] = DISPID_UNKNOWN;
            for (DISPID j=0; j<5; ++j) if (!_wcsicmp(names[i], methodNames[j])) { ids[i] = j+1; break; }
            if (ids[i] == DISPID_UNKNOWN) result = DISP_E_UNKNOWNNAME;
        }
        return result;
    }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID id, REFIID iid, LCID, WORD flags, DISPPARAMS* args, VARIANT* result, EXCEPINFO*, UINT*) override {
        if (iid != IID_NULL) return DISP_E_UNKNOWNINTERFACE;
        if (!(flags & DISPATCH_METHOD)) return DISP_E_MEMBERNOTFOUND;
        if (!args) return E_POINTER;
        if (result) VariantInit(result);
        // Office normally uses the vtable. Accept IDispatch calls as well;
        // unused arguments are not dereferenced. Reverse order is COM convention.
        switch (id) {
        case 1: if (args->cArgs != 4) return DISP_E_BADPARAMCOUNT; return OnConnection(nullptr, 0, nullptr, nullptr);
        case 2: if (args->cArgs != 2) return DISP_E_BADPARAMCOUNT; return OnDisconnection(0, nullptr);
        case 3: if (args->cArgs != 1) return DISP_E_BADPARAMCOUNT; return OnAddInsUpdate(nullptr);
        case 4: if (args->cArgs != 1) return DISP_E_BADPARAMCOUNT; return OnStartupComplete(nullptr);
        case 5: if (args->cArgs != 1) return DISP_E_BADPARAMCOUNT; return OnBeginShutdown(nullptr);
        default: return DISP_E_MEMBERNOTFOUND;
        }
    }
    HRESULT STDMETHODCALLTYPE OnConnection(IDispatch*, int, IDispatch*, SAFEARRAY**) override {
        ownerThread_ = GetCurrentThreadId(); StartAttach(); return S_OK;
    }
    HRESULT STDMETHODCALLTYPE OnDisconnection(int, SAFEARRAY**) override { Detach(); return S_OK; }
    HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY**) override { return S_OK; }
    HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY**) override { StartAttach(); return S_OK; }
    HRESULT STDMETHODCALLTYPE OnBeginShutdown(SAFEARRAY**) override { Detach(); return S_OK; }
};

class Factory : public IClassFactory {
    LONG refs_ = 1;
public:
    Factory() { InterlockedIncrement(&g_objects); }
    ~Factory() { InterlockedDecrement(&g_objects); }
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** out) override {
        if (!out) return E_POINTER; *out = nullptr;
        if (iid == IID_IUnknown || iid == IID_IClassFactory) { *out = static_cast<IClassFactory*>(this); AddRef(); return S_OK; }
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return static_cast<ULONG>(InterlockedIncrement(&refs_)); }
    ULONG STDMETHODCALLTYPE Release() override { LONG n=InterlockedDecrement(&refs_); if (!n) delete this; return static_cast<ULONG>(n); }
    HRESULT STDMETHODCALLTYPE CreateInstance(IUnknown* outer, REFIID iid, void** out) override {
        if (!out) return E_POINTER; *out = nullptr;
        if (outer) return CLASS_E_NOAGGREGATION;
        auto instance = new (std::nothrow) Addin(); if (!instance) return E_OUTOFMEMORY;
        HRESULT hr=instance->QueryInterface(iid, out); instance->Release(); return hr;
    }
    HRESULT STDMETHODCALLTYPE LockServer(BOOL lock) override { if (lock) InterlockedIncrement(&g_locks); else InterlockedDecrement(&g_locks); return S_OK; }
};

static HRESULT SetString(const wchar_t* key, const wchar_t* name, const wchar_t* value) {
    HKEY h; LONG e = RegCreateKeyExW(HKEY_CURRENT_USER, key, 0, nullptr, 0, KEY_SET_VALUE, nullptr, &h, nullptr);
    if (e != ERROR_SUCCESS) return HRESULT_FROM_WIN32(e);
    e = RegSetValueExW(h, name, 0, REG_SZ, reinterpret_cast<const BYTE*>(value), static_cast<DWORD>((wcslen(value)+1)*sizeof(wchar_t)));
    RegCloseKey(h); return HRESULT_FROM_WIN32(e);
}
static HRESULT SetDword(const wchar_t* key, const wchar_t* name, DWORD value) {
    HKEY h; LONG e=RegCreateKeyExW(HKEY_CURRENT_USER, key, 0, nullptr, 0, KEY_SET_VALUE, nullptr, &h, nullptr);
    if (e != ERROR_SUCCESS) return HRESULT_FROM_WIN32(e);
    e=RegSetValueExW(h, name, 0, REG_DWORD, reinterpret_cast<const BYTE*>(&value), sizeof(value)); RegCloseKey(h); return HRESULT_FROM_WIN32(e);
}
static HRESULT RemoveKey(const wchar_t* key) {
    LONG e=RegDeleteTreeW(HKEY_CURRENT_USER,key);
    return (e == ERROR_SUCCESS || e == ERROR_FILE_NOT_FOUND) ? S_OK : HRESULT_FROM_WIN32(e);
}
static const wchar_t* const AddinKey = L"Software\\Microsoft\\Office\\Outlook\\Addins\\KeepOutlookRunningCOMAddin.Connect";
static const wchar_t* const ComKey = L"Software\\Classes\\CLSID\\{AA9CDF1C-A41E-43C4-81C8-7330D6A5322E}";
static const wchar_t* const ServerKey = L"Software\\Classes\\CLSID\\{AA9CDF1C-A41E-43C4-81C8-7330D6A5322E}\\InprocServer32";
static const wchar_t* const ProgKey = L"Software\\Classes\\KeepOutlookRunningCOMAddin.Connect";
static const wchar_t* const ProgClsidKey = L"Software\\Classes\\KeepOutlookRunningCOMAddin.Connect\\CLSID";

extern "C" BOOL WINAPI DllMain(HINSTANCE module, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) { g_module=module; } return TRUE;
}
extern "C" __declspec(dllexport) HRESULT __stdcall DllCanUnloadNow() { return (!g_objects && !g_locks) ? S_OK : S_FALSE; }
extern "C" __declspec(dllexport) HRESULT __stdcall DllGetClassObject(REFCLSID clsid, REFIID iid, void** out) {
    if (!out) return E_POINTER; *out=nullptr; if (clsid != CLSID_Connect) return CLASS_E_CLASSNOTAVAILABLE;
    auto factory=new (std::nothrow) Factory(); if (!factory) return E_OUTOFMEMORY;
    HRESULT hr=factory->QueryInterface(iid,out); factory->Release(); return hr;
}
extern "C" __declspec(dllexport) HRESULT __stdcall DllUnregisterServer() {
    HRESULT first=RemoveKey(AddinKey), hr=RemoveKey(ComKey); if (SUCCEEDED(first)) first=hr;
    hr=RemoveKey(ProgKey); if (SUCCEEDED(first)) first=hr; return first;
}
extern "C" __declspec(dllexport) HRESULT __stdcall DllRegisterServer() {
    wchar_t path[32768]; DWORD n=GetModuleFileNameW(g_module,path,_countof(path));
    if (!n || n >= _countof(path)) return HRESULT_FROM_WIN32(n ? ERROR_INSUFFICIENT_BUFFER : GetLastError());
    HRESULT hr=SetString(ComKey,nullptr,L"Keep Outlook Running");
    if (SUCCEEDED(hr)) hr=SetString(ServerKey,nullptr,path);
    if (SUCCEEDED(hr)) hr=SetString(ServerKey,L"ThreadingModel",L"Apartment");
    if (SUCCEEDED(hr)) hr=SetString(ProgKey,nullptr,L"Keep Outlook Running");
    if (SUCCEEDED(hr)) hr=SetString(ProgClsidKey,nullptr,ClsidText);
    if (SUCCEEDED(hr)) hr=SetString(AddinKey,L"FriendlyName",L"Keep Outlook Running");
    if (SUCCEEDED(hr)) hr=SetString(AddinKey,L"Description",L"Minimize classic Outlook instead of closing its main window");
    if (SUCCEEDED(hr)) hr=SetDword(AddinKey,L"LoadBehavior",3);
    return hr;
}
extern "C" __declspec(dllexport) HRESULT __stdcall DllInstall(BOOL install, LPCWSTR) { return install ? DllRegisterServer() : DllUnregisterServer(); }
