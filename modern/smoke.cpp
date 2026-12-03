#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <oleauto.h>
#include <cstdio>
#pragma comment(lib, "ole32.lib")
static const CLSID clsid={0xaa9cdf1c,0xa41e,0x43c4,{0x81,0xc8,0x73,0x30,0xd6,0xa5,0x32,0x2e}};
static const IID iid={0xb65ad801,0xabaf,0x11d0,{0xbb,0x8b,0,0xa0,0xc9,0x0f,0x27,0x44}};
struct Ext : IDispatch {
 virtual HRESULT STDMETHODCALLTYPE OnConnection(IDispatch*,int,IDispatch*,SAFEARRAY**)=0;
 virtual HRESULT STDMETHODCALLTYPE OnDisconnection(int,SAFEARRAY**)=0;
 virtual HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY**)=0;
 virtual HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY**)=0;
 virtual HRESULT STDMETHODCALLTYPE OnBeginShutdown(SAFEARRAY**)=0;
};
static int closes=0;
static LRESULT CALLBACK Proc(HWND w,UINT m,WPARAM a,LPARAM b) { if(m==WM_CLOSE) {++closes; return 0;} return DefWindowProcW(w,m,a,b); }
#define CHECK(x) do {if(!(x)){std::printf("FAIL line %d: %s\n",__LINE__,#x);return 1;}}while(0)
int wmain(int argc,wchar_t** argv) {
 CHECK(argc==2); CHECK(SUCCEEDED(CoInitializeEx(nullptr,COINIT_APARTMENTTHREADED)));
 auto mod=LoadLibraryW(argv[1]); CHECK(mod);
 auto get=reinterpret_cast<HRESULT (__stdcall*)(REFCLSID,REFIID,void**)>(GetProcAddress(mod,"DllGetClassObject"));
 auto can=reinterpret_cast<HRESULT (__stdcall*)()>(GetProcAddress(mod,"DllCanUnloadNow")); CHECK(get&&can);
 IClassFactory* factory=nullptr; CHECK(SUCCEEDED(get(clsid,IID_IClassFactory,reinterpret_cast<void**>(&factory))));
 Ext* addin=nullptr; CHECK(SUCCEEDED(factory->CreateInstance(nullptr,iid,reinterpret_cast<void**>(&addin)))); factory->Release();
 WNDCLASSW wc={}; wc.lpfnWndProc=Proc; wc.hInstance=GetModuleHandleW(nullptr); wc.lpszClassName=L"rctrl_renwnd32";
 CHECK(RegisterClassW(&wc)); HWND w=CreateWindowExW(0,wc.lpszClassName,L"Mock Outlook",WS_OVERLAPPEDWINDOW|WS_VISIBLE,0,0,300,200,nullptr,nullptr,wc.hInstance,nullptr); CHECK(w);
 CHECK(SUCCEEDED(addin->OnConnection(nullptr,0,nullptr,nullptr))); SendMessageW(w,WM_SYSCOMMAND,SC_CLOSE,0);
 CHECK(IsIconic(w)); CHECK(closes==0); SendMessageW(w,WM_CLOSE,0,0); CHECK(closes==1);
 CHECK(SUCCEEDED(addin->OnDisconnection(0,nullptr))); CHECK(can()==S_FALSE);
 addin->Release(); CHECK(can()==S_OK); SendMessageW(w,WM_SYSCOMMAND,SC_CLOSE,0); CHECK(closes==2);
 DestroyWindow(w); FreeLibrary(mod); CoUninitialize(); std::puts("PASS: COM lifecycle, minimize, explicit close and unhook"); return 0;
}
