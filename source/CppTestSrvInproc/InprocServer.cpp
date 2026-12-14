// In-process COM test server.
//
// This DLL hosts test doubles for behavior that can only be
// verified in-process (interfaces declared [local], HDC-based
// methods, apartment and lifetime semantics).  Marshaling
// verification stays with the out-of-process server in
// source/CppTestSrv; the two servers share no code.
//
// Registration is through DllRegisterServer/DllUnregisterServer
// (regsvr32), writing only this coclass's CLSID and ProgID keys.

#include <windows.h>
#include <objbase.h>
#include <strsafe.h>

#include "InprocPersistTest.h"

static HMODULE g_hModule = NULL;
static LONG g_lockCount = 0;

void LockModule() { InterlockedIncrement(&g_lockCount); }
void UnlockModule() { InterlockedDecrement(&g_lockCount); }

namespace {

class CFactory : public IClassFactory {
  public:
    CFactory() : m_refCount(1) { LockModule(); }

    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (ppv == NULL)
            return E_POINTER;
        *ppv = NULL;
        if (riid == IID_IUnknown || riid == IID_IClassFactory) {
            *ppv = static_cast<IClassFactory *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }

    STDMETHODIMP_(ULONG) AddRef() {
        return InterlockedIncrement(&m_refCount);
    }

    STDMETHODIMP_(ULONG) Release() {
        ULONG count = InterlockedDecrement(&m_refCount);
        if (count == 0)
            delete this;
        return count;
    }

    STDMETHODIMP CreateInstance(IUnknown *pUnkOuter, REFIID riid, void **ppv) {
        if (ppv == NULL)
            return E_POINTER;
        *ppv = NULL;
        if (pUnkOuter != NULL)
            return CLASS_E_NOAGGREGATION;
        IUnknown *object = CreateInprocPersistTest();
        HRESULT hr = object->QueryInterface(riid, ppv);
        object->Release();
        return hr;
    }

    STDMETHODIMP LockServer(BOOL fLock) {
        if (fLock)
            LockModule();
        else
            UnlockModule();
        return S_OK;
    }

  private:
    ~CFactory() { UnlockModule(); }
    LONG m_refCount;
};

HRESULT SetRegistryValue(HKEY root, const wchar_t *subKey,
                         const wchar_t *valueName, const wchar_t *value) {
    HKEY key;
    LONG result = RegCreateKeyExW(root, subKey, 0, NULL, 0, KEY_WRITE, NULL,
                                  &key, NULL);
    if (result != ERROR_SUCCESS)
        return HRESULT_FROM_WIN32(result);
    result = RegSetValueExW(key, valueName, 0, REG_SZ,
                            reinterpret_cast<const BYTE *>(value),
                            static_cast<DWORD>((wcslen(value) + 1) *
                                               sizeof(wchar_t)));
    RegCloseKey(key);
    return result == ERROR_SUCCESS ? S_OK : HRESULT_FROM_WIN32(result);
}

const wchar_t *CLSID_KEY =
    L"CLSID\\{D252AAD0-4901-4E30-8D68-4C0B7E77DDD9}";
const wchar_t *PROGID_KEY = L"Comtypes.InprocPersistTest";
const wchar_t *PROGID_VERSION_KEY = L"Comtypes.InprocPersistTest.1";
const wchar_t *CLSID_STRING = L"{D252AAD0-4901-4E30-8D68-4C0B7E77DDD9}";

} // namespace

BOOL WINAPI DllMain(HINSTANCE hInstance, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) {
        g_hModule = hInstance;
        DisableThreadLibraryCalls(hInstance);
    }
    return TRUE;
}

STDAPI DllGetClassObject(REFCLSID rclsid, REFIID riid, void **ppv) {
    if (ppv == NULL)
        return E_POINTER;
    *ppv = NULL;
    if (rclsid != CLSID_InprocPersistTest)
        return CLASS_E_CLASSNOTAVAILABLE;
    CFactory *factory = new CFactory();
    HRESULT hr = factory->QueryInterface(riid, ppv);
    factory->Release();
    return hr;
}

STDAPI DllCanUnloadNow() {
    return g_lockCount == 0 ? S_OK : S_FALSE;
}

STDAPI DllRegisterServer() {
    wchar_t dllPath[MAX_PATH];
    if (GetModuleFileNameW(g_hModule, dllPath, MAX_PATH) == 0)
        return HRESULT_FROM_WIN32(GetLastError());

    wchar_t subKey[MAX_PATH];
    HRESULT hr = SetRegistryValue(HKEY_CLASSES_ROOT, CLSID_KEY, NULL,
                                  L"Comtypes Inproc Persist Test");
    if (FAILED(hr))
        return hr;
    StringCchPrintfW(subKey, MAX_PATH, L"%s\\InprocServer32", CLSID_KEY);
    hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL, dllPath);
    if (FAILED(hr))
        return hr;
    hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, L"ThreadingModel",
                          L"Apartment");
    if (FAILED(hr))
        return hr;
    StringCchPrintfW(subKey, MAX_PATH, L"%s\\ProgID", CLSID_KEY);
    hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL,
                          PROGID_VERSION_KEY);
    if (FAILED(hr))
        return hr;
    hr = SetRegistryValue(HKEY_CLASSES_ROOT, PROGID_VERSION_KEY, NULL,
                          L"Comtypes Inproc Persist Test");
    if (FAILED(hr))
        return hr;
    StringCchPrintfW(subKey, MAX_PATH, L"%s\\CLSID", PROGID_VERSION_KEY);
    hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL, CLSID_STRING);
    if (FAILED(hr))
        return hr;
    hr = SetRegistryValue(HKEY_CLASSES_ROOT, PROGID_KEY, NULL,
                          L"Comtypes Inproc Persist Test");
    if (FAILED(hr))
        return hr;
    StringCchPrintfW(subKey, MAX_PATH, L"%s\\CurVer", PROGID_KEY);
    hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL,
                          PROGID_VERSION_KEY);
    if (FAILED(hr))
        return hr;
    StringCchPrintfW(subKey, MAX_PATH, L"%s\\CLSID", PROGID_KEY);
    return SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL, CLSID_STRING);
}

STDAPI DllUnregisterServer() {
    // Delete only this coclass's keys; missing keys are not an
    // error, so unregistration is idempotent.
    RegDeleteTreeW(HKEY_CLASSES_ROOT, CLSID_KEY);
    RegDeleteTreeW(HKEY_CLASSES_ROOT, PROGID_VERSION_KEY);
    RegDeleteTreeW(HKEY_CLASSES_ROOT, PROGID_KEY);
    return S_OK;
}
