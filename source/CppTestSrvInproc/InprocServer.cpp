// In-process COM test server.
//
// This DLL hosts test doubles for behavior that can only be
// verified in-process (interfaces declared [local], HDC-based
// methods, apartment and lifetime semantics).  Marshaling
// verification stays with the out-of-process server in
// source/CppTestSrv; the two servers share no code.
//
// Registration is through DllRegisterServer/DllUnregisterServer
// (regsvr32), writing only these coclasses' CLSID and ProgID keys.

#include <windows.h>
#include <objbase.h>
#include <strsafe.h>

#include "InprocPersistTest.h"
#include "InprocViewObjectTest.h"

static HMODULE g_hModule = NULL;
static LONG g_lockCount = 0;

void LockModule() { InterlockedIncrement(&g_lockCount); }
void UnlockModule() { InterlockedDecrement(&g_lockCount); }

namespace {

struct CoclassEntry {
    const CLSID *clsid;
    const wchar_t *clsidString;
    const wchar_t *progId;
    const wchar_t *progIdVersion;
    const wchar_t *description;
    IUnknown *(*create)();
};

const CoclassEntry kCoclasses[] = {
    {&CLSID_InprocPersistTest,
     L"{D252AAD0-4901-4E30-8D68-4C0B7E77DDD9}",
     L"Comtypes.InprocPersistTest", L"Comtypes.InprocPersistTest.1",
     L"Comtypes Inproc Persist Test", CreateInprocPersistTest},
    {&CLSID_InprocViewObjectTest,
     L"{393C890F-00A6-422A-9AC0-356620058FDD}",
     L"Comtypes.InprocViewObjectTest",
     L"Comtypes.InprocViewObjectTest.1",
     L"Comtypes Inproc View Object Test", CreateInprocViewObjectTest},
};

class CFactory : public IClassFactory {
  public:
    explicit CFactory(const CoclassEntry *entry)
        : m_refCount(1), m_entry(entry) {
        LockModule();
    }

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
        IUnknown *object = m_entry->create();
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
    const CoclassEntry *m_entry;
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
    const CoclassEntry *entry = NULL;
    for (const CoclassEntry &candidate : kCoclasses) {
        if (rclsid == *candidate.clsid) {
            entry = &candidate;
            break;
        }
    }
    if (entry == NULL)
        return CLASS_E_CLASSNOTAVAILABLE;
    CFactory *factory = new CFactory(entry);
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

    for (const CoclassEntry &entry : kCoclasses) {
        wchar_t clsidKey[MAX_PATH];
        wchar_t subKey[MAX_PATH];
        StringCchPrintfW(clsidKey, MAX_PATH, L"CLSID\\%s",
                         entry.clsidString);
        HRESULT hr = SetRegistryValue(HKEY_CLASSES_ROOT, clsidKey, NULL,
                                      entry.description);
        if (FAILED(hr))
            return hr;
        StringCchPrintfW(subKey, MAX_PATH, L"%s\\InprocServer32",
                         clsidKey);
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL, dllPath);
        if (FAILED(hr))
            return hr;
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey,
                              L"ThreadingModel", L"Apartment");
        if (FAILED(hr))
            return hr;
        StringCchPrintfW(subKey, MAX_PATH, L"%s\\ProgID", clsidKey);
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL,
                              entry.progIdVersion);
        if (FAILED(hr))
            return hr;
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, entry.progIdVersion,
                              NULL, entry.description);
        if (FAILED(hr))
            return hr;
        StringCchPrintfW(subKey, MAX_PATH, L"%s\\CLSID",
                         entry.progIdVersion);
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL,
                              entry.clsidString);
        if (FAILED(hr))
            return hr;
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, entry.progId, NULL,
                              entry.description);
        if (FAILED(hr))
            return hr;
        StringCchPrintfW(subKey, MAX_PATH, L"%s\\CurVer", entry.progId);
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL,
                              entry.progIdVersion);
        if (FAILED(hr))
            return hr;
        StringCchPrintfW(subKey, MAX_PATH, L"%s\\CLSID", entry.progId);
        hr = SetRegistryValue(HKEY_CLASSES_ROOT, subKey, NULL,
                              entry.clsidString);
        if (FAILED(hr))
            return hr;
    }
    return S_OK;
}

STDAPI DllUnregisterServer() {
    // Delete only these coclasses' keys; missing keys are not an
    // error, so unregistration is idempotent.
    for (const CoclassEntry &entry : kCoclasses) {
        wchar_t clsidKey[MAX_PATH];
        StringCchPrintfW(clsidKey, MAX_PATH, L"CLSID\\%s",
                         entry.clsidString);
        RegDeleteTreeW(HKEY_CLASSES_ROOT, clsidKey);
        RegDeleteTreeW(HKEY_CLASSES_ROOT, entry.progIdVersion);
        RegDeleteTreeW(HKEY_CLASSES_ROOT, entry.progId);
    }
    return S_OK;
}
