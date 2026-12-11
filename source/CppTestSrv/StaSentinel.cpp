// In-process STA sentinel for cross-apartment finalizer tests.
//
// The object is created on an STA thread and owns a message-only
// window, a typical STA-affine resource: a window belongs to its
// creating thread, and DestroyWindow fails from any other thread.
// The destructor calls DestroyWindow and records where it ran and
// whether the cleanup succeeded, so a test that drops the last
// wrapper on another thread can observe the harm directly.
//
// Activation is registration-free: the test loads this DLL and calls
// DllGetClassObject directly.  ThreadingModel would only be registry
// metadata COM consults at activation; the scenario under test is a
// direct pointer obtained in one apartment being released from
// another, which is the same either way.

#include <windows.h>
#include <objbase.h>

// {0B18BD05-CDEE-4F9C-9612-83866BCEF218}
static const CLSID CLSID_StaSentinel = {
    0x0b18bd05, 0xcdee, 0x4f9c,
    {0x96, 0x12, 0x83, 0x86, 0x6b, 0xce, 0xf2, 0x18}};

struct StaSentinelRecord {
    DWORD ctorThreadId;
    DWORD dtorThreadId;
    HRESULT dtorApartmentHr;
    DWORD dtorApartmentType;
    BOOL destroyWindowOk;
    DWORD destroyWindowError;
    LONG liveCount;
    UINT_PTR hwnd;
};

static StaSentinelRecord g_record;
static volatile LONG g_liveCount = 0;
static volatile LONG g_lockCount = 0;
static HINSTANCE g_hInstance = NULL;

extern "C" __declspec(dllexport) void WINAPI StaSentinelReset(void) {
    ZeroMemory(&g_record, sizeof(g_record));
    g_record.liveCount = g_liveCount;
}

extern "C" __declspec(dllexport) void WINAPI
StaSentinelGetLastRecord(StaSentinelRecord* out) {
    *out = g_record;
    out->liveCount = g_liveCount;
}

class StaSentinel : public IUnknown {
   public:
    StaSentinel() : m_refCount(1), m_hwnd(NULL) {
        InterlockedIncrement(&g_liveCount);
        g_record.ctorThreadId = GetCurrentThreadId();
        // Message-only window owned by the creating (STA) thread.
        m_hwnd = CreateWindowExW(0, L"STATIC", L"StaSentinel", 0, 0, 0, 0, 0,
                                 HWND_MESSAGE, NULL, g_hInstance, NULL);
    }

    ~StaSentinel() {
        g_record.dtorThreadId = GetCurrentThreadId();
        APTTYPE aptType;
        APTTYPEQUALIFIER qualifier;
        g_record.dtorApartmentHr = CoGetApartmentType(&aptType, &qualifier);
        g_record.dtorApartmentType = (DWORD)aptType;
        SetLastError(0);
        g_record.destroyWindowOk = DestroyWindow(m_hwnd);
        g_record.destroyWindowError = GetLastError();
        g_record.hwnd = (UINT_PTR)m_hwnd;
        InterlockedDecrement(&g_liveCount);
    }

    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) {
        if (ppv == NULL) return E_POINTER;
        if (riid == IID_IUnknown) {
            *ppv = static_cast<IUnknown*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = NULL;
        return E_NOINTERFACE;
    }

    STDMETHODIMP_(ULONG) AddRef() { return InterlockedIncrement(&m_refCount); }

    STDMETHODIMP_(ULONG) Release() {
        ULONG count = InterlockedDecrement(&m_refCount);
        if (count == 0) delete this;
        return count;
    }

   private:
    volatile LONG m_refCount;
    HWND m_hwnd;
};

class StaSentinelFactory : public IClassFactory {
   public:
    StaSentinelFactory() : m_refCount(1) {}

    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) {
        if (ppv == NULL) return E_POINTER;
        if (riid == IID_IUnknown || riid == IID_IClassFactory) {
            *ppv = static_cast<IClassFactory*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = NULL;
        return E_NOINTERFACE;
    }

    STDMETHODIMP_(ULONG) AddRef() { return InterlockedIncrement(&m_refCount); }

    STDMETHODIMP_(ULONG) Release() {
        ULONG count = InterlockedDecrement(&m_refCount);
        if (count == 0) delete this;
        return count;
    }

    STDMETHODIMP CreateInstance(IUnknown* outer, REFIID riid, void** ppv) {
        if (ppv == NULL) return E_POINTER;
        *ppv = NULL;
        if (outer != NULL) return CLASS_E_NOAGGREGATION;
        StaSentinel* obj = new StaSentinel();
        HRESULT hr = obj->QueryInterface(riid, ppv);
        obj->Release();
        return hr;
    }

    STDMETHODIMP LockServer(BOOL lock) {
        if (lock) {
            InterlockedIncrement(&g_lockCount);
        } else {
            InterlockedDecrement(&g_lockCount);
        }
        return S_OK;
    }

   private:
    volatile LONG m_refCount;
};

extern "C" HRESULT WINAPI DllGetClassObject(REFCLSID rclsid, REFIID riid,
                                            void** ppv) {
    if (ppv == NULL) return E_POINTER;
    *ppv = NULL;
    if (rclsid != CLSID_StaSentinel) return CLASS_E_CLASSNOTAVAILABLE;
    StaSentinelFactory* factory = new StaSentinelFactory();
    HRESULT hr = factory->QueryInterface(riid, ppv);
    factory->Release();
    return hr;
}

extern "C" HRESULT WINAPI DllCanUnloadNow(void) {
    return (g_liveCount == 0 && g_lockCount == 0) ? S_OK : S_FALSE;
}

BOOL WINAPI DllMain(HINSTANCE hInstance, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) {
        g_hInstance = hInstance;
        DisableThreadLibraryCalls(hInstance);
    }
    return TRUE;
}
