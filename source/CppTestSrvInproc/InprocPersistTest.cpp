#include "InprocPersistTest.h"

// {D252AAD0-4901-4E30-8D68-4C0B7E77DDD9}
const CLSID CLSID_InprocPersistTest = {
    0xD252AAD0, 0x4901, 0x4E30,
    {0x8D, 0x68, 0x4C, 0x0B, 0x7E, 0x77, 0xDD, 0xD9}};

// Defined in InprocServer.cpp; tracks live objects for DllCanUnloadNow.
void LockModule();
void UnlockModule();

namespace {

// The smallest useful double for this server: it implements only
// IPersist, and GetClassID returns its own CLSID.  That is enough
// for a smoke test of the whole in-process path -- registration,
// DllGetClassObject, class factory, QueryInterface identity, and
// release -- against a real external DLL.
class CInprocPersistTest : public IPersist {
  public:
    CInprocPersistTest() : m_refCount(1) { LockModule(); }

    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (ppv == NULL)
            return E_POINTER;
        *ppv = NULL;
        if (riid == IID_IUnknown || riid == IID_IPersist) {
            *ppv = static_cast<IPersist *>(this);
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

    STDMETHODIMP GetClassID(CLSID *pClassID) {
        if (pClassID == NULL)
            return E_POINTER;
        *pClassID = CLSID_InprocPersistTest;
        return S_OK;
    }

  private:
    ~CInprocPersistTest() { UnlockModule(); }
    LONG m_refCount;
};

} // namespace

IUnknown *CreateInprocPersistTest() { return new CInprocPersistTest(); }
