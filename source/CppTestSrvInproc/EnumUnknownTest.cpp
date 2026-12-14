#include "EnumUnknownTest.h"

// {A8CB02BD-1EEA-475D-80E9-D5282B8EE26C}
const CLSID CLSID_EnumUnknownTest = {
    0xA8CB02BD, 0x1EEA, 0x475D,
    {0x80, 0xE9, 0xD5, 0x28, 0x2B, 0x8E, 0xE2, 0x6C}};

// Defined in InprocServer.cpp; tracks live objects for DllCanUnloadNow.
void LockModule();
void UnlockModule();

namespace {

// An element of the enumeration.  It implements only IUnknown; the
// tests distinguish the two elements by COM identity.
class CElement : public IUnknown {
  public:
    CElement() : m_refCount(1) { LockModule(); }

    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (ppv == NULL)
            return E_POINTER;
        *ppv = NULL;
        if (riid == IID_IUnknown) {
            *ppv = static_cast<IUnknown *>(this);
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

  private:
    ~CElement() { UnlockModule(); }
    LONG m_refCount;
};

// IEnumUnknown over two elements, with the standard enumeration
// semantics: Next returns S_OK only when it fetched exactly the
// requested number of elements and S_FALSE when it fetched fewer,
// Skip reports S_FALSE when fewer than requested remain, Reset
// rewinds, and Clone copies the current position into an
// independent enumerator.
class CEnumUnknownTest : public IEnumUnknown {
  public:
    CEnumUnknownTest(IUnknown *first, IUnknown *second, ULONG index)
        : m_refCount(1), m_index(index) {
        m_items[0] = first;
        m_items[1] = second;
        m_items[0]->AddRef();
        m_items[1]->AddRef();
        LockModule();
    }

    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (ppv == NULL)
            return E_POINTER;
        *ppv = NULL;
        if (riid == IID_IUnknown || riid == IID_IEnumUnknown) {
            *ppv = static_cast<IEnumUnknown *>(this);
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

    STDMETHODIMP Next(ULONG celt, IUnknown **rgelt, ULONG *pceltFetched) {
        if (rgelt == NULL)
            return E_POINTER;
        if (pceltFetched == NULL && celt != 1)
            return E_INVALIDARG;
        ULONG fetched = 0;
        while (fetched < celt && m_index < 2) {
            // Each returned element carries a reference owned by
            // the caller.
            rgelt[fetched] = m_items[m_index];
            rgelt[fetched]->AddRef();
            ++fetched;
            ++m_index;
        }
        if (pceltFetched != NULL)
            *pceltFetched = fetched;
        return fetched == celt ? S_OK : S_FALSE;
    }

    STDMETHODIMP Skip(ULONG celt) {
        ULONG remaining = 2 - m_index;
        if (celt > remaining) {
            m_index = 2;
            return S_FALSE;
        }
        m_index += celt;
        return S_OK;
    }

    STDMETHODIMP Reset() {
        m_index = 0;
        return S_OK;
    }

    STDMETHODIMP Clone(IEnumUnknown **ppenum) {
        if (ppenum == NULL)
            return E_POINTER;
        *ppenum = new CEnumUnknownTest(m_items[0], m_items[1], m_index);
        return S_OK;
    }

  private:
    ~CEnumUnknownTest() {
        m_items[0]->Release();
        m_items[1]->Release();
        UnlockModule();
    }

    LONG m_refCount;
    ULONG m_index;
    IUnknown *m_items[2];
};

} // namespace

IUnknown *CreateEnumUnknownTest() {
    CElement *first = new CElement();
    CElement *second = new CElement();
    IUnknown *enumerator = new CEnumUnknownTest(first, second, 0);
    first->Release();
    second->Release();
    return enumerator;
}
