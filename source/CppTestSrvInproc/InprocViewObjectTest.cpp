#include "InprocViewObjectTest.h"

#include <oleidl.h>
#include <ocidl.h>

// {393C890F-00A6-422A-9AC0-356620058FDD}
const CLSID CLSID_InprocViewObjectTest = {
    0x393C890F, 0x00A6, 0x422A,
    {0x9A, 0xC0, 0x35, 0x66, 0x20, 0x05, 0x8F, 0xDD}};

// Defined in InprocServer.cpp; tracks live objects for DllCanUnloadNow.
void LockModule();
void UnlockModule();

// Documented Freeze return value; current SDK headers do not define it.
#ifndef VIEW_S_ALREADYFROZEN
#define VIEW_S_ALREADYFROZEN static_cast<HRESULT>(0x00040001L)
#endif

namespace {

// The freeze cookie.  Non-zero and recognizable in a debugger.
const DWORD kFreezeCookie = 0x564F4652; // "VOFR"

// The palette this object declares through GetColorSet and draws
// with in Draw.  The two entries are asymmetric so that a swapped
// entry, field, or half of the drawing is detectable.  Entry 1
// carries PC_RESERVED, as a real object's palette may.
const PALETTEENTRY kPaletteEntries[2] = {
    {10, 20, 30, 0},
    {200, 150, 100, PC_RESERVED},
};

HRESULT CheckAspectAndLindex(DWORD dwAspect, LONG lindex) {
    if (dwAspect != DVASPECT_CONTENT)
        return DV_E_DVASPECT;
    if (lindex != -1)
        return DV_E_LINDEX;
    return S_OK;
}

// Accept a NULL or minimally well-formed DVTARGETDEVICE and ignore
// its contents: the double draws the same for every target device.
HRESULT CheckTargetDevice(const DVTARGETDEVICE *ptd) {
    if (ptd != NULL && ptd->tdSize < sizeof(DVTARGETDEVICE))
        return E_INVALIDARG;
    return S_OK;
}

// A minimal real view object: it declares a two-entry palette
// through GetColorSet and draws with exactly those colors, keeps
// the advise setting and the freeze state between calls, and
// returns fixed, asymmetric values elsewhere so that field order,
// argument order, and vtable slot mistakes are detectable.
//
// Draw treats lprcBounds as device units and fills its left half
// with palette entry 0 and its right half with entry 1.  That is
// the smallest drawing that lets a test verify the declared
// palette and the drawn colors agree.
class CInprocViewObjectTest : public IViewObjectEx,
                              public IAdviseSink {
  public:
    CInprocViewObjectTest()
        : m_refCount(1), m_adviseAspect(0), m_advf(0), m_pAdvSink(NULL),
          m_frozen(FALSE) {
        LockModule();
    }

    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (ppv == NULL)
            return E_POINTER;
        *ppv = NULL;
        if (riid == IID_IUnknown || riid == IID_IViewObject ||
            riid == IID_IViewObject2 || riid == IID_IViewObjectEx) {
            *ppv = static_cast<IViewObjectEx *>(this);
            AddRef();
            return S_OK;
        }
        if (riid == IID_IAdviseSink) {
            *ppv = static_cast<IAdviseSink *>(this);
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

    STDMETHODIMP Draw(DWORD dwDrawAspect, LONG lindex, void *pvAspect,
                      DVTARGETDEVICE *ptd, HDC /*hdcTargetDev*/,
                      HDC hdcDraw, LPCRECTL lprcBounds,
                      LPCRECTL /*lprcWBounds*/,
                      BOOL(__stdcall * /*pfnContinue*/)(ULONG_PTR),
                      ULONG_PTR /*dwContinue*/) {
        HRESULT hr = CheckAspectAndLindex(dwDrawAspect, lindex);
        if (FAILED(hr))
            return hr;
        if (pvAspect != NULL)
            return E_INVALIDARG;
        hr = CheckTargetDevice(ptd);
        if (FAILED(hr))
            return hr;
        if (hdcDraw == NULL || lprcBounds == NULL)
            return E_INVALIDARG;
        LONG middle = lprcBounds->left +
                      (lprcBounds->right - lprcBounds->left) / 2;
        RECT halves[2] = {
            {lprcBounds->left, lprcBounds->top, middle, lprcBounds->bottom},
            {middle, lprcBounds->top, lprcBounds->right, lprcBounds->bottom},
        };
        for (int i = 0; i < 2; ++i) {
            const PALETTEENTRY &entry = kPaletteEntries[i];
            HBRUSH brush = CreateSolidBrush(
                RGB(entry.peRed, entry.peGreen, entry.peBlue));
            if (brush == NULL)
                return E_OUTOFMEMORY;
            FillRect(hdcDraw, &halves[i], brush);
            DeleteObject(brush);
        }
        return S_OK;
    }

    STDMETHODIMP GetColorSet(DWORD dwDrawAspect, LONG lindex,
                             void *pvAspect, DVTARGETDEVICE *ptd,
                             HDC /*hicTargetDev*/,
                             LOGPALETTE **ppColorSet) {
        if (ppColorSet == NULL)
            return E_POINTER;
        *ppColorSet = NULL;
        HRESULT hr = CheckAspectAndLindex(dwDrawAspect, lindex);
        if (FAILED(hr))
            return hr;
        if (pvAspect != NULL)
            return E_INVALIDARG;
        hr = CheckTargetDevice(ptd);
        if (FAILED(hr))
            return hr;
        // LOGPALETTE already includes the first entry inline.  The
        // caller owns the allocation and frees it with
        // CoTaskMemFree (the Python wrapper copies and frees it).
        LOGPALETTE *palette = static_cast<LOGPALETTE *>(
            CoTaskMemAlloc(sizeof(LOGPALETTE) + sizeof(PALETTEENTRY)));
        if (palette == NULL)
            return E_OUTOFMEMORY;
        palette->palVersion = 0x300;
        palette->palNumEntries = 2;
        palette->palPalEntry[0] = kPaletteEntries[0];
        palette->palPalEntry[1] = kPaletteEntries[1];
        *ppColorSet = palette;
        return S_OK;
    }

    STDMETHODIMP Freeze(DWORD dwDrawAspect, LONG lindex, void *pvAspect,
                        DWORD *pdwFreeze) {
        if (pdwFreeze == NULL)
            return E_POINTER;
        *pdwFreeze = 0;
        HRESULT hr = CheckAspectAndLindex(dwDrawAspect, lindex);
        if (FAILED(hr))
            return hr;
        if (pvAspect != NULL)
            return E_INVALIDARG;
        *pdwFreeze = kFreezeCookie;
        if (m_frozen)
            return VIEW_S_ALREADYFROZEN;
        m_frozen = TRUE;
        return S_OK;
    }

    STDMETHODIMP Unfreeze(DWORD dwFreeze) {
        if (!m_frozen || dwFreeze != kFreezeCookie)
            return OLE_E_NOCONNECTION;
        m_frozen = FALSE;
        return S_OK;
    }

    STDMETHODIMP SetAdvise(DWORD dwAspect, DWORD advf,
                           IAdviseSink *pAdvSink) {
        // AddRef the new sink before releasing the old one, so
        // assigning the retained sink to itself keeps it alive.
        if (pAdvSink != NULL)
            pAdvSink->AddRef();
        if (m_pAdvSink != NULL)
            m_pAdvSink->Release();
        m_pAdvSink = pAdvSink;
        m_adviseAspect = dwAspect;
        m_advf = advf;
        return S_OK;
    }

    STDMETHODIMP GetAdvise(DWORD *pdwAspect, DWORD *pAdvf,
                           IAdviseSink **ppAdvSink) {
        if (pdwAspect == NULL || pAdvf == NULL || ppAdvSink == NULL)
            return E_POINTER;
        *pdwAspect = m_adviseAspect;
        *pAdvf = m_advf;
        *ppAdvSink = m_pAdvSink;
        if (m_pAdvSink != NULL)
            m_pAdvSink->AddRef();
        return S_OK;
    }

    STDMETHODIMP GetExtent(DWORD dwDrawAspect, LONG lindex,
                           DVTARGETDEVICE *ptd, LPSIZEL lpsizel) {
        if (lpsizel == NULL)
            return E_POINTER;
        HRESULT hr = CheckAspectAndLindex(dwDrawAspect, lindex);
        if (FAILED(hr))
            return hr;
        hr = CheckTargetDevice(ptd);
        if (FAILED(hr))
            return hr;
        lpsizel->cx = 1234;
        lpsizel->cy = 567;
        return S_OK;
    }

    STDMETHODIMP GetRect(DWORD dwAspect, LPRECTL pRect) {
        if (pRect == NULL)
            return E_POINTER;
        if (dwAspect != DVASPECT_CONTENT && dwAspect != DVASPECT_OPAQUE)
            return DV_E_DVASPECT;
        pRect->left = 10;
        pRect->top = 20;
        pRect->right = 310;
        pRect->bottom = 220;
        return S_OK;
    }

    STDMETHODIMP GetViewStatus(DWORD *pdwStatus) {
        if (pdwStatus == NULL)
            return E_POINTER;
        *pdwStatus = VIEWSTATUS_OPAQUE | VIEWSTATUS_SOLIDBKGND;
        return S_OK;
    }

    STDMETHODIMP QueryHitPoint(DWORD dwAspect, LPCRECT pRectBounds,
                               POINT ptlLoc, LONG /*lCloseHint*/,
                               DWORD *pHitResult) {
        if (pRectBounds == NULL || pHitResult == NULL)
            return E_POINTER;
        if (dwAspect != DVASPECT_CONTENT)
            return DV_E_DVASPECT;
        bool inside = ptlLoc.x >= pRectBounds->left &&
                      ptlLoc.x < pRectBounds->right &&
                      ptlLoc.y >= pRectBounds->top &&
                      ptlLoc.y < pRectBounds->bottom;
        *pHitResult = inside ? HITRESULT_HIT : HITRESULT_OUTSIDE;
        return S_OK;
    }

    STDMETHODIMP QueryHitRect(DWORD dwAspect, LPCRECT pRectBounds,
                              LPCRECT pRectLoc, LONG /*lCloseHint*/,
                              DWORD *pHitResult) {
        if (pRectBounds == NULL || pRectLoc == NULL ||
            pHitResult == NULL)
            return E_POINTER;
        if (dwAspect != DVASPECT_CONTENT)
            return DV_E_DVASPECT;
        bool overlap = pRectLoc->left < pRectBounds->right &&
                       pRectLoc->right > pRectBounds->left &&
                       pRectLoc->top < pRectBounds->bottom &&
                       pRectLoc->bottom > pRectBounds->top;
        *pHitResult = overlap ? HITRESULT_HIT : HITRESULT_OUTSIDE;
        return S_OK;
    }

    STDMETHODIMP GetNaturalExtent(DWORD dwAspect, LONG lindex,
                                  DVTARGETDEVICE *ptd,
                                  HDC /*hicTargetDev*/,
                                  DVEXTENTINFO *pExtentInfo,
                                  LPSIZEL pSizel) {
        if (pExtentInfo == NULL || pSizel == NULL)
            return E_POINTER;
        HRESULT hr = CheckAspectAndLindex(dwAspect, lindex);
        if (FAILED(hr))
            return hr;
        hr = CheckTargetDevice(ptd);
        if (FAILED(hr))
            return hr;
        if (pExtentInfo->cb != sizeof(DVEXTENTINFO))
            return E_INVALIDARG;
        if (pExtentInfo->dwExtentMode == DVEXTENT_CONTENT) {
            pSizel->cx = 4321;
            pSizel->cy = 765;
            return S_OK;
        }
        if (pExtentInfo->dwExtentMode == DVEXTENT_INTEGRAL) {
            *pSizel = pExtentInfo->sizelProposed;
            return S_OK;
        }
        return E_INVALIDARG;
    }


    // IAdviseSink callbacks are no-ops: an instance stands in for
    // an advise sink in SetAdvise tests, where retention and
    // identity are what is pinned.  The client-side IAdviseSink
    // is still a fake IUnknown alias, so callbacks cannot be
    // exercised from Python yet.
    STDMETHODIMP_(void) OnDataChange(FORMATETC *, STGMEDIUM *) {}
    STDMETHODIMP_(void) OnViewChange(DWORD, LONG) {}
    STDMETHODIMP_(void) OnRename(IMoniker *) {}
    STDMETHODIMP_(void) OnSave() {}
    STDMETHODIMP_(void) OnClose() {}


  private:
    ~CInprocViewObjectTest() {
        if (m_pAdvSink != NULL)
            m_pAdvSink->Release();
        UnlockModule();
    }

    LONG m_refCount;
    DWORD m_adviseAspect;
    DWORD m_advf;
    // The retained advise sink, or NULL.
    IAdviseSink *m_pAdvSink;
    BOOL m_frozen;
};

} // namespace

IUnknown *CreateInprocViewObjectTest() {
    return static_cast<IViewObjectEx *>(new CInprocViewObjectTest());
}
