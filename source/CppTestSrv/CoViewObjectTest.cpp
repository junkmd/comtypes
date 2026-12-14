// CoViewObjectTest.cpp
// Test double for OLE view objects (IViewObject and IViewObject2).
// See CoViewObjectTest.h for the contract.
//
// Every fixed value is asymmetric or distinct from the values of the
// neighbouring methods, so a swapped field, argument or vtable slot
// changes what the client observes.
#include <objbase.h>

#include "CoViewObjectTest.h"

// Documented Freeze return value; current SDK headers do not define it.
#ifndef VIEW_S_ALREADYFROZEN
#define VIEW_S_ALREADYFROZEN static_cast<HRESULT>(0x00040001L)
#endif

namespace
{

// The freeze cookie.  Non-zero and recognizable in a debugger.
const DWORD kFreezeCookie = 0x564F4652 ; // "VOFR"

// Validate the aspect/lindex pair shared by most methods.
HRESULT CheckAspectAndLindex(DWORD dwAspect, LONG lindex)
{
	if (dwAspect != DVASPECT_CONTENT)
	{
		return DV_E_DVASPECT ;
	}
	if (lindex != -1)
	{
		return DV_E_LINDEX ;
	}
	return S_OK ;
}

// Accept a NULL or minimally well-formed DVTARGETDEVICE and ignore its
// contents: the double has a single extent for every target device.
HRESULT CheckTargetDevice(const DVTARGETDEVICE* ptd)
{
	if (ptd != NULL && ptd->tdSize < sizeof(DVTARGETDEVICE))
	{
		return E_INVALIDARG ;
	}
	return S_OK ;
}

} // namespace

CViewObjectTest::CViewObjectTest(IUnknown* pUnknownOuter)
: CUnknown(pUnknownOuter),
  m_adviseAspect(0),
  m_advf(0),
  m_pAdvSink(NULL),
  m_frozen(FALSE)
{
}

CViewObjectTest::~CViewObjectTest()
{
	if (m_pAdvSink != NULL)
	{
		m_pAdvSink->Release() ;
	}
}

HRESULT CViewObjectTest::CreateInstance(IUnknown* pUnknownOuter,
                                        CUnknown** ppNewComponent)
{
	if (pUnknownOuter != NULL)
	{
		return CLASS_E_NOAGGREGATION ;
	}
	*ppNewComponent = new CViewObjectTest(pUnknownOuter) ;
	return S_OK ;
}

HRESULT __stdcall CViewObjectTest::NondelegatingQueryInterface(const IID& iid,
                                                               void** ppv)
{
	if (iid == IID_IViewObjectTest)
	{
		return FinishQI(static_cast<IViewObjectTest*>(this), ppv) ;
	}
	else if (iid == IID_IViewObject2)
	{
		return FinishQI(static_cast<IViewObject2*>(this), ppv) ;
	}
	else if (iid == IID_IViewObject)
	{
		return FinishQI(static_cast<IViewObject*>(this), ppv) ;
	}
	else if (iid == IID_IAdviseSink)
	{
		return FinishQI(static_cast<IAdviseSink*>(this), ppv) ;
	}
	return CUnknown::NondelegatingQueryInterface(iid, ppv) ;
}

HRESULT __stdcall CViewObjectTest::get_Value(long* result)
{
	if (result == NULL)
	{
		return E_POINTER ;
	}
	*result = 1234567 ;
	return S_OK ;
}

HRESULT __stdcall CViewObjectTest::Draw(DWORD, LONG, void*,
                                        DVTARGETDEVICE*, HDC, HDC,
                                        LPCRECTL, LPCRECTL,
                                        BOOL (__stdcall*)(ULONG_PTR),
                                        ULONG_PTR)
{
	// Out-of-process: the client's HDC does not denote a drawing
	// surface in this process.
	return E_NOTIMPL ;
}

HRESULT __stdcall CViewObjectTest::GetColorSet(DWORD dwDrawAspect,
                                               LONG lindex, void* pvAspect,
                                               DVTARGETDEVICE* ptd,
                                               HDC, LOGPALETTE** ppColorSet)
{
	if (ppColorSet == NULL)
	{
		return E_POINTER ;
	}
	*ppColorSet = NULL ;
	HRESULT hr = CheckAspectAndLindex(dwDrawAspect, lindex) ;
	if (FAILED(hr))
	{
		return hr ;
	}
	if (pvAspect != NULL)
	{
		return E_INVALIDARG ;
	}
	hr = CheckTargetDevice(ptd) ;
	if (FAILED(hr))
	{
		return hr ;
	}
	// LOGPALETTE already includes the first entry inline.
	LOGPALETTE* palette = static_cast<LOGPALETTE*>(
		CoTaskMemAlloc(sizeof(LOGPALETTE) + sizeof(PALETTEENTRY))) ;
	if (palette == NULL)
	{
		return E_OUTOFMEMORY ;
	}
	palette->palVersion = 0x300 ;
	palette->palNumEntries = 2 ;
	palette->palPalEntry[0].peRed = 10 ;
	palette->palPalEntry[0].peGreen = 20 ;
	palette->palPalEntry[0].peBlue = 30 ;
	palette->palPalEntry[0].peFlags = 0 ;
	palette->palPalEntry[1].peRed = 200 ;
	palette->palPalEntry[1].peGreen = 150 ;
	palette->palPalEntry[1].peBlue = 100 ;
	palette->palPalEntry[1].peFlags = PC_RESERVED ;
	*ppColorSet = palette ;
	return S_OK ;
}

HRESULT __stdcall CViewObjectTest::Freeze(DWORD dwDrawAspect, LONG lindex,
                                          void* pvAspect, DWORD* pdwFreeze)
{
	if (pdwFreeze == NULL)
	{
		return E_POINTER ;
	}
	*pdwFreeze = 0 ;
	HRESULT hr = CheckAspectAndLindex(dwDrawAspect, lindex) ;
	if (FAILED(hr))
	{
		return hr ;
	}
	if (pvAspect != NULL)
	{
		return E_INVALIDARG ;
	}
	*pdwFreeze = kFreezeCookie ;
	if (m_frozen)
	{
		return VIEW_S_ALREADYFROZEN ;
	}
	m_frozen = TRUE ;
	return S_OK ;
}

HRESULT __stdcall CViewObjectTest::Unfreeze(DWORD dwFreeze)
{
	if (!m_frozen || dwFreeze != kFreezeCookie)
	{
		return OLE_E_NOCONNECTION ;
	}
	m_frozen = FALSE ;
	return S_OK ;
}

HRESULT __stdcall CViewObjectTest::SetAdvise(DWORD dwAspect, DWORD advf,
                                             IAdviseSink* pAdvSink)
{
	// AddRef the new sink before releasing the old one, so assigning
	// the retained sink to itself keeps it alive.
	if (pAdvSink != NULL)
	{
		pAdvSink->AddRef() ;
	}
	if (m_pAdvSink != NULL)
	{
		m_pAdvSink->Release() ;
	}
	m_pAdvSink = pAdvSink ;
	m_adviseAspect = dwAspect ;
	m_advf = advf ;
	return S_OK ;
}

HRESULT __stdcall CViewObjectTest::GetAdvise(DWORD* pdwAspect, DWORD* pAdvf,
                                             IAdviseSink** ppAdvSink)
{
	if (pdwAspect == NULL || pAdvf == NULL || ppAdvSink == NULL)
	{
		return E_POINTER ;
	}
	*pdwAspect = m_adviseAspect ;
	*pAdvf = m_advf ;
	*ppAdvSink = m_pAdvSink ;
	if (m_pAdvSink != NULL)
	{
		m_pAdvSink->AddRef() ;
	}
	return S_OK ;
}

HRESULT __stdcall CViewObjectTest::GetExtent(DWORD dwDrawAspect, LONG lindex,
                                             DVTARGETDEVICE* ptd,
                                             LPSIZEL lpsizel)
{
	if (lpsizel == NULL)
	{
		return E_POINTER ;
	}
	HRESULT hr = CheckAspectAndLindex(dwDrawAspect, lindex) ;
	if (FAILED(hr))
	{
		return hr ;
	}
	hr = CheckTargetDevice(ptd) ;
	if (FAILED(hr))
	{
		return hr ;
	}
	lpsizel->cx = 1234 ;
	lpsizel->cy = 567 ;
	return S_OK ;
}


void __stdcall CViewObjectTest::OnDataChange(FORMATETC*, STGMEDIUM*)
{
}

void __stdcall CViewObjectTest::OnViewChange(DWORD, LONG)
{
}

void __stdcall CViewObjectTest::OnRename(IMoniker*)
{
}

void __stdcall CViewObjectTest::OnSave()
{
}

void __stdcall CViewObjectTest::OnClose()
{
}
