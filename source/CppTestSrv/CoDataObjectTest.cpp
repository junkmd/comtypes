// CoDataObjectTest.cpp
// Test double for OLE data transfer (IDataObject).
//
// The offered formats are CF_UNICODETEXT and CF_TEXT, both as
// TYMED_HGLOBAL with DVASPECT_CONTENT and lindex -1.  GetData
// allocates the global memory handle the caller then owns and
// releases with ReleaseStgMedium (pUnkForRelease is NULL).
// Advisory connections delegate to the system IDataAdviseHolder;
// changing Text notifies the registered sinks.
#include <objbase.h>
#include <oleauto.h>
#include <string.h>
#include "CoDataObjectTest.h"


namespace
{

const FORMATETC kFormats[] =
{
	{CF_UNICODETEXT, NULL, DVASPECT_CONTENT, -1, TYMED_HGLOBAL},
	{CF_TEXT, NULL, DVASPECT_CONTENT, -1, TYMED_HGLOBAL},
} ;
const ULONG kFormatCount = sizeof(kFormats) / sizeof(kFormats[0]) ;

BOOL IsSupportedFormat(const FORMATETC* pformatetc)
{
	if (pformatetc == NULL)
	{
		return FALSE ;
	}
	for (ULONG i = 0 ; i < kFormatCount ; i++)
	{
		if (pformatetc->cfFormat == kFormats[i].cfFormat
			&& (pformatetc->tymed & TYMED_HGLOBAL) != 0
			&& pformatetc->dwAspect == DVASPECT_CONTENT)
		{
			return TRUE ;
		}
	}
	return FALSE ;
}

// Minimal IEnumFORMATETC over a fixed FORMATETC array.  The
// enumerated structures carry no ptd, so Next is a plain copy.
class CEnumFormatEtc : public IEnumFORMATETC
{
public:
	CEnumFormatEtc(ULONG index) : m_ref(1), m_index(index) {}

	STDMETHODIMP QueryInterface(const IID& iid, void** ppv)
	{
		if (ppv == NULL)
		{
			return E_POINTER ;
		}
		if (iid == IID_IUnknown || iid == IID_IEnumFORMATETC)
		{
			*ppv = static_cast<IEnumFORMATETC*>(this) ;
			AddRef() ;
			return S_OK ;
		}
		*ppv = NULL ;
		return E_NOINTERFACE ;
	}

	STDMETHODIMP_(ULONG) AddRef()
	{
		return InterlockedIncrement(&m_ref) ;
	}

	STDMETHODIMP_(ULONG) Release()
	{
		ULONG ref = InterlockedDecrement(&m_ref) ;
		if (ref == 0)
		{
			delete this ;
		}
		return ref ;
	}

	STDMETHODIMP Next(ULONG celt, FORMATETC* rgelt, ULONG* pceltFetched)
	{
		if (rgelt == NULL || (celt != 1 && pceltFetched == NULL))
		{
			return E_POINTER ;
		}
		ULONG fetched = 0 ;
		while (fetched < celt && m_index < kFormatCount)
		{
			rgelt[fetched] = kFormats[m_index] ;
			fetched++ ;
			m_index++ ;
		}
		if (pceltFetched != NULL)
		{
			*pceltFetched = fetched ;
		}
		return fetched == celt ? S_OK : S_FALSE ;
	}

	STDMETHODIMP Skip(ULONG celt)
	{
		m_index += celt ;
		if (m_index > kFormatCount)
		{
			m_index = kFormatCount ;
			return S_FALSE ;
		}
		return S_OK ;
	}

	STDMETHODIMP Reset()
	{
		m_index = 0 ;
		return S_OK ;
	}

	STDMETHODIMP Clone(IEnumFORMATETC** ppenum)
	{
		if (ppenum == NULL)
		{
			return E_POINTER ;
		}
		*ppenum = new CEnumFormatEtc(m_index) ;
		return *ppenum != NULL ? S_OK : E_OUTOFMEMORY ;
	}

private:
	LONG m_ref ;
	ULONG m_index ;
} ;

} // namespace


CDataObjectTest::CDataObjectTest(IUnknown* pUnknownOuter)
	: CUnknown(pUnknownOuter),
	  m_text(NULL),
	  m_pAdviseHolder(NULL)
{
}

CDataObjectTest::~CDataObjectTest()
{
	SysFreeString(m_text) ;
	if (m_pAdviseHolder != NULL)
	{
		m_pAdviseHolder->Release() ;
	}
}

HRESULT CDataObjectTest::CreateInstance(IUnknown* pUnknownOuter,
                                        CUnknown** ppNewComponent)
{
	if (pUnknownOuter != NULL)
	{
		return CLASS_E_NOAGGREGATION ;
	}
	*ppNewComponent = new CDataObjectTest(pUnknownOuter) ;
	return S_OK ;
}

HRESULT __stdcall CDataObjectTest::NondelegatingQueryInterface(const IID& iid,
                                                               void** ppv)
{
	if (iid == IID_IDataObjectTest)
	{
		return FinishQI(static_cast<IDataObjectTest*>(this), ppv) ;
	}
	else if (iid == IID_IDataObject)
	{
		return FinishQI(static_cast<IDataObject*>(this), ppv) ;
	}
	return CUnknown::NondelegatingQueryInterface(iid, ppv) ;
}

void CDataObjectTest::FinalRelease()
{
	// The advise holder holds references to the sinks; drop it
	// with the object so no connection outlives it.
	if (m_pAdviseHolder != NULL)
	{
		m_pAdviseHolder->Release() ;
		m_pAdviseHolder = NULL ;
	}
}

HRESULT __stdcall CDataObjectTest::put_Text(BSTR value)
{
	BSTR copy = SysAllocString(value != NULL ? value : L"") ;
	if (copy == NULL)
	{
		return E_OUTOFMEMORY ;
	}
	SysFreeString(m_text) ;
	m_text = copy ;
	if (m_pAdviseHolder != NULL)
	{
		m_pAdviseHolder->SendOnDataChange(this, 0, 0) ;
	}
	return S_OK ;
}

HRESULT __stdcall CDataObjectTest::get_Text(BSTR* result)
{
	if (result == NULL)
	{
		return E_POINTER ;
	}
	*result = SysAllocString(m_text != NULL ? m_text : L"") ;
	return *result != NULL ? S_OK : E_OUTOFMEMORY ;
}

HRESULT __stdcall CDataObjectTest::GetData(FORMATETC* pformatetcIn,
                                           STGMEDIUM* pmedium)
{
	if (pmedium == NULL)
	{
		return E_POINTER ;
	}
	pmedium->tymed = TYMED_NULL ;
	pmedium->hGlobal = NULL ;
	pmedium->pUnkForRelease = NULL ;
	if (!IsSupportedFormat(pformatetcIn))
	{
		return DV_E_FORMATETC ;
	}
	const WCHAR* text = m_text != NULL ? m_text : L"" ;
	SIZE_T bytes ;
	if (pformatetcIn->cfFormat == CF_UNICODETEXT)
	{
		bytes = (wcslen(text) + 1) * sizeof(WCHAR) ;
	}
	else
	{
		bytes = wcslen(text) + 1 ;
	}
	HGLOBAL hGlobal = GlobalAlloc(GMEM_MOVEABLE | GMEM_SHARE, bytes) ;
	if (hGlobal == NULL)
	{
		return E_OUTOFMEMORY ;
	}
	void* locked = GlobalLock(hGlobal) ;
	if (locked == NULL)
	{
		GlobalFree(hGlobal) ;
		return E_OUTOFMEMORY ;
	}
	if (pformatetcIn->cfFormat == CF_UNICODETEXT)
	{
		memcpy(locked, text, bytes) ;
	}
	else
	{
		WideCharToMultiByte(CP_ACP, 0, text, -1,
		                    static_cast<char*>(locked),
		                    static_cast<int>(bytes), NULL, NULL) ;
	}
	GlobalUnlock(hGlobal) ;
	pmedium->tymed = TYMED_HGLOBAL ;
	pmedium->hGlobal = hGlobal ;
	return S_OK ;
}

HRESULT __stdcall CDataObjectTest::GetDataHere(FORMATETC* /*pformatetc*/,
                                               STGMEDIUM* /*pmedium*/)
{
	return E_NOTIMPL ;
}

HRESULT __stdcall CDataObjectTest::QueryGetData(FORMATETC* pformatetc)
{
	return IsSupportedFormat(pformatetc) ? S_OK : DV_E_FORMATETC ;
}

HRESULT __stdcall CDataObjectTest::GetCanonicalFormatEtc(FORMATETC* pformatectIn,
                                                         FORMATETC* pformatetcOut)
{
	if (pformatectIn == NULL || pformatetcOut == NULL)
	{
		return E_POINTER ;
	}
	*pformatetcOut = *pformatectIn ;
	pformatetcOut->ptd = NULL ;
	return DATA_S_SAMEFORMATETC ;
}

HRESULT __stdcall CDataObjectTest::SetData(FORMATETC* /*pformatetc*/,
                                           STGMEDIUM* /*pmedium*/,
                                           BOOL /*fRelease*/)
{
	return E_NOTIMPL ;
}

HRESULT __stdcall CDataObjectTest::EnumFormatEtc(DWORD dwDirection,
                                                 IEnumFORMATETC** ppenumFormatEtc)
{
	if (ppenumFormatEtc == NULL)
	{
		return E_POINTER ;
	}
	*ppenumFormatEtc = NULL ;
	if (dwDirection != DATADIR_GET)
	{
		return E_NOTIMPL ;
	}
	*ppenumFormatEtc = new CEnumFormatEtc(0) ;
	return *ppenumFormatEtc != NULL ? S_OK : E_OUTOFMEMORY ;
}

HRESULT CDataObjectTest::EnsureAdviseHolder()
{
	if (m_pAdviseHolder == NULL)
	{
		return CreateDataAdviseHolder(&m_pAdviseHolder) ;
	}
	return S_OK ;
}

HRESULT __stdcall CDataObjectTest::DAdvise(FORMATETC* pformatetc, DWORD advf,
                                           IAdviseSink* pAdvSink,
                                           DWORD* pdwConnection)
{
	HRESULT hr = EnsureAdviseHolder() ;
	if (FAILED(hr))
	{
		return hr ;
	}
	return m_pAdviseHolder->Advise(this, pformatetc, advf, pAdvSink,
	                               pdwConnection) ;
}

HRESULT __stdcall CDataObjectTest::DUnadvise(DWORD dwConnection)
{
	if (m_pAdviseHolder == NULL)
	{
		return OLE_E_NOCONNECTION ;
	}
	return m_pAdviseHolder->Unadvise(dwConnection) ;
}

HRESULT __stdcall CDataObjectTest::EnumDAdvise(IEnumSTATDATA** ppenumAdvise)
{
	if (ppenumAdvise == NULL)
	{
		return E_POINTER ;
	}
	*ppenumAdvise = NULL ;
	if (m_pAdviseHolder == NULL)
	{
		// No connection has ever been established.
		return E_FAIL ;
	}
	return m_pAdviseHolder->EnumAdvise(ppenumAdvise) ;
}
