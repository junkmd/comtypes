// CoRotRegistrationTest.cpp
// Test double for Running Object Table (ROT) registration.
//
// RegisterInRunningObjectTable registers this instance twice:
//   - in the ROT under the item moniker "!" + Name, so clients in
//     the same window station can enumerate it and retrieve this
//     specific instance by its display name (an
//     activate-as-activator server must not set
//     ROTFLAGS_ALLOWANYCLIENT);
//   - as the active object for CLSID_CoRotRegistrationTest (weak),
//     which is keyed by CLSID only, so a second instance of the
//     same coclass cannot be told apart through GetActiveObject.
// Both registrations are revoked by
// UnregisterFromRunningObjectTable, and also on final release, so
// no ROT entry is left behind.  Registering and unregistering are
// idempotent.
#include <objbase.h>
#include <oleauto.h>
#include "CoRotRegistrationTest.h"


CRotRegistrationTest::CRotRegistrationTest(IUnknown* pUnknownOuter)
	: CUnknown(pUnknownOuter),
	  m_name(NULL),
	  m_dwRotCookie(0),
	  m_dwActiveCookie(0),
	  m_registered(FALSE)
{
}

CRotRegistrationTest::~CRotRegistrationTest()
{
	SysFreeString(m_name) ;
}

HRESULT CRotRegistrationTest::CreateInstance(IUnknown* pUnknownOuter,
                                             CUnknown** ppNewComponent)
{
	if (pUnknownOuter != NULL)
	{
		return CLASS_E_NOAGGREGATION ;
	}
	*ppNewComponent = new CRotRegistrationTest(pUnknownOuter) ;
	return S_OK ;
}

HRESULT __stdcall CRotRegistrationTest::NondelegatingQueryInterface(const IID& iid,
                                                                    void** ppv)
{
	if (iid == IID_IRotRegistrationTest)
	{
		return FinishQI(static_cast<IRotRegistrationTest*>(this), ppv) ;
	}
	return CUnknown::NondelegatingQueryInterface(iid, ppv) ;
}

void CRotRegistrationTest::FinalRelease()
{
	// Never leave a ROT entry pointing at a destroyed instance.
	UnregisterFromRunningObjectTable() ;
	CUnknown::FinalRelease() ;
}

HRESULT __stdcall CRotRegistrationTest::get_Name(BSTR* result)
{
	if (result == NULL)
	{
		return E_POINTER ;
	}
	*result = SysAllocString(m_name) ;
	if (m_name != NULL && *result == NULL)
	{
		return E_OUTOFMEMORY ;
	}
	return S_OK ;
}

HRESULT __stdcall CRotRegistrationTest::put_Name(BSTR value)
{
	if (m_registered)
	{
		// The item moniker display name is derived from Name;
		// changing it while registered would orphan the entry.
		return E_UNEXPECTED ;
	}
	BSTR name = SysAllocString(value) ;
	if (value != NULL && name == NULL)
	{
		return E_OUTOFMEMORY ;
	}
	SysFreeString(m_name) ;
	m_name = name ;
	return S_OK ;
}

HRESULT __stdcall CRotRegistrationTest::RegisterInRunningObjectTable()
{
	if (m_registered)
	{
		return S_OK ;
	}
	if (m_name == NULL || m_name[0] == L'\0')
	{
		return E_UNEXPECTED ;
	}

	IMoniker* pmk = NULL ;
	HRESULT hr = CreateItemMoniker(L"!", m_name, &pmk) ;
	if (FAILED(hr))
	{
		return hr ;
	}

	IRunningObjectTable* prot = NULL ;
	hr = GetRunningObjectTable(0, &prot) ;
	if (SUCCEEDED(hr))
	{
		hr = prot->Register(0,
		                    GetOuterUnknown(), pmk, &m_dwRotCookie) ;
	}
	if (SUCCEEDED(hr))
	{
		hr = RegisterActiveObject(GetOuterUnknown(),
		                          CLSID_CoRotRegistrationTest,
		                          ACTIVEOBJECT_WEAK, &m_dwActiveCookie) ;
		if (FAILED(hr))
		{
			prot->Revoke(m_dwRotCookie) ;
			m_dwRotCookie = 0 ;
		}
	}
	if (prot != NULL)
	{
		prot->Release() ;
	}
	pmk->Release() ;
	if (SUCCEEDED(hr))
	{
		m_registered = TRUE ;
	}
	return hr ;
}

HRESULT __stdcall CRotRegistrationTest::UnregisterFromRunningObjectTable()
{
	if (!m_registered)
	{
		return S_OK ;
	}
	m_registered = FALSE ;
	RevokeActiveObject(m_dwActiveCookie, NULL) ;
	m_dwActiveCookie = 0 ;

	IRunningObjectTable* prot = NULL ;
	HRESULT hr = GetRunningObjectTable(0, &prot) ;
	if (SUCCEEDED(hr))
	{
		hr = prot->Revoke(m_dwRotCookie) ;
		prot->Release() ;
	}
	m_dwRotCookie = 0 ;
	return hr ;
}
