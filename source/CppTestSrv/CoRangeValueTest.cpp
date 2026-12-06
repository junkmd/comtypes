/*
 * CoRangeValueTest.cpp - Component for the 2D range value tests
 *
 * The native logic is intentionally trivial: `Value` stores the VARIANT that
 * was assigned and returns it unchanged.  This mirrors the Excel test, which
 * assigns a 2D tuple to `Range.Value[()]` and reads it back, so the round
 * trip verifies that comtypes builds the 2D SAFEARRAY(VARIANT) correctly.
 */

#include <objbase.h>

#include "Iface.h"
#include "Util.h"
#include "CUnknown.h"
#include "CFactory.h" // Needed for module handle
#include "CoRangeValueTest.h"

// We need to put these declarations here because we explicitly expose
// dispinterfaces in parallel to the dual interfaces, but dispinterfaces don't
// appear in the MIDL-generated header file.
EXTERN_C const IID DIID_IDispRangeValueTestRange;
EXTERN_C const IID DIID_IDispRangeValueTest;

static inline void trace(const char* msg)
	{ Util::Trace("CoRangeValueTest", msg, S_OK) ;}
static inline void trace(const char* msg, HRESULT hr)
	{ Util::Trace("CoRangeValueTest", msg, hr) ;}

///////////////////////////////////////////////////////////
//
// CCoRangeValueTestRange - Implementation
//

CCoRangeValueTestRange::CCoRangeValueTestRange(IUnknown* pUnknownOuter)
: CUnknown(pUnknownOuter),
  m_pITypeInfo(NULL)
{
	VariantInit(&m_value) ;
}

CCoRangeValueTestRange::~CCoRangeValueTestRange()
{
	VariantClear(&m_value) ;

	if (m_pITypeInfo != NULL)
	{
		m_pITypeInfo->Release() ;
	}

	trace("Destroy self.") ;
}

HRESULT CCoRangeValueTestRange::CreateInstance(IUnknown* pUnknownOuter,
                                               CUnknown** ppNewComponent)
{
	if (pUnknownOuter != NULL)
	{
		// Don't allow aggregation (just for the heck of it).
		return CLASS_E_NOAGGREGATION ;
	}

	*ppNewComponent = new CCoRangeValueTestRange(pUnknownOuter) ;
	return S_OK ;
}

//
// NondelegatingQueryInterface implementation
//
HRESULT __stdcall CCoRangeValueTestRange::NondelegatingQueryInterface(
	const IID& iid, void** ppv)
{
	if (iid == IID_IDualRangeValueTestRange)
	{
		return FinishQI(static_cast<IDualRangeValueTestRange*>(this), ppv) ;
	}
	else if (iid == DIID_IDispRangeValueTestRange)
	{
		trace("Queried for IDispRangeValueTestRange.") ;
		return FinishQI(static_cast<IDispatch*>(this), ppv) ;
	}
	else if (iid == IID_IDispatch)
	{
		trace("Queried for IDispatch.") ;
		return FinishQI(static_cast<IDispatch*>(this), ppv) ;
	}
	else
	{
		return CUnknown::NondelegatingQueryInterface(iid, ppv) ;
	}
}

//
// Load and register the type library.
//
HRESULT CCoRangeValueTestRange::Init()
{
	HRESULT hr ;

	// Load TypeInfo on demand if we haven't already loaded it.
	if (m_pITypeInfo == NULL)
	{
		ITypeLib* pITypeLib = NULL ;
		hr = ::LoadRegTypeLib(LIBID_ComtypesCppTestSrvLib,
		                      1, 0, // Major/Minor version numbers
		                      0x00,
		                      &pITypeLib) ;
		if (FAILED(hr))
		{
			trace("LoadRegTypeLib Failed.", hr) ;
			return hr ;
		}

		// Get type information for the interface of the object.
		hr = pITypeLib->GetTypeInfoOfGuid(IID_IDualRangeValueTestRange,
		                                  &m_pITypeInfo) ;
		pITypeLib->Release() ;
		if (FAILED(hr))
		{
			trace("GetTypeInfoOfGuid failed.", hr) ;
			return hr ;
		}
	}
	return S_OK ;
}

///////////////////////////////////////////////////////////
//
// IDispatch Implementation
//
HRESULT __stdcall CCoRangeValueTestRange::GetTypeInfoCount(UINT* pCountTypeInfo)
{
	trace("GetTypeInfoCount call succeeded.") ;
	*pCountTypeInfo = 1 ;
	return S_OK ;
}

HRESULT __stdcall CCoRangeValueTestRange::GetTypeInfo(UINT iTypeInfo, LCID,
                                                      ITypeInfo** ppITypeInfo)
{
	*ppITypeInfo = NULL ;

	if (iTypeInfo != 0)
	{
		trace("GetTypeInfo call failed -- bad iTypeInfo index.") ;
		return DISP_E_BADINDEX ;
	}

	trace("GetTypeInfo call succeeded.") ;
	m_pITypeInfo->AddRef() ;
	*ppITypeInfo = m_pITypeInfo ;
	return S_OK ;
}

HRESULT __stdcall CCoRangeValueTestRange::GetIDsOfNames(const IID& iid,
                                                        OLECHAR** arrayNames,
                                                        UINT countNames, LCID,
                                                        DISPID* arrayDispIDs)
{
	if (iid != IID_NULL)
	{
		trace("GetIDsOfNames call failed -- bad IID.") ;
		return DISP_E_UNKNOWNINTERFACE ;
	}

	trace("GetIDsOfNames call succeeded.") ;
	HRESULT hr = m_pITypeInfo->GetIDsOfNames(arrayNames, countNames, arrayDispIDs) ;
	return hr ;
}

HRESULT __stdcall CCoRangeValueTestRange::Invoke(DISPID dispidMember,
                                                 const IID& iid, LCID,
                                                 WORD wFlags,
                                                 DISPPARAMS* pDispParams,
                                                 VARIANT* pvarResult,
                                                 EXCEPINFO* pExcepInfo,
                                                 UINT* pArgErr)
{
	if (iid != IID_NULL)
	{
		trace("Invoke call failed -- bad IID.") ;
		return DISP_E_UNKNOWNINTERFACE ;
	}

	::SetErrorInfo(0, NULL) ;
	trace("Invoke call succeeded.") ;
	HRESULT hr = m_pITypeInfo->Invoke(
		static_cast<IDualRangeValueTestRange*>(this),
		dispidMember, wFlags, pDispParams,
		pvarResult, pExcepInfo, pArgErr) ;
	return hr ;
}

///////////////////////////////////////////////////////////
//
// Interface IDualRangeValueTestRange - Implementation
//

// Return the VARIANT stored by put_Value.  The index is ignored: the test
// double stores the whole value, so the empty-tuple and all-slice spellings
// both round-trip the same VARIANT.
HRESULT __stdcall CCoRangeValueTestRange::get_Value(VARIANT index, VARIANT* result)
{
	trace("get_Value called") ;
	if (result == NULL)
	{
		return E_POINTER ;
	}

	return VariantCopy(result, &m_value) ;
}

// Store the supplied VARIANT.  The value is the LAST parameter (matching
// Excel's signature and MIDL requirements).  comtypes' bound_named_property
// and lazybind.NamedProperty both pass the value as the last argument for
// the empty-tuple and all-slice spellings.
//
// Excel converts 1D arrays to 2D arrays with a single row.  This test double
// mimics that behavior so that 1D array assignments round-trip correctly.
HRESULT __stdcall CCoRangeValueTestRange::put_Value(VARIANT index, VARIANT value)
{
	trace("put_Value called") ;

	VariantClear(&m_value) ;

	// If the value is a 1D SAFEARRAY, convert it to 2D with 1 row (like Excel does)
	if ((value.vt & VT_ARRAY) && !(value.vt & VT_BYREF))
	{
		SAFEARRAY* psa = value.parray;
		if (psa && SafeArrayGetDim(psa) == 1)
		{
			// Get the 1D array bounds
			LONG lbound, ubound;
			SafeArrayGetLBound(psa, 1, &lbound);
			SafeArrayGetUBound(psa, 1, &ubound);
			LONG count = ubound - lbound + 1;

			// Create a 2D SAFEARRAY with 1 row and 'count' columns
			SAFEARRAYBOUND bounds[2] = {{1, 0}, {static_cast<ULONG>(count), 0}};
			SAFEARRAY* psa2d = SafeArrayCreateEx(value.vt & ~VT_ARRAY, 2, bounds, NULL);
			if (psa2d)
			{
				// Copy data from 1D to 2D (row 0, columns 0..count-1)
				void* pvSrc = NULL;
				void* pvDst = NULL;
				HRESULT hr = SafeArrayAccessData(psa, &pvSrc);
				if (SUCCEEDED(hr))
				{
					hr = SafeArrayAccessData(psa2d, &pvDst);
					if (SUCCEEDED(hr))
					{
						// Element size
						UINT cbElement = SafeArrayGetElemsize(psa);
						memcpy(pvDst, pvSrc, count * cbElement);
						SafeArrayUnaccessData(psa2d);
					}
					SafeArrayUnaccessData(psa);
				}

				if (SUCCEEDED(hr))
				{
					VARIANT v2d;
					VariantInit(&v2d);
					v2d.vt = value.vt;
					v2d.parray = psa2d;
					VariantCopy(&m_value, &v2d);
					return S_OK;
				}
				SafeArrayDestroy(psa2d);
			}
		}
	}

	return VariantCopy(&m_value, &value) ;
}

///////////////////////////////////////////////////////////
//
// CCoRangeValueTest - Implementation
//

CCoRangeValueTest::CCoRangeValueTest(IUnknown* pUnknownOuter)
: CUnknown(pUnknownOuter),
  m_pITypeInfo(NULL)
{
	// Empty
}

CCoRangeValueTest::~CCoRangeValueTest()
{
	if (m_pITypeInfo != NULL)
	{
		m_pITypeInfo->Release() ;
	}

	trace("Destroy self.") ;
}

HRESULT CCoRangeValueTest::CreateInstance(IUnknown* pUnknownOuter,
                                          CUnknown** ppNewComponent)
{
	if (pUnknownOuter != NULL)
	{
		// Don't allow aggregation (just for the heck of it).
		return CLASS_E_NOAGGREGATION ;
	}

	*ppNewComponent = new CCoRangeValueTest(pUnknownOuter) ;
	return S_OK ;
}

//
// NondelegatingQueryInterface implementation
//
HRESULT __stdcall CCoRangeValueTest::NondelegatingQueryInterface(
	const IID& iid, void** ppv)
{
	if (iid == IID_IDualRangeValueTest)
	{
		return FinishQI(static_cast<IDualRangeValueTest*>(this), ppv) ;
	}
	else if (iid == DIID_IDispRangeValueTest)
	{
		trace("Queried for IDispRangeValueTest.") ;
		return FinishQI(static_cast<IDispatch*>(this), ppv) ;
	}
	else if (iid == IID_IDispatch)
	{
		trace("Queried for IDispatch.") ;
		return FinishQI(static_cast<IDispatch*>(this), ppv) ;
	}
	else
	{
		return CUnknown::NondelegatingQueryInterface(iid, ppv) ;
	}
}

//
// Load and register the type library.
//
HRESULT CCoRangeValueTest::Init()
{
	HRESULT hr ;

	// Load TypeInfo on demand if we haven't already loaded it.
	if (m_pITypeInfo == NULL)
	{
		ITypeLib* pITypeLib = NULL ;
		hr = ::LoadRegTypeLib(LIBID_ComtypesCppTestSrvLib,
		                      1, 0, // Major/Minor version numbers
		                      0x00,
		                      &pITypeLib) ;
		if (FAILED(hr))
		{
			trace("LoadRegTypeLib Failed.", hr) ;
			return hr ;
		}

		// Get type information for the interface of the object.
		hr = pITypeLib->GetTypeInfoOfGuid(IID_IDualRangeValueTest,
		                                  &m_pITypeInfo) ;
		pITypeLib->Release() ;
		if (FAILED(hr))
		{
			trace("GetTypeInfoOfGuid failed.", hr) ;
			return hr ;
		}
	}
	return S_OK ;
}

///////////////////////////////////////////////////////////
//
// IDispatch Implementation
//
HRESULT __stdcall CCoRangeValueTest::GetTypeInfoCount(UINT* pCountTypeInfo)
{
	trace("GetTypeInfoCount call succeeded.") ;
	*pCountTypeInfo = 1 ;
	return S_OK ;
}

HRESULT __stdcall CCoRangeValueTest::GetTypeInfo(UINT iTypeInfo, LCID,
                                                 ITypeInfo** ppITypeInfo)
{
	*ppITypeInfo = NULL ;

	if (iTypeInfo != 0)
	{
		trace("GetTypeInfo call failed -- bad iTypeInfo index.") ;
		return DISP_E_BADINDEX ;
	}

	trace("GetTypeInfo call succeeded.") ;
	m_pITypeInfo->AddRef() ;
	*ppITypeInfo = m_pITypeInfo ;
	return S_OK ;
}

HRESULT __stdcall CCoRangeValueTest::GetIDsOfNames(const IID& iid,
                                                   OLECHAR** arrayNames,
                                                   UINT countNames, LCID,
                                                   DISPID* arrayDispIDs)
{
	if (iid != IID_NULL)
	{
		trace("GetIDsOfNames call failed -- bad IID.") ;
		return DISP_E_UNKNOWNINTERFACE ;
	}

	trace("GetIDsOfNames call succeeded.") ;
	HRESULT hr = m_pITypeInfo->GetIDsOfNames(arrayNames, countNames, arrayDispIDs) ;
	return hr ;
}

HRESULT __stdcall CCoRangeValueTest::Invoke(DISPID dispidMember, const IID& iid,
                                            LCID, WORD wFlags,
                                            DISPPARAMS* pDispParams,
                                            VARIANT* pvarResult,
                                            EXCEPINFO* pExcepInfo, UINT* pArgErr)
{
	if (iid != IID_NULL)
	{
		trace("Invoke call failed -- bad IID.") ;
		return DISP_E_UNKNOWNINTERFACE ;
	}

	::SetErrorInfo(0, NULL) ;
	trace("Invoke call succeeded.") ;
	HRESULT hr = m_pITypeInfo->Invoke(
		static_cast<IDualRangeValueTest*>(this),
		dispidMember, wFlags, pDispParams,
		pvarResult, pExcepInfo, pArgErr) ;
	return hr ;
}

///////////////////////////////////////////////////////////
//
// Interface IDualRangeValueTest - Implementation
//

// Return a new Range-like object.  The address arguments are ignored: the
// test double always returns a fresh object that stores the value assigned
// through its `Value` property.
HRESULT __stdcall CCoRangeValueTest::get_Range(BSTR address, VARIANT address2,
                                               IDualRangeValueTestRange** result)
{
	trace("get_Range called") ;
	if (result == NULL)
	{
		return E_POINTER ;
	}
	*result = NULL ;

	CCoRangeValueTestRange* pResult = new CCoRangeValueTestRange(NULL) ;
	if (pResult == NULL)
	{
		return E_OUTOFMEMORY ;
	}

	// Load the type information of the returned object so that the late-bind
	// path (`dynamic=True`) can call GetTypeInfo on it.
	HRESULT hr = pResult->Init() ;
	if (FAILED(hr))
	{
		pResult->NondelegatingRelease() ;
		return hr ;
	}

	*result = static_cast<IDualRangeValueTestRange*>(pResult) ;
	return S_OK ;
}
