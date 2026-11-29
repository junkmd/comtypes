#include <objbase.h>
#include <string.h>
#include <iostream>
#include <sstream>

#include "Iface.h"
#include "Util.h"
#include "CUnknown.h"
#include "CFactory.h" // Needed for module handle
#include "CoInOutArgsTest.h"

// We need to put this declaration here because we explicitely expose a dispinterface
// in parallel to the dual interface but dispinterfaces don't appear in the
// MIDL-generated header file.
EXTERN_C const IID DIID_IDispInOutArgsTest;

static inline void trace(const char* msg)
	{ Util::Trace("CoInOutArgsTest", msg, S_OK) ;}
static inline void trace(const char* msg, HRESULT hr)
	{ Util::Trace("CoInOutArgsTest", msg, hr) ;}

///////////////////////////////////////////////////////////
//
// Interface IDualInOutArgsTest - Implementation
//

HRESULT __stdcall CInOutArgsTest::InOnly(LONG value, LONG* result)
{
	if (result == NULL)
	{
		return E_POINTER;
	}
	*result = value;
	return S_OK;
}

HRESULT __stdcall CInOutArgsTest::OutOnly(LONG* value, LONG* result)
{
	if (value == NULL || result == NULL)
	{
		return E_POINTER;
	}
	*value = 42;  // Set a known value for the [out] parameter
	*result = 0;  // Return success
	return S_OK;
}

HRESULT __stdcall CInOutArgsTest::InOut(LONG* value, LONG* result)
{
	if (value == NULL || result == NULL)
	{
		return E_POINTER;
	}
	LONG input = *value;
	*value = input + 10;  // Modify the [in, out] parameter
	*result = input;      // Return the original value
	return S_OK;
}

HRESULT __stdcall CInOutArgsTest::MixedInOut(LONG a, LONG* b, LONG c, LONG* d, LONG* e, LONG* result)
{
	if (b == NULL || d == NULL || e == NULL || result == NULL)
	{
		return E_POINTER;
	}
	*b = a + 1;      // [out] parameter
	*d = c + 1;      // [out] parameter
	LONG e_input = *e;
	*e = e_input + 100;  // [in, out] parameter
	*result = a + c + e_input;  // Return sum of inputs
	return S_OK;
}

HRESULT __stdcall CInOutArgsTest::MixedInOutBstr(BSTR a, BSTR* b, BSTR* c, LONG* result)
{
	if (b == NULL || c == NULL || result == NULL)
	{
		return E_POINTER;
	}
	
	// [out] parameter - return a copy of input
	if (a != NULL)
	{
		*b = SysAllocString(a);
		if (*b == NULL)
		{
			return E_OUTOFMEMORY;
		}
	}
	else
	{
		*b = SysAllocString(L"");
		if (*b == NULL)
		{
			return E_OUTOFMEMORY;
		}
	}
	
	// [in, out] parameter - modify and return
	if (*c != NULL)
	{
		BSTR newStr = SysAllocString(L"modified: ");
		if (newStr == NULL)
		{
			SysFreeString(*b);
			return E_OUTOFMEMORY;
		}
		BSTR combined = SysAllocStringLen(NULL, SysStringLen(newStr) + SysStringLen(*c));
		if (combined == NULL)
		{
			SysFreeString(*b);
			SysFreeString(newStr);
			return E_OUTOFMEMORY;
		}
		wcscpy(combined, newStr);
		wcscat(combined, *c);
		SysFreeString(*c);
		*c = combined;
		SysFreeString(newStr);
	}
	else
	{
		*c = SysAllocString(L"modified: (null)");
		if (*c == NULL)
		{
			SysFreeString(*b);
			return E_OUTOFMEMORY;
		}
	}
	
	*result = 0;
	return S_OK;
}

HRESULT __stdcall CInOutArgsTest::MultipleInOut(LONG a, LONG* b, LONG* c, LONG* d, LONG* result)
{
	if (b == NULL || c == NULL || d == NULL || result == NULL)
	{
		return E_POINTER;
	}
	LONG b_input = *b;
	LONG c_input = *c;
	*b = a + 1;           // [in, out] - modify
	*c = b_input + c_input;  // [in, out] - sum of both inputs
	*d = a * 2;           // [out] - double the first input
	*result = a + b_input + c_input;  // Return sum of all inputs
	return S_OK;
}

//
// Constructor
//
CInOutArgsTest::CInOutArgsTest(IUnknown* pUnknownOuter)
: CUnknown(pUnknownOuter), 
  m_pITypeInfo(NULL)
{
	// Empty
}

//
// Destructor
//
CInOutArgsTest::~CInOutArgsTest()
{
	if (m_pITypeInfo != NULL)
	{
		m_pITypeInfo->Release() ;
	}

	trace("Destroy self.") ;
}

//
// NondelegatingQueryInterface implementation
//
HRESULT __stdcall CInOutArgsTest::NondelegatingQueryInterface(const IID& iid,
                                                  void** ppv)
{ 	
	if (iid == IID_IDualInOutArgsTest)
	{
		return FinishQI(static_cast<IDualInOutArgsTest*>(this), ppv) ;
	}
	else 	if (iid == DIID_IDispInOutArgsTest)
	{
		trace("Queried for IDispInOutArgsTest.") ;
		return FinishQI(static_cast<IDispatch*>(this), ppv) ;
	}
	else 	if (iid == IID_IDispatch)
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
HRESULT CInOutArgsTest::Init()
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
		hr = pITypeLib->GetTypeInfoOfGuid(IID_IDualInOutArgsTest,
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
// Creation function used by CFactory
//
HRESULT CInOutArgsTest::CreateInstance(IUnknown* pUnknownOuter,
                           CUnknown** ppNewComponent ) 
{
	if (pUnknownOuter != NULL)
	{
		// Don't allow aggregation (just for the heck of it).
		return CLASS_E_NOAGGREGATION ;
	}

	*ppNewComponent = new CInOutArgsTest(pUnknownOuter) ;
	return S_OK ;
}

///////////////////////////////////////////////////////////
//
// IDispatch implementation
//
HRESULT __stdcall CInOutArgsTest::GetTypeInfoCount(UINT* pCountTypeInfo)
{
	trace("GetTypeInfoCount call succeeded.") ;
	*pCountTypeInfo = 1 ;
	return S_OK ;
}

HRESULT __stdcall CInOutArgsTest::GetTypeInfo(
	UINT iTypeInfo,
	LCID,          // This object does not support localization.
	ITypeInfo** ppITypeInfo)
{    
	*ppITypeInfo = NULL ;

	if(iTypeInfo != 0)
	{
		trace("GetTypeInfo call failed -- bad iTypeInfo index.") ;
		return DISP_E_BADINDEX ; 
	}

	trace("GetTypeInfo call succeeded.") ;

	// Call AddRef and return the pointer.
	m_pITypeInfo->AddRef() ; 
	*ppITypeInfo = m_pITypeInfo ;
	return S_OK ;
}

HRESULT __stdcall CInOutArgsTest::GetIDsOfNames(  
	const IID& iid,
	OLECHAR** arrayNames,
	UINT countNames,
	LCID,          // Localization is not supported.
	DISPID* arrayDispIDs)
{
	if (iid != IID_NULL)
	{
		trace("GetIDsOfNames call failed -- bad IID.") ;
		return DISP_E_UNKNOWNINTERFACE ;
	}

	trace("GetIDsOfNames call succeeded.") ;
	HRESULT hr = m_pITypeInfo->GetIDsOfNames(arrayNames,
	                                         countNames,
	                                         arrayDispIDs) ;
	return hr ;
}

HRESULT __stdcall CInOutArgsTest::Invoke(   
      DISPID dispidMember,
      const IID& iid,
      LCID,          // Localization is not supported.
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
		static_cast<IDispatch*>(this),
		dispidMember, wFlags, pDispParams,
		pvarResult, pExcepInfo, pArgErr) ; 
	return hr ;
}