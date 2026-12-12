/*
 * CoBestInterfaceTest.cpp - Component for GetBestInterface typekind tests
 *
 * See CoBestInterfaceTest.h.  The four coclasses share this implementation
 * and differ only in the type info GetClassInfo returns, fixing each
 * server variation in place so the client behaviour can be tested without
 * depending on a real server such as Wscript.Shell.
 */

#include <objbase.h>

#include "Iface.h"
#include "Util.h"
#include "CUnknown.h"
#include "CFactory.h" // Needed for module handle
#include "CoBestInterfaceTest.h"

// We need to put this declaration here because we explicitly expose a
// dispinterface in parallel to the dual interface, but dispinterfaces don't
// appear in the MIDL-generated header file.
EXTERN_C const IID DIID_IDispBestInterfaceDerived;

// The enum type info is not reachable through a MIDL-generated GUID
// constant, so spell its UUID from SERVER.IDL out here.
static const GUID GUID_EnumBestInterfaceTest =
	{0x4E9812FD, 0x4278, 0x4F6F,
	 {0x96, 0x63, 0x71, 0xFB, 0xFB, 0xA1, 0x23, 0x37}};

static inline void trace(const char* msg)
	{ Util::Trace("CoBestInterfaceTest", msg, S_OK) ;}
static inline void trace(const char* msg, HRESULT hr)
	{ Util::Trace("CoBestInterfaceTest", msg, hr) ;}

///////////////////////////////////////////////////////////
//
// Constructor / Destructor
//
CBestInterfaceTest::CBestInterfaceTest(IUnknown* pUnknownOuter,
                                       ClassInfoKind kind,
                                       const CLSID& clsid)
: CUnknown(pUnknownOuter),
  m_kind(kind),
  m_clsid(clsid),
  m_pITypeInfo(NULL)
{
	// Empty
}

CBestInterfaceTest::~CBestInterfaceTest()
{
	if (m_pITypeInfo != NULL)
	{
		m_pITypeInfo->Release() ;
	}

	trace("Destroy self.") ;
}

///////////////////////////////////////////////////////////
//
// Creation functions used by CFactory
//
HRESULT CBestInterfaceTest::CreateInstance(IUnknown* pUnknownOuter,
                                       CUnknown** ppNewComponent,
                                       CBestInterfaceTest::ClassInfoKind kind,
                                       const CLSID& clsid)
{
	if (pUnknownOuter != NULL)
	{
		// Don't allow aggregation (just for the heck of it).
		return CLASS_E_NOAGGREGATION ;
	}

	*ppNewComponent = new CBestInterfaceTest(pUnknownOuter, kind, clsid) ;
	return S_OK ;
}

HRESULT CBestInterfaceTest::CreateInstanceCoclass(IUnknown* pUnknownOuter,
                                                  CUnknown** ppNewComponent)
{
	return CreateInstance(pUnknownOuter, ppNewComponent,
	                               ClassInfoCoclass,
	                               CLSID_CoBestInterfaceCoclassTest) ;
}

HRESULT CBestInterfaceTest::CreateInstanceInterface(IUnknown* pUnknownOuter,
                                                    CUnknown** ppNewComponent)
{
	return CreateInstance(pUnknownOuter, ppNewComponent,
	                               ClassInfoInterface,
	                               CLSID_CoBestInterfaceInterfaceTest) ;
}

HRESULT CBestInterfaceTest::CreateInstanceDispinterface(
	IUnknown* pUnknownOuter, CUnknown** ppNewComponent)
{
	return CreateInstance(pUnknownOuter, ppNewComponent,
	                               ClassInfoDispinterface,
	                               CLSID_CoBestInterfaceDispTest) ;
}

HRESULT CBestInterfaceTest::CreateInstanceEnum(IUnknown* pUnknownOuter,
                                               CUnknown** ppNewComponent)
{
	return CreateInstance(pUnknownOuter, ppNewComponent,
	                               ClassInfoEnum,
	                               CLSID_CoBestInterfaceEnumTest) ;
}

//
// NondelegatingQueryInterface implementation
//
HRESULT __stdcall CBestInterfaceTest::NondelegatingQueryInterface(
	const IID& iid, void** ppv)
{
	if (iid == IID_IDualBestInterfaceDerived)
	{
		return FinishQI(static_cast<IDualBestInterfaceDerived*>(this), ppv) ;
	}
	else if (iid == IID_IDualBestInterfaceBase)
	{
		return FinishQI(static_cast<IDualBestInterfaceBase*>(this), ppv) ;
	}
	else if (iid == IID_IBestInterfaceDerived)
	{
		return FinishQI(static_cast<IBestInterfaceDerived*>(this), ppv) ;
	}
	else if (iid == IID_IBestInterfaceBase)
	{
		return FinishQI(static_cast<IBestInterfaceBase*>(this), ppv) ;
	}
	else if (iid == DIID_IDispBestInterfaceDerived)
	{
		trace("Queried for IDispBestInterfaceDerived.") ;
		return FinishQI(static_cast<IDispatch*>(this), ppv) ;
	}
	else if (iid == IID_IDispatch)
	{
		trace("Queried for IDispatch.") ;
		return FinishQI(static_cast<IDispatch*>(this), ppv) ;
	}
	else if (iid == IID_IProvideClassInfo)
	{
		trace("Queried for IProvideClassInfo.") ;
		return FinishQI(static_cast<IProvideClassInfo*>(this), ppv) ;
	}
	else
	{
		return CUnknown::NondelegatingQueryInterface(iid, ppv) ;
	}
}

//
// Load the type library and keep the derived interface type info
// for the IDispatch implementation.
//
HRESULT CBestInterfaceTest::Init()
{
	if (m_pITypeInfo == NULL)
	{
		ITypeLib* pITypeLib = NULL ;
		HRESULT hr = ::LoadRegTypeLib(LIBID_ComtypesCppTestSrvLib,
		                              1, 0, // Major/Minor version numbers
		                              0x00,
		                              &pITypeLib) ;
		if (FAILED(hr))
		{
			trace("LoadRegTypeLib Failed.", hr) ;
			return hr ;
		}

		hr = pITypeLib->GetTypeInfoOfGuid(IID_IDualBestInterfaceDerived,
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

//
// IProvideClassInfo implementation
//
// This is the variation under test: depending on the coclass, return the
// type info of the coclass itself, of the derived default interface, of
// the dispinterface, or of an enum.
//
HRESULT __stdcall CBestInterfaceTest::GetClassInfo(ITypeInfo** ppTI)
{
	if (ppTI == NULL)
	{
		return E_POINTER ;
	}
	*ppTI = NULL ;

	GUID guid ;
	switch (m_kind)
	{
	case ClassInfoCoclass:
		guid = m_clsid ;
		break ;
	case ClassInfoInterface:
		guid = IID_IBestInterfaceDerived ;
		break ;
	case ClassInfoDispinterface:
		guid = DIID_IDispBestInterfaceDerived ;
		break ;
	case ClassInfoEnum:
	default:
		guid = GUID_EnumBestInterfaceTest ;
		break ;
	}

	ITypeLib* pITypeLib = NULL ;
	HRESULT hr = ::LoadRegTypeLib(LIBID_ComtypesCppTestSrvLib,
	                              1, 0, // Major/Minor version numbers
	                              0x00,
	                              &pITypeLib) ;
	if (FAILED(hr))
	{
		trace("LoadRegTypeLib Failed.", hr) ;
		return hr ;
	}

	hr = pITypeLib->GetTypeInfoOfGuid(guid, ppTI) ;
	pITypeLib->Release() ;
	if (FAILED(hr))
	{
		trace("GetTypeInfoOfGuid failed.", hr) ;
	}
	return hr ;
}

//
// IDispatch Implementation
//
HRESULT __stdcall CBestInterfaceTest::GetTypeInfoCount(UINT* pCountTypeInfo)
{
	trace("GetTypeInfoCount call succeeded.") ;
	*pCountTypeInfo = 1 ;
	return S_OK ;
}

HRESULT __stdcall CBestInterfaceTest::GetTypeInfo(UINT iTypeInfo, LCID,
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

HRESULT __stdcall CBestInterfaceTest::GetIDsOfNames(const IID& iid,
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
	return m_pITypeInfo->GetIDsOfNames(arrayNames, countNames, arrayDispIDs) ;
}

HRESULT __stdcall CBestInterfaceTest::Invoke(DISPID dispidMember,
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
	return m_pITypeInfo->Invoke(
		static_cast<IDualBestInterfaceDerived*>(this),
		dispidMember, wFlags, pDispParams,
		pvarResult, pExcepInfo, pArgErr) ;
}

//
// Interface IDualBestInterfaceBase - Implementation
//
HRESULT __stdcall CBestInterfaceTest::get_BaseValue(long* result)
{
	trace("get_BaseValue called") ;
	if (result == NULL)
	{
		return E_POINTER ;
	}
	*result = 1 ;
	return S_OK ;
}

//
// Interface IDualBestInterfaceDerived - Implementation
//
HRESULT __stdcall CBestInterfaceTest::get_DerivedOnlyValue(long* result)
{
	trace("get_DerivedOnlyValue called") ;
	if (result == NULL)
	{
		return E_POINTER ;
	}
	*result = 2 ;
	return S_OK ;
}
