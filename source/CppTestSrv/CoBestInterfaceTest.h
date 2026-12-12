/*
 * CoBestInterfaceTest.h - Component for GetBestInterface typekind tests
 *
 * One implementation serves four coclasses.  They differ only in what
 * IProvideClassInfo::GetClassInfo returns: the coclass type info (the
 * documented behaviour), the derived default interface type info (what
 * e.g. Wscript.Shell does), the dispinterface type info, or an enum type
 * info (neither a coclass nor an interface).
 */

#ifndef __CoBestInterfaceTest_h__
#define __CoBestInterfaceTest_h__

#include <ocidl.h> // IProvideClassInfo

#include "Iface.h"
#include "CUnknown.h"

// Forward declaration for dispinterface IID (not in MIDL-generated header)
EXTERN_C const IID DIID_IDispBestInterfaceDerived;

///////////////////////////////////////////////////////////
//
// CBestInterfaceTest
//
class CBestInterfaceTest : public CUnknown,
                           public IDualBestInterfaceDerived,
                           public IBestInterfaceDerived,
                           public IProvideClassInfo
{
public:
	// Which type info GetClassInfo hands back.
	enum ClassInfoKind
	{
		ClassInfoCoclass,
		ClassInfoInterface,
		ClassInfoDispinterface,
		ClassInfoEnum
	} ;

	// Creation functions used by CFactory, one per coclass.
	static HRESULT CreateInstanceCoclass(IUnknown* pUnknownOuter,
	                                     CUnknown** ppNewComponent);
	static HRESULT CreateInstanceInterface(IUnknown* pUnknownOuter,
	                                       CUnknown** ppNewComponent);
	static HRESULT CreateInstanceDispinterface(IUnknown* pUnknownOuter,
	                                           CUnknown** ppNewComponent);
	static HRESULT CreateInstanceEnum(IUnknown* pUnknownOuter,
	                                  CUnknown** ppNewComponent);

private:
	static HRESULT CreateInstance(IUnknown* pUnknownOuter,
	                              CUnknown** ppNewComponent,
	                              ClassInfoKind kind, const CLSID& clsid);

	DECLARE_IUNKNOWN
	virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid,
	                                                      void** ppv);

	// IDispatch
	virtual HRESULT __stdcall GetTypeInfoCount(UINT* pCountTypeInfo);
	virtual HRESULT __stdcall GetTypeInfo(UINT iTypeInfo, LCID,
	                                      ITypeInfo** ppITypeInfo);
	virtual HRESULT __stdcall GetIDsOfNames(const IID& iid, OLECHAR** arrayNames,
	                                        UINT countNames, LCID,
	                                        DISPID* arrayDispIDs);
	virtual HRESULT __stdcall Invoke(DISPID dispidMember, const IID& iid, LCID,
	                                 WORD wFlags, DISPPARAMS* pDispParams,
	                                 VARIANT* pvarResult, EXCEPINFO* pExcepInfo,
	                                 UINT* pArgErr);

	// IProvideClassInfo
	virtual HRESULT __stdcall GetClassInfo(ITypeInfo** ppTI);

	// Interface IDualBestInterfaceBase
	virtual HRESULT __stdcall get_BaseValue(long* result);

	// Interface IDualBestInterfaceDerived
	virtual HRESULT __stdcall get_DerivedOnlyValue(long* result);

	// Initialization
	virtual HRESULT Init();

	// Constructor / Destructor
	CBestInterfaceTest(IUnknown* pUnknownOuter, ClassInfoKind kind,
	                   const CLSID& clsid);
	~CBestInterfaceTest();

	ClassInfoKind m_kind;
	CLSID m_clsid;

	// Type information of the derived interface, for IDispatch.
	ITypeInfo* m_pITypeInfo;
};

#endif
