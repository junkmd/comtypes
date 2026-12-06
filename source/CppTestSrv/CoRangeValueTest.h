/*
 * CoRangeValueTest.h - Component for the 2D range value tests
 *
 * This component reproduces the code path that the Excel test
 * (test_excel.py) exercises when it assigns a 2D tuple to
 * `Range.Value[()]`.  comtypes converts the 2D tuple into a 2D
 * SAFEARRAY(VARIANT) and passes it to the COM property setter.
 *
 * `CCoRangeValueTest` mirrors `Excel.Application`: its `Range` parameterized
 * property returns a `CCoRangeValueTestRange` object.  `CCoRangeValueTestRange`
 * mirrors `Excel.Range`: its `Value` parameterized property takes an optional
 * index and a VARIANT value, stores the VARIANT and returns it.
 */

#ifndef __CoRangeValueTest_h__
#define __CoRangeValueTest_h__

#include "Iface.h"
#include "CUnknown.h"

// Forward declarations for dispinterface IIDs (not in MIDL-generated header)
EXTERN_C const IID DIID_IDispRangeValueTestRange;
EXTERN_C const IID DIID_IDispRangeValueTest;

///////////////////////////////////////////////////////////
//
// Component for the Range-like object of the 2D range value tests
//
class CCoRangeValueTestRange : public CUnknown,
                               public IDualRangeValueTestRange
{
public:
	// Creation
	static HRESULT CreateInstance(IUnknown* pUnknownOuter,
	                              CUnknown** ppNewComponent);

	// Initialization.  Public so that CCoRangeValueTest::get_Range can load
	// the type information of the object it returns; the late-bind path
	// (`dynamic=True`) calls GetTypeInfo on the returned object.
	virtual HRESULT Init();

	// Constructor
	CCoRangeValueTestRange(IUnknown* pUnknownOuter);

	// Destructor
	~CCoRangeValueTestRange();

private:
	// Declare the delegating IUnknown.
	DECLARE_IUNKNOWN

	// IUnknown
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

	// Interface IDualRangeValueTestRange
	virtual HRESULT __stdcall get_Value(VARIANT index, VARIANT* result);
	virtual HRESULT __stdcall put_Value(VARIANT index, VARIANT value);

	// Pointer to type information.
	ITypeInfo* m_pITypeInfo;

	// The VARIANT stored by put_Value and returned by get_Value.
	VARIANT m_value;
};

///////////////////////////////////////////////////////////
//
// Component for the Application-like object of the 2D range value tests
//
class CCoRangeValueTest : public CUnknown,
                          public IDualRangeValueTest
{
public:
	// Creation
	static HRESULT CreateInstance(IUnknown* pUnknownOuter,
	                              CUnknown** ppNewComponent);

private:
	// Declare the delegating IUnknown.
	DECLARE_IUNKNOWN

	// IUnknown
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

	// Interface IDualRangeValueTest
	virtual HRESULT __stdcall get_Range(BSTR address, VARIANT address2,
	                                    IDualRangeValueTestRange** result);

	// Initialization
	virtual HRESULT Init();

	// Constructor
	CCoRangeValueTest(IUnknown* pUnknownOuter);

	// Destructor
	~CCoRangeValueTest();

	// Pointer to type information.
	ITypeInfo* m_pITypeInfo;
};

#endif
