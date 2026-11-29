// COM component for testing in/out parameter combinations.
#include "CUnknown.h"
#include "Iface.h"

class CInOutArgsTest : public CUnknown, public IDualInOutArgsTest
{
public:
	static HRESULT CreateInstance(IUnknown* pUnknownOuter, CUnknown** ppNewComponent);

private:
	DECLARE_IUNKNOWN
	virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid, void** ppv);

	// IDispatch methods
	virtual HRESULT __stdcall GetTypeInfoCount(UINT* pCountTypeInfo);
	virtual HRESULT __stdcall GetTypeInfo(UINT iTypeInfo, LCID, ITypeInfo** ppITypeInfo);
	virtual HRESULT __stdcall GetIDsOfNames(const IID& iid, OLECHAR** arrayNames, UINT countNames, LCID, DISPID* arrayDispIDs);
	virtual HRESULT __stdcall Invoke(DISPID dispidMember, const IID& iid, LCID, WORD wFlags, DISPPARAMS* pDispParams, VARIANT* pvarResult, EXCEPINFO* pExcepInfo, UINT* pArgErr);

	// Interface IDualInOutArgsTest
	virtual HRESULT __stdcall InOnly(LONG value, LONG* result);
	virtual HRESULT __stdcall OutOnly(LONG* value, LONG* result);
	virtual HRESULT __stdcall InOut(LONG* value, LONG* result);
	virtual HRESULT __stdcall MixedInOut(LONG a, LONG* b, LONG c, LONG* d, LONG* e, LONG* result);
	virtual HRESULT __stdcall MixedInOutBstr(BSTR a, BSTR* b, BSTR* c, LONG* result);
	virtual HRESULT __stdcall MultipleInOut(LONG a, LONG* b, LONG* c, LONG* d, LONG* result);

	// Initialization
	virtual HRESULT Init();

	// Constructor
	CInOutArgsTest(IUnknown* pUnknownOuter);

	// Destructor
	~CInOutArgsTest();

	// Pointer to type information.
	ITypeInfo* m_pITypeInfo;
};