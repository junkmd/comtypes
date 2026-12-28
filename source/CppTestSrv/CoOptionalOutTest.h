// CoOptionalOutTest.h
// Test double for [out, optional] interface-pointer parameters that carry
// an integer default value in the type library (issue #210 shape).
#include "CUnknown.h"
#include "Iface.h"

class COptionalOutTest : public CUnknown, public IOptionalOutTest
{
public:
	static HRESULT CreateInstance(IUnknown* pUnknownOuter, CUnknown** ppNewComponent) ;

private:
	DECLARE_IUNKNOWN
	virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid, void** ppv) ;

	// Interface IOptionalOutTest
	virtual HRESULT __stdcall QueryItem(LONG index, IUnknown** item,
	                                    IUnknown** placedElements,
	                                    IUnknown** unplacedElements) ;
	virtual HRESULT __stdcall GetBstr(BSTR* value) ;

	COptionalOutTest(IUnknown* pUnknownOuter) : CUnknown(pUnknownOuter) {} ;
} ;
