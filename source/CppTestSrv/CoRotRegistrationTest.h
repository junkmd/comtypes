// CoRotRegistrationTest.h
// Test double for Running Object Table (ROT) registration.
//
// Each instance can register itself in the ROT under an item moniker
// ("!" + Name) and as the active object for its CLSID, the way a
// running application instance (e.g. AutoCAD) registers itself.
// Two instances of the same coclass therefore appear in the ROT as
// two distinguishable entries, while the active-object registration
// cannot tell them apart.
#include "CUnknown.h"
#include "Iface.h"

class CRotRegistrationTest : public CUnknown, public IRotRegistrationTest
{
public:
	static HRESULT CreateInstance(IUnknown* pUnknownOuter, CUnknown** ppNewComponent) ;

private:
	DECLARE_IUNKNOWN
	virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid, void** ppv) ;
	virtual void FinalRelease() ;

	// Interface IRotRegistrationTest
	virtual HRESULT __stdcall get_Name(BSTR* result) ;
	virtual HRESULT __stdcall put_Name(BSTR value) ;
	virtual HRESULT __stdcall RegisterInRunningObjectTable() ;
	virtual HRESULT __stdcall UnregisterFromRunningObjectTable() ;

	CRotRegistrationTest(IUnknown* pUnknownOuter) ;
	virtual ~CRotRegistrationTest() ;

	BSTR m_name ;
	DWORD m_dwRotCookie ;
	DWORD m_dwActiveCookie ;
	BOOL m_registered ;
} ;
