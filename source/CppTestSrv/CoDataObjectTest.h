// CoDataObjectTest.h
// Test double for OLE data transfer (IDataObject).
//
// Holds one text value and offers it as CF_UNICODETEXT and CF_TEXT
// in a TYMED_HGLOBAL medium, enumerates those formats, and manages
// advisory connections through the system IDataAdviseHolder.
// Built-in objects such as InkEdit do not implement EnumFormatEtc
// (E_NOTIMPL) or GetData for these formats (DV_E_FORMATETC), so
// the client-side definitions need this double to be exercised.
#include "CUnknown.h"
#include "Iface.h"

class CDataObjectTest : public CUnknown, public IDataObjectTest, public IDataObject
{
public:
	static HRESULT CreateInstance(IUnknown* pUnknownOuter, CUnknown** ppNewComponent) ;

private:
	DECLARE_IUNKNOWN
	virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid, void** ppv) ;
	virtual void FinalRelease() ;

	// Interface IDataObjectTest
	virtual HRESULT __stdcall put_Text(BSTR value) ;
	virtual HRESULT __stdcall get_Text(BSTR* result) ;

	// Interface IDataObject
	virtual HRESULT __stdcall GetData(FORMATETC* pformatetcIn, STGMEDIUM* pmedium) ;
	virtual HRESULT __stdcall GetDataHere(FORMATETC* pformatetc, STGMEDIUM* pmedium) ;
	virtual HRESULT __stdcall QueryGetData(FORMATETC* pformatetc) ;
	virtual HRESULT __stdcall GetCanonicalFormatEtc(FORMATETC* pformatectIn,
	                                                FORMATETC* pformatetcOut) ;
	virtual HRESULT __stdcall SetData(FORMATETC* pformatetc, STGMEDIUM* pmedium,
	                                  BOOL fRelease) ;
	virtual HRESULT __stdcall EnumFormatEtc(DWORD dwDirection,
	                                        IEnumFORMATETC** ppenumFormatEtc) ;
	virtual HRESULT __stdcall DAdvise(FORMATETC* pformatetc, DWORD advf,
	                                  IAdviseSink* pAdvSink, DWORD* pdwConnection) ;
	virtual HRESULT __stdcall DUnadvise(DWORD dwConnection) ;
	virtual HRESULT __stdcall EnumDAdvise(IEnumSTATDATA** ppenumAdvise) ;

	HRESULT EnsureAdviseHolder() ;

	CDataObjectTest(IUnknown* pUnknownOuter) ;
	virtual ~CDataObjectTest() ;

	BSTR m_text ;
	IDataAdviseHolder* m_pAdviseHolder ;
} ;
