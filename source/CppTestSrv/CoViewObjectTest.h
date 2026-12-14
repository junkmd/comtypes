// CoViewObjectTest.h
// Test double for OLE view objects (IViewObject and IViewObject2).
//
// IViewObjectEx is deliberately not implemented yet: it is declared
// [local] in ocidl.idl, has no registered proxy/stub, and therefore
// cannot be reached from this out-of-process server.  Covering it
// needs an in-process component, which is a separate step.
//
// The double replaces the HTMLDocument (MSHTML) object the view-object
// tests used before: it returns fixed, asymmetric values so that field
// order, argument order and vtable slot mistakes are detectable, and it
// keeps the advise setting and the freeze state between calls.
//
// Contract of the double (not a claim about real view objects):
// - Only DVASPECT_CONTENT is supported.  Other aspects return
//   DV_E_DVASPECT and a lindex other than -1 returns DV_E_LINDEX.
// - Draw returns E_NOTIMPL: this server is out-of-process, so an HDC
//   passed across the process boundary does not denote the client's
//   drawing surface.  Real drawing stays covered by the InkEdit test.
// - GetColorSet returns a two-entry palette allocated with
//   CoTaskMemAlloc; the caller owns it and frees it with
//   CoTaskMemFree (the Python wrapper copies and frees it).
// - The double also implements IAdviseSink with no-op callbacks, so
//   an instance can stand in for an advise sink in SetAdvise tests:
//   marshaling the sink argument queries for IID_IAdviseSink.
// - A non-NULL DVTARGETDEVICE is accepted and ignored, apart from a
//   minimal tdSize check, so tests can pass one once the client-side
//   structure definition matches the native layout.
// - NULL out pointers return E_POINTER; a non-NULL pvAspect returns
//   E_INVALIDARG.
// - Freezing twice returns VIEW_S_ALREADYFROZEN with the same cookie;
//   unfreezing with a wrong cookie, or when not frozen, returns
//   OLE_E_NOCONNECTION.
#ifndef __CoViewObjectTest_h__
#define __CoViewObjectTest_h__

#include <oleidl.h>

#include "CUnknown.h"
#include "Iface.h"

class CViewObjectTest : public CUnknown,
                        public IViewObjectTest,
                        public IViewObject2,
                        public IAdviseSink
{
public:
	static HRESULT CreateInstance(IUnknown* pUnknownOuter,
	                              CUnknown** ppNewComponent) ;

private:
	DECLARE_IUNKNOWN
	virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid,
	                                                      void** ppv) ;

	// Interface IViewObjectTest
	virtual HRESULT __stdcall get_Value(long* result) ;

	// Interface IViewObject
	virtual HRESULT __stdcall Draw(DWORD dwDrawAspect, LONG lindex,
	                               void* pvAspect, DVTARGETDEVICE* ptd,
	                               HDC hdcTargetDev, HDC hdcDraw,
	                               LPCRECTL lprcBounds, LPCRECTL lprcWBounds,
	                               BOOL (__stdcall* pfnContinue)(ULONG_PTR),
	                               ULONG_PTR dwContinue) ;
	virtual HRESULT __stdcall GetColorSet(DWORD dwDrawAspect, LONG lindex,
	                                      void* pvAspect,
	                                      DVTARGETDEVICE* ptd,
	                                      HDC hicTargetDev,
	                                      LOGPALETTE** ppColorSet) ;
	virtual HRESULT __stdcall Freeze(DWORD dwDrawAspect, LONG lindex,
	                                 void* pvAspect, DWORD* pdwFreeze) ;
	virtual HRESULT __stdcall Unfreeze(DWORD dwFreeze) ;
	virtual HRESULT __stdcall SetAdvise(DWORD dwAspect, DWORD advf,
	                                    IAdviseSink* pAdvSink) ;
	virtual HRESULT __stdcall GetAdvise(DWORD* pdwAspect, DWORD* pAdvf,
	                                    IAdviseSink** ppAdvSink) ;

	// Interface IViewObject2
	virtual HRESULT __stdcall GetExtent(DWORD dwDrawAspect, LONG lindex,
	                                    DVTARGETDEVICE* ptd,
	                                    LPSIZEL lpsizel) ;

	// Interface IAdviseSink (no-op callbacks)
	virtual void __stdcall OnDataChange(FORMATETC* pFormatetc,
	                                    STGMEDIUM* pStgmed) ;
	virtual void __stdcall OnViewChange(DWORD dwAspect, LONG lindex) ;
	virtual void __stdcall OnRename(IMoniker* pmk) ;
	virtual void __stdcall OnSave() ;
	virtual void __stdcall OnClose() ;

	CViewObjectTest(IUnknown* pUnknownOuter) ;
	virtual ~CViewObjectTest() ;

	DWORD m_adviseAspect ;
	DWORD m_advf ;
	// The retained advise sink, or NULL.  SetAdvise AddRefs the new sink
	// before releasing the old one, and the destructor releases it.
	IAdviseSink* m_pAdvSink ;
	BOOL m_frozen ;
} ;

#endif
