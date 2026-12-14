// CoViewObjectTest.h
// Test double for OLE view objects (IViewObject for now).
//
// Contract of the double (not a claim about real view objects):
// - Only DVASPECT_CONTENT is supported.  Other aspects return
//   DV_E_DVASPECT and a lindex other than -1 returns DV_E_LINDEX.
// - Draw returns E_NOTIMPL: this server is out-of-process, so an HDC
//   passed across the process boundary does not denote the client's
//   drawing surface.  Real drawing stays covered by the InkEdit test.
// - GetColorSet returns a two-entry palette allocated with
//   CoTaskMemAlloc; the caller owns it and frees it with CoTaskMemFree.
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
                        public IViewObject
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
