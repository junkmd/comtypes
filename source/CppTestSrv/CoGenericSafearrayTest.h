/*
 * CoGenericSafearrayTest.h - Component for generic SAFEARRAY round-trip tests
 *
 * This component implements a vtable-only (non-dual) interface for testing
 * SAFEARRAY creation and copy operations with various element types.
 * It provides two test pathways:
 * 1. Vector creation: SafeArrayCreateVectorEx with fixed lbound=0
 * 2. Copy: SafeArrayCopy to return an independent copy of input SAFEARRAY
 */

#ifndef __CoGenericSafearrayTest_h__
#define __CoGenericSafearrayTest_h__

#include "Iface.h"
#include "CUnknown.h"

///////////////////////////////////////////////////////////
//
// Component for generic SAFEARRAY round-trip tests
//
class CGenericSafearrayTest : public CUnknown,
                              public IGenericSafearrayTest
{
public:
    static HRESULT CreateInstance(IUnknown* pUnknownOuter,
                                  CUnknown** ppNewComponent);

private:
    DECLARE_IUNKNOWN
    virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid, void** ppv);

    // Vector creation methods (SafeArrayCreateVectorEx, lbound=0)
    // Returns a new 1D SAFEARRAY of the specified length, zero-initialized.
    virtual HRESULT __stdcall CreateHResultArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateInt32Array(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateDoubleArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateBstrArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateVariantArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateUnknownArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateDispatchArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateUint8Array(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateVariantBoolArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateDateArray(long count, SAFEARRAY** result);
    virtual HRESULT __stdcall CreateCurrencyArray(long count, SAFEARRAY** result);

    // Copy methods (SafeArrayCopy)
    // Returns an independent copy of the input SAFEARRAY.
    // The caller owns the input and is responsible for releasing it.
    // The returned copy is a new SAFEARRAY with its own data; the caller owns it.
    virtual HRESULT __stdcall CopyHResultArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyInt32Array(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyDoubleArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyBstrArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyVariantArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyUnknownArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyDispatchArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyUint8Array(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyVariantBoolArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyDateArray(SAFEARRAY* input, SAFEARRAY** result);
    virtual HRESULT __stdcall CopyCurrencyArray(SAFEARRAY* input, SAFEARRAY** result);

    CGenericSafearrayTest(IUnknown* pUnknownOuter);
    ~CGenericSafearrayTest();
};

#endif