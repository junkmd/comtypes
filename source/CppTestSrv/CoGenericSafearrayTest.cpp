/*
 * CoGenericSafearrayTest.cpp - Component for generic SAFEARRAY round-trip tests
 *
 * This component implements a vtable-only (non-dual) interface for testing
 * SAFEARRAY creation and copy operations with various element types.
 * It provides two test pathways:
 * 1. Vector creation: SafeArrayCreateVectorEx with fixed lbound=0
 * 2. Copy: SafeArrayCopy to return an independent copy of input SAFEARRAY
 */

#include <objbase.h>
#include "CoGenericSafearrayTest.h"
#include "Iface.h"
#include "CUnknown.h"
#include "Util.h"

static inline void trace(const char* msg)
    { Util::Trace("CoGenericSafearrayTest", msg, S_OK); }
static inline void trace(const char* msg, HRESULT hr)
    { Util::Trace("CoGenericSafearrayTest", msg, hr); }

// ========================================================================
// Helper Functions
// ========================================================================

// Create a 1D SAFEARRAY using SafeArrayCreateVectorEx with lbound=0.
// The array is zero-initialized by SafeArrayCreateVectorEx.
// pvExtra is NULL for most types; for VT_UNKNOWN/VT_DISPATCH it should be
// a pointer to the interface IID (but we don't use those in Create* methods).
template <typename T>
static HRESULT CreateVector(VARTYPE vartype, long count, SAFEARRAY** result, void* pvExtra = NULL)
{
    if (result == NULL)
        return E_POINTER;
    *result = NULL;

    if (count < 0)
        return E_INVALIDARG;

    SAFEARRAY* array = SafeArrayCreateVectorEx(vartype, 0, count, pvExtra);
    if (array == NULL)
        return E_OUTOFMEMORY;

    *result = array;
    return S_OK;
}

// Copy a SAFEARRAY using SafeArrayCopy.
// Returns a new SAFEARRAY that is an independent copy.
// The caller owns the input and is responsible for releasing it.
// The returned copy is a new SAFEARRAY with its own data; the caller owns it.
static HRESULT CopyArray(SAFEARRAY* input, SAFEARRAY** result)
{
    if (result == NULL)
        return E_POINTER;
    *result = NULL;

    if (input == NULL)
        return E_POINTER;

    SAFEARRAY* copy = NULL;
    HRESULT hr = SafeArrayCopy(input, &copy);
    if (FAILED(hr))
        return hr;

    *result = copy;
    return S_OK;
}

// ========================================================================
// CGenericSafearrayTest Implementation
// ========================================================================

CGenericSafearrayTest::CGenericSafearrayTest(IUnknown* pUnknownOuter)
    : CUnknown(pUnknownOuter)
{
}

CGenericSafearrayTest::~CGenericSafearrayTest()
{
    trace("Destroy self.");
}

HRESULT CGenericSafearrayTest::CreateInstance(
    IUnknown* pUnknownOuter, CUnknown** ppNewComponent)
{
    if (pUnknownOuter != NULL)
        return CLASS_E_NOAGGREGATION;

    *ppNewComponent = new CGenericSafearrayTest(pUnknownOuter);
    return S_OK;
}

HRESULT __stdcall CGenericSafearrayTest::NondelegatingQueryInterface(
    const IID& iid, void** ppv)
{
    if (iid == IID_IGenericSafearrayTest)
    {
        return FinishQI(static_cast<IGenericSafearrayTest*>(this), ppv);
    }
    return CUnknown::NondelegatingQueryInterface(iid, ppv);
}

// ------------------------------------------------------------------------
// Vector Creation Methods (SafeArrayCreateVectorEx, lbound=0)
// ------------------------------------------------------------------------

HRESULT __stdcall CGenericSafearrayTest::CreateHResultArray(long count, SAFEARRAY** result)
{
    trace("CreateHResultArray called");
    return CreateVector<HRESULT>(VT_HRESULT, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateInt32Array(long count, SAFEARRAY** result)
{
    trace("CreateInt32Array called");
    return CreateVector<LONG>(VT_I4, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateDoubleArray(long count, SAFEARRAY** result)
{
    trace("CreateDoubleArray called");
    return CreateVector<DOUBLE>(VT_R8, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateBstrArray(long count, SAFEARRAY** result)
{
    trace("CreateBstrArray called");
    return CreateVector<BSTR>(VT_BSTR, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateVariantArray(long count, SAFEARRAY** result)
{
    trace("CreateVariantArray called");
    return CreateVector<VARIANT>(VT_VARIANT, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateUnknownArray(long count, SAFEARRAY** result)
{
    trace("CreateUnknownArray called");
    // For VT_UNKNOWN, pvExtra should be a pointer to the IID of the interface.
    // We pass NULL here, which means the array can hold any IUnknown*.
    return CreateVector<IUnknown*>(VT_UNKNOWN, count, result, NULL);
}

HRESULT __stdcall CGenericSafearrayTest::CreateDispatchArray(long count, SAFEARRAY** result)
{
    trace("CreateDispatchArray called");
    // For VT_DISPATCH, pvExtra should be a pointer to the IID of the interface.
    // We pass NULL here, which means the array can hold any IDispatch*.
    return CreateVector<IDispatch*>(VT_DISPATCH, count, result, NULL);
}

HRESULT __stdcall CGenericSafearrayTest::CreateUint8Array(long count, SAFEARRAY** result)
{
    trace("CreateUint8Array called");
    return CreateVector<BYTE>(VT_UI1, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateVariantBoolArray(long count, SAFEARRAY** result)
{
    trace("CreateVariantBoolArray called");
    return CreateVector<VARIANT_BOOL>(VT_BOOL, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateDateArray(long count, SAFEARRAY** result)
{
    trace("CreateDateArray called");
    return CreateVector<DATE>(VT_DATE, count, result);
}

HRESULT __stdcall CGenericSafearrayTest::CreateCurrencyArray(long count, SAFEARRAY** result)
{
    trace("CreateCurrencyArray called");
    return CreateVector<CURRENCY>(VT_CY, count, result);
}

// ------------------------------------------------------------------------
// Copy Methods (SafeArrayCopy)
// ------------------------------------------------------------------------

HRESULT __stdcall CGenericSafearrayTest::CopyHResultArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyHResultArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyInt32Array(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyInt32Array called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyDoubleArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyDoubleArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyBstrArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyBstrArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyVariantArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyVariantArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyUnknownArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyUnknownArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyDispatchArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyDispatchArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyUint8Array(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyUint8Array called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyVariantBoolArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyVariantBoolArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyDateArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyDateArray called");
    return CopyArray(input, result);
}

HRESULT __stdcall CGenericSafearrayTest::CopyCurrencyArray(SAFEARRAY* input, SAFEARRAY** result)
{
    trace("CopyCurrencyArray called");
    return CopyArray(input, result);
}