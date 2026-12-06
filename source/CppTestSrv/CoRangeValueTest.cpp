/*
 * CoRangeValueTest.cpp - Component for the 2D range value tests
 *
 * This test double mimics Excel's behavior: a worksheet with a shared 2D grid
 * where Range objects reference sub-ranges of the grid. Setting Value on a
 * Range updates the corresponding cells in the shared grid. Getting Value
 * returns the 2D array for that range.
 */

#include <objbase.h>
#include <cwctype>
#include <algorithm>

#include "Iface.h"
#include "Util.h"
#include "CUnknown.h"
#include "CFactory.h" // Needed for module handle
#include "CoRangeValueTest.h"

static inline void trace(const char* msg)
	{ Util::Trace("CoRangeValueTest", msg, S_OK) ;}
static inline void trace(const char* msg, HRESULT hr)
	{ Util::Trace("CoRangeValueTest", msg, hr) ;}

///////////////////////////////////////////////////////////
//
// WorksheetData implementation
//

bool WorksheetData::ParseAddress(BSTR address, long& startRow, long& startCol, long& endRow, long& endCol)
{
    if (!address)
        return false;

    // Convert BSTR to std::wstring
    std::wstring addr(address, SysStringLen(address));

    // Find the colon separator for range addresses like "A1:C3"
    size_t colonPos = addr.find(L':');
    std::wstring startAddr, endAddr;

    if (colonPos != std::wstring::npos)
    {
        startAddr = addr.substr(0, colonPos);
        endAddr = addr.substr(colonPos + 1);
    }
    else
    {
        // Single cell like "A1"
        startAddr = addr;
        endAddr = addr;
    }

    auto parseCell = [](const std::wstring& cell, long& row, long& col) -> bool
    {
        if (cell.empty())
            return false;

        // Parse column letters (A, B, ..., Z, AA, AB, ...)
        size_t i = 0;
        col = 0;
        while (i < cell.size() && std::iswalpha(cell[i]))
        {
            col = col * 26 + (std::towupper(cell[i]) - L'A' + 1);
            i++;
        }
        if (col == 0)
            return false;
        col--; // Convert to 0-based

        // Parse row number
        if (i >= cell.size())
            return false;
        std::wstring rowStr = cell.substr(i);
        try
        {
            row = std::stol(rowStr) - 1; // Convert to 0-based
        }
        catch (...)
        {
            return false;
        }
        return true;
    };

    if (!parseCell(startAddr, startRow, startCol))
        return false;
    if (!parseCell(endAddr, endRow, endCol))
        return false;

    // Ensure start <= end
    if (startRow > endRow) std::swap(startRow, endRow);
    if (startCol > endCol) std::swap(startCol, endCol);

    return true;
}

HRESULT WorksheetData::SetRange(long startRow, long startCol, long endRow, long endCol, VARIANT value)
{
    // Check bounds
    if (startRow < 0 || startCol < 0 || endRow >= m_rows || endCol >= m_cols)
        return E_INVALIDARG;

    long rowCount = endRow - startRow + 1;
    long colCount = endCol - startCol + 1;

    // If value is a SAFEARRAY, copy its elements
    if ((value.vt & VT_ARRAY) && !(value.vt & VT_BYREF))
    {
        SAFEARRAY* psa = value.parray;
        if (!psa)
            return E_INVALIDARG;

        int dims = SafeArrayGetDim(psa);
        if (dims != 2)
            return E_INVALIDARG;

        // Get array bounds
        // SAFEARRAY is column-major: dimension 1 = rows, dimension 2 = columns
        // But data is stored in column-major order: element (r,c) at index c*rows + r
        LONG lbound1, ubound1, lbound2, ubound2;
        SafeArrayGetLBound(psa, 1, &lbound1);
        SafeArrayGetUBound(psa, 1, &ubound1);
        SafeArrayGetLBound(psa, 2, &lbound2);
        SafeArrayGetUBound(psa, 2, &ubound2);

        long srcRows = ubound1 - lbound1 + 1;
        long srcCols = ubound2 - lbound2 + 1;

        // Access array data
        void* pvData = NULL;
        HRESULT hr = SafeArrayAccessData(psa, &pvData);
        if (FAILED(hr))
            return hr;

        // Excel leaves the target cells empty when comtypes sends a 2D tuple
        // as a SAFEARRAY whose elements contain nested SAFEARRAY VARIANTs.
        // A correctly marshaled 2D array instead contains the individual cell
        // values in its elements and follows the normal copy path below.
        VARIANT* pSrcVariant = static_cast<VARIANT*>(pvData);
        bool hasNestedArray = false;
        for (long r = 0; r < srcRows && !hasNestedArray; r++)
        {
            for (long c = 0; c < srcCols; c++)
            {
                size_t srcIdx = static_cast<size_t>((c + lbound2) * srcRows + (r + lbound1));
                if (pSrcVariant[srcIdx].vt & VT_ARRAY)
                {
                    hasNestedArray = true;
                    break;
                }
            }
        }

        if (hasNestedArray)
        {
            for (long r = startRow; r <= endRow; r++)
            {
                for (long c = startCol; c <= endCol; c++)
                {
                    size_t dstIdx = Index(r, c);
                    VariantClear(&m_grid[dstIdx].value);
                    VariantInit(&m_grid[dstIdx].value);
                }
            }
            SafeArrayUnaccessData(psa);
            return S_OK;
        }

        // Element size
        UINT cbElement = SafeArrayGetElemsize(psa);

        // Copy data to grid
        // SAFEARRAY is column-major: element at (r, c) is at index c * srcRows + r
        for (long r = 0; r < rowCount && r < srcRows; r++)
        {
            for (long c = 0; c < colCount && c < srcCols; c++)
            {
                // Column-major index: c * srcRows + r
                size_t srcIdx = static_cast<size_t>((c + lbound2) * srcRows + (r + lbound1));
                size_t dstIdx = Index(startRow + r, startCol + c);

                // Copy the VARIANT
                VariantClear(&m_grid[dstIdx].value);
                VariantCopy(&m_grid[dstIdx].value, &pSrcVariant[srcIdx]);
            }
        }

        SafeArrayUnaccessData(psa);
        return S_OK;
    }
    else
    {
        // Single value - fill all cells with the same value
        for (long r = startRow; r <= endRow; r++)
        {
            for (long c = startCol; c <= endCol; c++)
            {
                size_t dstIdx = Index(r, c);
                VariantClear(&m_grid[dstIdx].value);
                VariantCopy(&m_grid[dstIdx].value, &value);
            }
        }
        return S_OK;
    }
}

HRESULT WorksheetData::GetRange(long startRow, long startCol, long endRow, long endCol, VARIANT* result)
{
    if (!result)
        return E_POINTER;

    // Check bounds
    if (startRow < 0 || startCol < 0 || endRow >= m_rows || endCol >= m_cols)
        return E_INVALIDARG;

    long rowCount = endRow - startRow + 1;
    long colCount = endCol - startCol + 1;

    // Create a 2D SAFEARRAY of VARIANTs
    SAFEARRAYBOUND bounds[2] = {{static_cast<ULONG>(rowCount), 0}, {static_cast<ULONG>(colCount), 0}};
    SAFEARRAY* psa = SafeArrayCreateEx(VT_VARIANT, 2, bounds, NULL);
    if (!psa)
        return E_OUTOFMEMORY;

    // Access array data
    void* pvData = NULL;
    HRESULT hr = SafeArrayAccessData(psa, &pvData);
    if (FAILED(hr))
    {
        SafeArrayDestroy(psa);
        return hr;
    }

    // Copy data from grid to array
    // SAFEARRAY is column-major: element at (r, c) is at index c * rowCount + r
    VARIANT* pDstVariant = static_cast<VARIANT*>(pvData);
    for (long r = 0; r < rowCount; r++)
    {
        for (long c = 0; c < colCount; c++)
        {
            size_t srcIdx = Index(startRow + r, startCol + c);
            // Column-major index: c * rowCount + r
            size_t dstIdx = static_cast<size_t>(c * rowCount + r);
            VariantInit(&pDstVariant[dstIdx]);
            VariantCopy(&pDstVariant[dstIdx], &m_grid[srcIdx].value);
        }
    }

    SafeArrayUnaccessData(psa);

    // Return the SAFEARRAY in a VARIANT
    VariantInit(result);
    result->vt = VT_ARRAY | VT_VARIANT;
    result->parray = psa;

    return S_OK;
}

///////////////////////////////////////////////////////////
//
// CCoRangeValueTestRange implementation
//

CCoRangeValueTestRange::CCoRangeValueTestRange(IUnknown* pUnknownOuter, WorksheetData* pWorksheet,
                                               long startRow, long startCol, long endRow, long endCol)
: CUnknown(pUnknownOuter),
  m_pITypeInfo(NULL),
  m_pWorksheet(pWorksheet),
  m_startRow(startRow), m_startCol(startCol), m_endRow(endRow), m_endCol(endCol)
{
}

CCoRangeValueTestRange::~CCoRangeValueTestRange()
{
    if (m_pITypeInfo != NULL)
    {
        m_pITypeInfo->Release();
    }

    trace("Destroy self.");
}

HRESULT CCoRangeValueTestRange::CreateInstance(IUnknown* pUnknownOuter,
                                               CUnknown** ppNewComponent)
{
    if (pUnknownOuter != NULL)
    {
        // Don't allow aggregation (just for the heck of it).
        return CLASS_E_NOAGGREGATION;
    }

    // This should not be called directly - use CCoRangeValueTest::get_Range instead
    *ppNewComponent = new CCoRangeValueTestRange(pUnknownOuter, NULL, 0, 0, 0, 0);
    return S_OK;
}

HRESULT __stdcall CCoRangeValueTestRange::NondelegatingQueryInterface(
    const IID& iid, void** ppv)
{
    if (iid == IID_IDualRangeValueTestRange)
    {
        return FinishQI(static_cast<IDualRangeValueTestRange*>(this), ppv);
    }
    else if (iid == DIID_IDispRangeValueTestRange)
    {
        trace("Queried for IDispRangeValueTestRange.");
        return FinishQI(static_cast<IDispatch*>(this), ppv);
    }
    else if (iid == IID_IDispatch)
    {
        trace("Queried for IDispatch.");
        return FinishQI(static_cast<IDispatch*>(this), ppv);
    }
    else
    {
        return CUnknown::NondelegatingQueryInterface(iid, ppv);
    }
}

HRESULT CCoRangeValueTestRange::Init()
{
    HRESULT hr;

    // Load TypeInfo on demand if we haven't already loaded it.
    if (m_pITypeInfo == NULL)
    {
        ITypeLib* pITypeLib = NULL;
        hr = ::LoadRegTypeLib(LIBID_ComtypesCppTestSrvLib,
                              1, 0, // Major/Minor version numbers
                              0x00,
                              &pITypeLib);
        if (FAILED(hr))
        {
            trace("LoadRegTypeLib Failed.", hr);
            return hr;
        }

        // Get type information for the interface of the object.
        hr = pITypeLib->GetTypeInfoOfGuid(IID_IDualRangeValueTestRange,
                                          &m_pITypeInfo);
        pITypeLib->Release();
        if (FAILED(hr))
        {
            trace("GetTypeInfoOfGuid failed.", hr);
            return hr;
        }
    }
    return S_OK;
}

///////////////////////////////////////////////////////////
//
// IDispatch Implementation
//

HRESULT __stdcall CCoRangeValueTestRange::GetTypeInfoCount(UINT* pCountTypeInfo)
{
    trace("GetTypeInfoCount call succeeded.");
    *pCountTypeInfo = 1;
    return S_OK;
}

HRESULT __stdcall CCoRangeValueTestRange::GetTypeInfo(UINT iTypeInfo, LCID,
                                                      ITypeInfo** ppITypeInfo)
{
    *ppITypeInfo = NULL;

    if (iTypeInfo != 0)
    {
        trace("GetTypeInfo call failed -- bad iTypeInfo index.");
        return DISP_E_BADINDEX;
    }

    trace("GetTypeInfo call succeeded.");
    m_pITypeInfo->AddRef();
    *ppITypeInfo = m_pITypeInfo;
    return S_OK;
}

HRESULT __stdcall CCoRangeValueTestRange::GetIDsOfNames(const IID& iid,
                                                        OLECHAR** arrayNames,
                                                        UINT countNames, LCID,
                                                        DISPID* arrayDispIDs)
{
    if (iid != IID_NULL)
    {
        trace("GetIDsOfNames call failed -- bad IID.");
        return DISP_E_UNKNOWNINTERFACE;
    }

    trace("GetIDsOfNames call succeeded.");
    HRESULT hr = m_pITypeInfo->GetIDsOfNames(arrayNames, countNames, arrayDispIDs);
    return hr;
}

HRESULT __stdcall CCoRangeValueTestRange::Invoke(DISPID dispidMember,
                                                 const IID& iid, LCID,
                                                 WORD wFlags,
                                                 DISPPARAMS* pDispParams,
                                                 VARIANT* pvarResult,
                                                 EXCEPINFO* pExcepInfo,
                                                 UINT* pArgErr)
{
    if (iid != IID_NULL)
    {
        trace("Invoke call failed -- bad IID.");
        return DISP_E_UNKNOWNINTERFACE;
    }

    ::SetErrorInfo(0, NULL);
    trace("Invoke call succeeded.");
    HRESULT hr = m_pITypeInfo->Invoke(
        static_cast<IDualRangeValueTestRange*>(this),
        dispidMember, wFlags, pDispParams,
        pvarResult, pExcepInfo, pArgErr);
    return hr;
}

///////////////////////////////////////////////////////////
//
// Interface IDualRangeValueTestRange - Implementation
//

HRESULT __stdcall CCoRangeValueTestRange::get_Value(VARIANT index, VARIANT* result)
{
    trace("get_Value called");
    if (result == NULL)
    {
        return E_POINTER;
    }

    if (!m_pWorksheet)
    {
        return E_UNEXPECTED;
    }

    // The index parameter is ignored - we return the range this object represents
    return m_pWorksheet->GetRange(m_startRow, m_startCol, m_endRow, m_endCol, result);
}

HRESULT __stdcall CCoRangeValueTestRange::put_Value(VARIANT index, VARIANT value)
{
    trace("put_Value called");

    if (!m_pWorksheet)
    {
        return E_UNEXPECTED;
    }

    // The index parameter is ignored - we set the range this object represents
    // Excel converts 1D arrays to 2D arrays with a single row. This test double
    // mimics that behavior so that 1D array assignments round-trip correctly.
    if ((value.vt & VT_ARRAY) && !(value.vt & VT_BYREF))
    {
        SAFEARRAY* psa = value.parray;
        if (psa && SafeArrayGetDim(psa) == 1)
        {
            // Get the 1D array bounds
            LONG lbound, ubound;
            SafeArrayGetLBound(psa, 1, &lbound);
            SafeArrayGetUBound(psa, 1, &ubound);
            LONG count = ubound - lbound + 1;

            // Create a 2D SAFEARRAY with 1 row and 'count' columns
            SAFEARRAYBOUND bounds[2] = {{1, 0}, {static_cast<ULONG>(count), 0}};
            SAFEARRAY* psa2d = SafeArrayCreateEx(value.vt & ~VT_ARRAY, 2, bounds, NULL);
            if (psa2d)
            {
                // Copy data from 1D to 2D (row 0, columns 0..count-1)
                void* pvSrc = NULL;
                void* pvDst = NULL;
                HRESULT hr = SafeArrayAccessData(psa, &pvSrc);
                if (SUCCEEDED(hr))
                {
                    hr = SafeArrayAccessData(psa2d, &pvDst);
                    if (SUCCEEDED(hr))
                    {
                        // Element size
                        UINT cbElement = SafeArrayGetElemsize(psa);
                        memcpy(pvDst, pvSrc, count * cbElement);
                        SafeArrayUnaccessData(psa2d);
                    }
                    SafeArrayUnaccessData(psa);
                }

                if (SUCCEEDED(hr))
                {
                    VARIANT v2d;
                    VariantInit(&v2d);
                    v2d.vt = value.vt;
                    v2d.parray = psa2d;
                    hr = m_pWorksheet->SetRange(m_startRow, m_startCol, m_endRow, m_endCol, v2d);
                    return hr;
                }
                SafeArrayDestroy(psa2d);
            }
        }
    }

    return m_pWorksheet->SetRange(m_startRow, m_startCol, m_endRow, m_endCol, value);
}

///////////////////////////////////////////////////////////
//
// CCoRangeValueTest implementation
//

CCoRangeValueTest::CCoRangeValueTest(IUnknown* pUnknownOuter)
: CUnknown(pUnknownOuter),
  m_pITypeInfo(NULL)
{
    // Empty
}

CCoRangeValueTest::~CCoRangeValueTest()
{
    if (m_pITypeInfo != NULL)
    {
        m_pITypeInfo->Release();
    }

    trace("Destroy self.");
}

HRESULT CCoRangeValueTest::CreateInstance(IUnknown* pUnknownOuter,
                                          CUnknown** ppNewComponent)
{
    if (pUnknownOuter != NULL)
    {
        // Don't allow aggregation (just for the heck of it).
        return CLASS_E_NOAGGREGATION;
    }

    *ppNewComponent = new CCoRangeValueTest(pUnknownOuter);
    return S_OK;
}

HRESULT __stdcall CCoRangeValueTest::NondelegatingQueryInterface(
    const IID& iid, void** ppv)
{
    if (iid == IID_IDualRangeValueTest)
    {
        return FinishQI(static_cast<IDualRangeValueTest*>(this), ppv);
    }
    else if (iid == DIID_IDispRangeValueTest)
    {
        trace("Queried for IDispRangeValueTest.");
        return FinishQI(static_cast<IDispatch*>(this), ppv);
    }
    else if (iid == IID_IDispatch)
    {
        trace("Queried for IDispatch.");
        return FinishQI(static_cast<IDispatch*>(this), ppv);
    }
    else
    {
        return CUnknown::NondelegatingQueryInterface(iid, ppv);
    }
}

HRESULT CCoRangeValueTest::Init()
{
    HRESULT hr;

    // Load TypeInfo on demand if we haven't already loaded it.
    if (m_pITypeInfo == NULL)
    {
        ITypeLib* pITypeLib = NULL;
        hr = ::LoadRegTypeLib(LIBID_ComtypesCppTestSrvLib,
                              1, 0, // Major/Minor version numbers
                              0x00,
                              &pITypeLib);
        if (FAILED(hr))
        {
            trace("LoadRegTypeLib Failed.", hr);
            return hr;
        }

        // Get type information for the interface of the object.
        hr = pITypeLib->GetTypeInfoOfGuid(IID_IDualRangeValueTest,
                                          &m_pITypeInfo);
        pITypeLib->Release();
        if (FAILED(hr))
        {
            trace("GetTypeInfoOfGuid failed.", hr);
            return hr;
        }
    }
    return S_OK;
}

///////////////////////////////////////////////////////////
//
// IDispatch Implementation
//

HRESULT __stdcall CCoRangeValueTest::GetTypeInfoCount(UINT* pCountTypeInfo)
{
    trace("GetTypeInfoCount call succeeded.");
    *pCountTypeInfo = 1;
    return S_OK;
}

HRESULT __stdcall CCoRangeValueTest::GetTypeInfo(UINT iTypeInfo, LCID,
                                                 ITypeInfo** ppITypeInfo)
{
    *ppITypeInfo = NULL;

    if (iTypeInfo != 0)
    {
        trace("GetTypeInfo call failed -- bad iTypeInfo index.");
        return DISP_E_BADINDEX;
    }

    trace("GetTypeInfo call succeeded.");
    m_pITypeInfo->AddRef();
    *ppITypeInfo = m_pITypeInfo;
    return S_OK;
}

HRESULT __stdcall CCoRangeValueTest::GetIDsOfNames(const IID& iid,
                                                   OLECHAR** arrayNames,
                                                   UINT countNames, LCID,
                                                   DISPID* arrayDispIDs)
{
    if (iid != IID_NULL)
    {
        trace("GetIDsOfNames call failed -- bad IID.");
        return DISP_E_UNKNOWNINTERFACE;
    }

    trace("GetIDsOfNames call succeeded.");
    HRESULT hr = m_pITypeInfo->GetIDsOfNames(arrayNames, countNames, arrayDispIDs);
    return hr;
}

HRESULT __stdcall CCoRangeValueTest::Invoke(DISPID dispidMember, const IID& iid,
                                            LCID, WORD wFlags,
                                            DISPPARAMS* pDispParams,
                                            VARIANT* pvarResult,
                                            EXCEPINFO* pExcepInfo, UINT* pArgErr)
{
    if (iid != IID_NULL)
    {
        trace("Invoke call failed -- bad IID.");
        return DISP_E_UNKNOWNINTERFACE;
    }

    ::SetErrorInfo(0, NULL);
    trace("Invoke call succeeded.");
    HRESULT hr = m_pITypeInfo->Invoke(
        static_cast<IDualRangeValueTest*>(this),
        dispidMember, wFlags, pDispParams,
        pvarResult, pExcepInfo, pArgErr);
    return hr;
}

///////////////////////////////////////////////////////////
//
// Interface IDualRangeValueTest - Implementation
//

HRESULT __stdcall CCoRangeValueTest::get_Range(BSTR address, VARIANT address2,
                                               IDualRangeValueTestRange** result)
{
    trace("get_Range called");
    if (result == NULL)
    {
        return E_POINTER;
    }
    *result = NULL;

    long startRow, startCol, endRow, endCol;
    if (!WorksheetData::ParseAddress(address, startRow, startCol, endRow, endCol))
    {
        return E_INVALIDARG;
    }

    CCoRangeValueTestRange* pResult = new CCoRangeValueTestRange(NULL, &m_worksheet,
                                                                 startRow, startCol, endRow, endCol);
    if (pResult == NULL)
    {
        return E_OUTOFMEMORY;
    }

    // Load the type information of the returned object so that the late-bind
    // path (`dynamic=True`) can call GetTypeInfo on it.
    HRESULT hr = pResult->Init();
    if (FAILED(hr))
    {
        pResult->NondelegatingRelease();
        return hr;
    }

    *result = static_cast<IDualRangeValueTestRange*>(pResult);
    return S_OK;
}
