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
 *
 * Unlike the previous version, this test double now has a shared worksheet
 * grid (like Excel) where Range objects reference sub-ranges of the grid.
 * Setting Value on a Range updates the corresponding cells in the shared grid.
 * Getting Value returns the 2D array for that range.
 */

#ifndef __CoRangeValueTest_h__
#define __CoRangeValueTest_h__

#include "Iface.h"
#include "CUnknown.h"
#include <vector>
#include <string>

// Forward declarations for dispinterface IIDs (not in MIDL-generated header)
EXTERN_C const IID DIID_IDispRangeValueTestRange;
EXTERN_C const IID DIID_IDispRangeValueTest;

// A simple variant wrapper for storing in the grid
struct GridVariant
{
    VARIANT value;
    GridVariant() { VariantInit(&value); }
    ~GridVariant() { VariantClear(&value); }
    GridVariant(const GridVariant& other) { VariantInit(&value); VariantCopy(&value, &other.value); }
    GridVariant& operator=(const GridVariant& other) { VariantClear(&value); VariantCopy(&value, &other.value); return *this; }
};

// Shared worksheet data - stores a 2D grid of VARIANTs
class WorksheetData
{
public:
    WorksheetData() : m_rows(100), m_cols(100)  // Default 100x100 grid
    {
        m_grid.resize(m_rows * m_cols);
    }

    // Parse address like "A1:C3" or "A1" into row/col ranges (0-based)
    static bool ParseAddress(BSTR address, long& startRow, long& startCol, long& endRow, long& endCol);

    // Set a sub-range in the grid
    HRESULT SetRange(long startRow, long startCol, long endRow, long endCol, VARIANT value);

    // Get a sub-range from the grid as a 2D SAFEARRAY
    HRESULT GetRange(long startRow, long startCol, long endRow, long endCol, VARIANT* result);

private:
    std::vector<GridVariant> m_grid;
    long m_rows;
    long m_cols;

    size_t Index(long row, long col) const { return static_cast<size_t>(row * m_cols + col); }
};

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

    // Constructor - takes worksheet and range coordinates
    CCoRangeValueTestRange(IUnknown* pUnknownOuter, WorksheetData* pWorksheet,
                           long startRow, long startCol, long endRow, long endCol);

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

    // Reference to shared worksheet data and range coordinates
    WorksheetData* m_pWorksheet;
    long m_startRow, m_startCol, m_endRow, m_endCol;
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

    // Shared worksheet data
    WorksheetData m_worksheet;
};

#endif