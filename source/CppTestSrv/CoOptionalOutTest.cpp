// CoOptionalOutTest.cpp
// QueryItem mirrors the shape reported in issue #210: one required [out]
// interface pointer and two [out, optional] interface pointers whose type
// library entries carry an integer default value. A NULL optional pointer
// means the caller does not want that output; a non-NULL pointer receives
// this object.
#include <objbase.h>
#include "CoOptionalOutTest.h"


HRESULT COptionalOutTest::CreateInstance(IUnknown* pUnknownOuter,
                                        CUnknown** ppNewComponent)
{
	if (pUnknownOuter != NULL)
	{
		return CLASS_E_NOAGGREGATION ;
	}
	*ppNewComponent = new COptionalOutTest(pUnknownOuter) ;
	return S_OK ;
}

HRESULT __stdcall COptionalOutTest::NondelegatingQueryInterface(const IID& iid,
                                                               void** ppv)
{
	if (iid == IID_IOptionalOutTest)
	{
		return FinishQI(static_cast<IOptionalOutTest*>(this), ppv) ;
	}
	return CUnknown::NondelegatingQueryInterface(iid, ppv) ;
}

HRESULT __stdcall COptionalOutTest::QueryItem(LONG index, IUnknown** item,
                                              IUnknown** placedElements,
                                              IUnknown** unplacedElements)
{
	(void)index ;
	if (item == NULL)
	{
		return E_POINTER ;
	}
	*item = NULL ;
	if (placedElements != NULL)
	{
		*placedElements = NULL ;
	}
	if (unplacedElements != NULL)
	{
		*unplacedElements = NULL ;
	}
	HRESULT hr = QueryInterface(IID_IUnknown, reinterpret_cast<void**>(item)) ;
	if (FAILED(hr))
	{
		return hr ;
	}
	if (placedElements != NULL)
	{
		hr = QueryInterface(IID_IUnknown,
		                    reinterpret_cast<void**>(placedElements)) ;
		if (FAILED(hr))
		{
			return hr ;
		}
	}
	if (unplacedElements != NULL)
	{
		hr = QueryInterface(IID_IUnknown,
		                    reinterpret_cast<void**>(unplacedElements)) ;
		if (FAILED(hr))
		{
			return hr ;
		}
	}
	return S_OK ;
}

HRESULT __stdcall COptionalOutTest::GetBstr(BSTR* value)
{
	if (value == NULL)
	{
		return S_OK ;
	}
	*value = SysAllocString(L"spam") ;
	return *value == NULL ? E_OUTOFMEMORY : S_OK ;
}
