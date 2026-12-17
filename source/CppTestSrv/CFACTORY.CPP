/*
	This code is based on example code to the book:
		Inside COM
		by Dale E. Rogerson
		Microsoft Press 1997
		ISBN 1-57231-349-8
*/

///////////////////////////////////////////////////////////
//
// CFactory
//   - Base class for reusing a single class factory for
//     all components in a DLL
//
#include <objbase.h>
#include <ocidl.h>
#include <oleauto.h>
#include <wchar.h>

#include "Registry.h"
#include "CFactory.h"

///////////////////////////////////////////////////////////
//
// Static variables
//
LONG CFactory::s_cServerLocks = 0 ;    // Count of locks

HMODULE CFactory::s_hModule = NULL ;   // DLL module handle

DWORD CFactory::s_dwThreadID = 0 ;

///////////////////////////////////////////////////////////
//
// CFactory implementation
//

CFactory::CFactory(const CFactoryData* pFactoryData)
: m_cRef(1)
{
	m_pFactoryData = pFactoryData ;
}

//
// IUnknown implementation
//
HRESULT __stdcall CFactory::QueryInterface(REFIID iid, void** ppv)
{ 	
	IUnknown* pI ;
	if ((iid == IID_IUnknown) || (iid == IID_IClassFactory))
	{
		pI = static_cast<IClassFactory*>(this) ;
	}
	else if ((iid == IID_IClassFactory2) && m_pFactoryData->m_bLicensed)
	{
		pI = static_cast<IClassFactory2*>(this) ;
	}
	else
	{
	   *ppv = NULL;
		return E_NOINTERFACE;
	}
	pI->AddRef() ;
	*ppv = pI ;
	return S_OK;
}

ULONG __stdcall CFactory::AddRef() 
{ 
	return ::InterlockedIncrement(&m_cRef) ; 
}

ULONG __stdcall CFactory::Release() 
{
	if (::InterlockedDecrement(&m_cRef) == 0) 
	{
		delete this; 
		return 0 ;
	}   
	return m_cRef;
}

//
// IClassFactory implementation
//

HRESULT __stdcall CFactory::CreateInstance(IUnknown* pUnknownOuter,
                                           const IID& iid,
                                           void** ppv)
{
	if (m_pFactoryData->m_bLicensed)
	{
		return CLASS_E_NOTLICENSED ;
	}
	return CreateInstanceInternal(pUnknownOuter, iid, ppv) ;
}

HRESULT CFactory::CreateInstanceInternal(IUnknown* pUnknownOuter,
                                         const IID& iid,
                                         void** ppv)
{

	// Aggregate only if the requested IID is IID_IUnknown.
	if ((pUnknownOuter != NULL) && (iid != IID_IUnknown))
	{
		return CLASS_E_NOAGGREGATION ;
	}

	// Create the component.
	CUnknown* pNewComponent ;
	HRESULT hr = m_pFactoryData->CreateInstance(pUnknownOuter,
	                                            &pNewComponent) ;
	if (FAILED(hr))
	{
		return hr ;
	}

	// Initialize the component.
	hr = pNewComponent->Init();
	if (FAILED(hr))
	{
		// Initialization failed.  Release the component.
		pNewComponent->NondelegatingRelease() ;
		return hr ;
	}
	
	// Get the requested interface.
	hr = pNewComponent->NondelegatingQueryInterface(iid, ppv) ;

	// Release the reference held by the class factory.
	pNewComponent->NondelegatingRelease() ;
	return hr ;   
}

// GetLicInfo
HRESULT __stdcall CFactory::GetLicInfo(LICINFO* pLicInfo)
{
	if (pLicInfo == NULL)
	{
		return E_POINTER ;
	}
	pLicInfo->cbLicInfo = sizeof(LICINFO) ;
	pLicInfo->fRuntimeKeyAvail = TRUE ;
	pLicInfo->fLicVerified = TRUE ;
	return S_OK ;
}

// RequestLicKey
HRESULT __stdcall CFactory::RequestLicKey(DWORD dwReserved, BSTR* pBstrKey)
{
	if (dwReserved != 0)
	{
		return E_INVALIDARG ;
	}
	if (pBstrKey == NULL)
	{
		return E_POINTER ;
	}
	*pBstrKey = ::SysAllocString(L"comtypes-license-key") ;
	if (*pBstrKey == NULL)
	{
		return E_OUTOFMEMORY ;
	}
	return S_OK ;
}

// CreateInstanceLic
HRESULT __stdcall CFactory::CreateInstanceLic(IUnknown* pUnkOuter,
                                              IUnknown* pUnkReserved,
                                              REFIID riid,
                                              BSTR bstrKey,
                                              void** ppv)
{
	if (pUnkReserved != NULL)
	{
		return E_INVALIDARG ;
	}
	if ((bstrKey == NULL) ||
	    (::wcscmp(bstrKey, L"comtypes-license-key") != 0))
	{
		return CLASS_E_NOTLICENSED ;
	}
	return CreateInstanceInternal(pUnkOuter, riid, ppv) ;
}

// LockServer
HRESULT __stdcall CFactory::LockServer(BOOL bLock) 
{
	if (bLock) 
	{
		::InterlockedIncrement(&s_cServerLocks) ; 
	}
	else
	{
		::InterlockedDecrement(&s_cServerLocks) ;
	}
	// If this is an out-of-proc server, check to see
	// whether we should shut down.
	CloseExe() ;  //@local

	return S_OK ;
}


///////////////////////////////////////////////////////////
//
// GetClassObject
//   - Create a class factory based on a CLSID.
//
HRESULT CFactory::GetClassObject(const CLSID& clsid, 
                                 const IID& iid, 
                                 void** ppv)
{
	if ((iid != IID_IUnknown) && (iid != IID_IClassFactory) &&
	    (iid != IID_IClassFactory2))
	{
		return E_NOINTERFACE ;
	}

	// Traverse the array of data looking for this class ID.
	for (int i = 0; i < g_cFactoryDataEntries; i++)
	{
		const CFactoryData* pData = &g_FactoryDataArray[i] ;
		if (pData->IsClassID(clsid))
		{

			// Found the ClassID in the array of components we can
			// create. So create a class factory for this component.
			// Pass the CFactoryData structure to the class factory
			// so that it knows what kind of components to create.
			CFactory* pFactory = new CFactory(pData) ;
			if (pFactory == NULL)
			{
				return E_OUTOFMEMORY ;
			}
			HRESULT hr = pFactory->QueryInterface(iid, ppv) ;
			pFactory->Release() ;
			return hr ;
		}
	}
	return CLASS_E_CLASSNOTAVAILABLE ;
}

//
// Determine if the component can be unloaded.
//
HRESULT CFactory::CanUnloadNow()
{
	if (CUnknown::ActiveComponents() || IsLocked())
	{
		return S_FALSE ;
	}
	else
	{
		return S_OK ;
	}
}

//
// Register all components.
//
HRESULT CFactory::RegisterAll()
{
	for(int i = 0 ; i < g_cFactoryDataEntries ; i++)
	{
		RegisterServer(s_hModule,
		               *(g_FactoryDataArray[i].m_pCLSID),
		               g_FactoryDataArray[i].m_RegistryName,
		               g_FactoryDataArray[i].m_szVerIndProgID, 
		               g_FactoryDataArray[i].m_szProgID,
					   *(g_FactoryDataArray[i].m_pLIBID)) ;
	}
	return S_OK ;
}   
	
HRESULT CFactory::UnregisterAll()
{
	for(int i = 0 ; i < g_cFactoryDataEntries ; i++)   
	{
		UnregisterServer(*(g_FactoryDataArray[i].m_pCLSID),
		                 g_FactoryDataArray[i].m_szVerIndProgID, 
		                 g_FactoryDataArray[i].m_szProgID,
						 g_FactoryDataArray[i].m_pLIBID) ;
		// We can only unregister a TypeLib once.
		// So if we just unregistered a TypeLib set all pointers to the same TypeLib to NULL.
		if (g_FactoryDataArray[i].m_pLIBID != NULL)
		{
			const GUID* libid = g_FactoryDataArray[i].m_pLIBID ;
			for(int j = 0 ; j < g_cFactoryDataEntries ; j++)
			{
				if (g_FactoryDataArray[j].m_pLIBID != NULL && g_FactoryDataArray[j].m_pLIBID == libid)
				{
					g_FactoryDataArray[j].m_pLIBID = NULL ;
				}
			}
		}
	}
	return S_OK ;
}


//
// Start factories
//
BOOL CFactory::StartFactories()
{
	CFactoryData* pStart = &g_FactoryDataArray[0] ;
	const CFactoryData* pEnd =
		&g_FactoryDataArray[g_cFactoryDataEntries - 1] ;

	for(CFactoryData* pData = pStart ; pData <= pEnd ; pData++)
	{
		// Initialize the class factory pointer and cookie.
		pData->m_pIClassFactory = NULL ;
		pData->m_dwRegister = NULL ;

		// Create the class factory for this component.
		IClassFactory* pIFactory = new CFactory(pData) ;

		// Register the class factory.
		DWORD dwRegister ;
		HRESULT hr = ::CoRegisterClassObject(
		                  *pData->m_pCLSID,
		                  static_cast<IUnknown*>(pIFactory),
		                  CLSCTX_LOCAL_SERVER,
		                  REGCLS_MULTIPLEUSE,
		                  // REGCLS_MULTI_SEPARATE, //@Multi
		                  &dwRegister) ;
		if (FAILED(hr))
		{
			pIFactory->Release() ;
			return FALSE ;
		}

		// Set the data.
		pData->m_pIClassFactory = pIFactory ;
		pData->m_dwRegister = dwRegister ;
	}
	return TRUE ;
}

//
// Stop factories
//
void CFactory::StopFactories()
{
	CFactoryData* pStart = &g_FactoryDataArray[0] ;
	const CFactoryData* pEnd =
		&g_FactoryDataArray[g_cFactoryDataEntries - 1] ;

	for (CFactoryData* pData = pStart ; pData <= pEnd ; pData++)
	{
		// Get the magic cookie and stop the factory from running.
		DWORD dwRegister = pData->m_dwRegister ;
		if (dwRegister != 0) 
		{
			::CoRevokeClassObject(dwRegister) ;
		}

		// Release the class factory.
		IClassFactory* pIFactory  = pData->m_pIClassFactory ;
		if (pIFactory != NULL) 
		{
			pIFactory->Release() ;
		}
	}
}
