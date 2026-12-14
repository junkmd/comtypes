#ifndef INPROCPERSISTTEST_H
#define INPROCPERSISTTEST_H

#include <windows.h>
#include <objbase.h>

// CLSID of the in-process IPersist test double.
// ProgID: Comtypes.InprocPersistTest
extern const CLSID CLSID_InprocPersistTest;

// Creates one instance.  The returned pointer carries one
// reference owned by the caller.
IUnknown *CreateInprocPersistTest();

#endif
