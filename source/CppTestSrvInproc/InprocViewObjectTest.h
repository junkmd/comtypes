#ifndef INPROCVIEWOBJECTTEST_H
#define INPROCVIEWOBJECTTEST_H

#include <windows.h>
#include <objbase.h>

// CLSID of the in-process view-object test double.
// ProgID: Comtypes.InprocViewObjectTest
extern const CLSID CLSID_InprocViewObjectTest;

// Creates one instance.  The returned pointer carries one
// reference owned by the caller.
IUnknown *CreateInprocViewObjectTest();

#endif
