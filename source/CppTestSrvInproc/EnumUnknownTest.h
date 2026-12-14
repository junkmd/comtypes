#ifndef ENUMUNKNOWNTEST_H
#define ENUMUNKNOWNTEST_H

#include <windows.h>
#include <objbase.h>

// CLSID of the in-process IEnumUnknown test double.
// ProgID: Comtypes.EnumUnknownTest
extern const CLSID CLSID_EnumUnknownTest;

// Creates one enumerator over two distinct element objects.
// The returned pointer carries one reference owned by the caller.
IUnknown *CreateEnumUnknownTest();

#endif
