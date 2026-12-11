"""SAFEARRAY api functions, data types, and constants."""

import sys
from ctypes import (
    POINTER,
    Structure,
    WinDLL,
    _Pointer,
    byref,
    c_uint,
    c_ushort,
    c_void_p,
)
from ctypes.wintypes import DWORD, LONG, UINT, USHORT
from typing import TYPE_CHECKING

import comtypes
from comtypes import GUID, HRESULT

if TYPE_CHECKING:
    from _ctypes import _CField
    from ctypes import _Pointer, _SimpleCData
    from typing import TypeVar

    _CIntLikeT = TypeVar("_CIntLikeT", bound=_SimpleCData[int])
    _CIntLikeField = _CField[_CIntLikeT, int, _CIntLikeT | int]

################################################################
# if __debug__:
#     from ctypeslib.dynamic_module import include
#     include("""\
#     #define UNICODE
#     #define NO_STRICT
#     #include <windows.h>
#     """,
#             persist=True)

################################################################

VARTYPE = c_ushort
PVOID = c_void_p

_oleaut32 = WinDLL("oleaut32")


class tagSAFEARRAYBOUND(Structure):
    _fields_ = [
        ("cElements", DWORD),
        ("lLbound", LONG),
    ]

    if TYPE_CHECKING:
        cElements: _CIntLikeField[DWORD]
        lLbound: _CIntLikeField[LONG]


SAFEARRAYBOUND = tagSAFEARRAYBOUND


def _lp_safearray_class_getitem(cls, itemtype):
    """`LP_SAFEARRAY[T]`: the typed `SAFEARRAY` pointer type.

    This is the same type object that `_midlSAFEARRAY(T)` returns:
    a pointer to a `tagSAFEARRAY` subclass, patched with `create`,
    `create_rectangular`, `unpack`, and the
    `_itemtype_`/`_vartype_` attributes. The subscript must be a
    ctypes type (a `_CData` subclass) that `_midlSAFEARRAY`
    supports. Type variables and string forward references are not
    accepted at runtime; write the whole annotation as a string
    instead, as in `def foo(a: "LP_SAFEARRAY[VARIANT]")`, so the
    subscript is never evaluated.
    """
    if cls._type_ is not tagSAFEARRAY:
        raise TypeError(
            "only the untyped LP_SAFEARRAY can be subscripted by an "
            f"item type, not {cls.__name__}"
        )
    if not (isinstance(itemtype, type) and issubclass(itemtype, comtypes._CData)):
        raise TypeError(f"LP_SAFEARRAY[...] requires a ctypes type, got {itemtype!r}")
    # Imported lazily: `comtypes.safearray` imports this module, and
    # `_midlSAFEARRAY` is defined there.
    from comtypes.safearray import _midlSAFEARRAY

    return _midlSAFEARRAY(itemtype)


class _tagSAFEARRAYMeta(type(Structure)):
    """Metaclass for `tagSAFEARRAY` and its element-typed subclasses.

    Like `_cominterface_meta` does for COM interfaces, this creates
    a dedicated pointer type for each structure type and registers
    it with ctypes, so `POINTER(...)` returns it instead of a plain
    ctypes pointer type. The pointer type for an element-typed
    subclass (`SAFEARRAY_T`, created by `_make_safearray_type`)
    derives from the pointer type for `tagSAFEARRAY` itself, so
    `issubclass(LP_SAFEARRAY[T], LP_SAFEARRAY)` and
    `isinstance(sa, LP_SAFEARRAY)` hold. The untyped pointer type
    carries `__class_getitem__`, which makes `LP_SAFEARRAY[T]` a
    spelling of `_midlSAFEARRAY(T)`.

    `tagSAFEARRAY` remains a `Structure` subclass with the same
    MRO and layout; only its metaclass changes.

    This metaclass is private and, like the `_com*_meta` classes,
    is not intended for any class other than `tagSAFEARRAY` and
    the element-typed subclasses `_make_safearray_type` creates.
    It therefore assumes every base other than `Structure` itself
    is such a subclass, with storage info and a registered
    pointer type.
    """

    def __init__(self, name, bases, namespace):
        super().__init__(name, bases, namespace)
        # The pointer type is created here rather than in `__new__`:
        # since CPython 3.13, ctypes initializes a `Structure`
        # subclass in `tp_init`, so during `__new__` the class has no
        # storage info yet and cannot be a pointer's `_type_`
        # (gh-114314).
        # The pointer type derives from the base structure's pointer
        # type, if any, so that typed arrays are instances of the
        # untyped `LP_SAFEARRAY`.
        ptr_bases = (_Pointer,)
        for base in bases:
            if base is Structure:
                # `self` is `tagSAFEARRAY` itself. Like
                # `_cominterface_meta` special-cases
                # `bases == (object,)` for `IUnknown`, do not query
                # the abstract `Structure` base: it has no storage
                # info, so on Python 3.14+ accessing its
                # `__pointer_type__` raises `TypeError`.
                continue
            parent_ptr = _registered_pointer_type(base)
            if parent_ptr is not None:
                ptr_bases = (parent_ptr,)
                break
        ptr_name = "LP_SAFEARRAY" if name == "tagSAFEARRAY" else f"LP_{name}"
        ptr_type = type(_Pointer)(
            ptr_name,
            ptr_bases,
            {
                "_type_": self,
                "__class_getitem__": classmethod(_lp_safearray_class_getitem),
            },
        )
        _register_pointer_type(self, ptr_type)


def _registered_pointer_type(struct_type):
    if sys.version_info >= (3, 14):
        return getattr(struct_type, "__pointer_type__", None)
    from ctypes import _pointer_type_cache  # type: ignore

    return _pointer_type_cache.get(struct_type)


def _register_pointer_type(struct_type, ptr_type):
    # Same registration `_cominterface_meta` performs for interface
    # pointer types, so that `POINTER(struct_type)` returns
    # `ptr_type` instead of creating a plain ctypes pointer type.
    if sys.version_info >= (3, 14):
        struct_type.__pointer_type__ = ptr_type
    else:
        from ctypes import _pointer_type_cache  # type: ignore

        _pointer_type_cache[struct_type] = ptr_type


class tagSAFEARRAY(Structure, metaclass=_tagSAFEARRAYMeta):
    _fields_ = [
        ("cDims", USHORT),
        ("fFeatures", USHORT),
        ("cbElements", DWORD),
        ("cLocks", DWORD),
        ("pvData", PVOID),
        ("rgsabound", SAFEARRAYBOUND * 1),
    ]


SAFEARRAY = tagSAFEARRAY

# The untyped `SAFEARRAY*` type, as registered by
# `_tagSAFEARRAYMeta`. Subscripting it by an item type,
# `LP_SAFEARRAY[T]`, gives the element-typed pointer type.
LP_SAFEARRAY = POINTER(SAFEARRAY)

SafeArrayAccessData = _oleaut32.SafeArrayAccessData
SafeArrayAccessData.restype = HRESULT
# Last parameter manually changed from POINTER(c_void_p) to c_void_p:
SafeArrayAccessData.argtypes = [POINTER(SAFEARRAY), c_void_p]

SafeArrayCreateVectorEx = _oleaut32.SafeArrayCreateVectorEx
SafeArrayCreateVectorEx.restype = POINTER(SAFEARRAY)
SafeArrayCreateVectorEx.argtypes = [VARTYPE, LONG, DWORD, PVOID]

SafeArrayCreateEx = _oleaut32.SafeArrayCreateEx
SafeArrayCreateEx.restype = POINTER(SAFEARRAY)
SafeArrayCreateEx.argtypes = [VARTYPE, c_uint, POINTER(SAFEARRAYBOUND), PVOID]

SafeArrayCreate = _oleaut32.SafeArrayCreate
SafeArrayCreate.restype = POINTER(SAFEARRAY)
SafeArrayCreate.argtypes = [VARTYPE, c_uint, POINTER(SAFEARRAYBOUND)]

SafeArrayUnaccessData = _oleaut32.SafeArrayUnaccessData
SafeArrayUnaccessData.restype = HRESULT
SafeArrayUnaccessData.argtypes = [POINTER(SAFEARRAY)]

_SafeArrayGetVartype = _oleaut32.SafeArrayGetVartype
_SafeArrayGetVartype.restype = HRESULT
_SafeArrayGetVartype.argtypes = [POINTER(SAFEARRAY), POINTER(VARTYPE)]


def SafeArrayGetVartype(pa):
    result = VARTYPE()
    _SafeArrayGetVartype(pa, result)
    return result.value


_SafeArrayCopy = _oleaut32.SafeArrayCopy
_SafeArrayCopy.restype = HRESULT
_SafeArrayCopy.argtypes = [POINTER(SAFEARRAY), POINTER(POINTER(SAFEARRAY))]


def SafeArrayCopy(pa: "_Pointer[SAFEARRAY]") -> "_Pointer[SAFEARRAY]":
    result = POINTER(SAFEARRAY)()
    _SafeArrayCopy(pa, byref(result))
    return result  # type: ignore


SafeArrayGetElement = _oleaut32.SafeArrayGetElement
SafeArrayGetElement.restype = HRESULT
SafeArrayGetElement.argtypes = [POINTER(SAFEARRAY), POINTER(LONG), c_void_p]

SafeArrayDestroy = _oleaut32.SafeArrayDestroy
SafeArrayDestroy.restype = HRESULT
SafeArrayDestroy.argtypes = [POINTER(SAFEARRAY)]

SafeArrayCreateVector = _oleaut32.SafeArrayCreateVector
SafeArrayCreateVector.restype = POINTER(SAFEARRAY)
SafeArrayCreateVector.argtypes = [VARTYPE, LONG, DWORD]

SafeArrayDestroyData = _oleaut32.SafeArrayDestroyData
SafeArrayDestroyData.restype = HRESULT
SafeArrayDestroyData.argtypes = [POINTER(SAFEARRAY)]

SafeArrayGetDim = _oleaut32.SafeArrayGetDim
SafeArrayGetDim.restype = UINT
SafeArrayGetDim.argtypes = [POINTER(SAFEARRAY)]

_SafeArrayGetLBound = _oleaut32.SafeArrayGetLBound
_SafeArrayGetLBound.restype = HRESULT
_SafeArrayGetLBound.argtypes = [POINTER(SAFEARRAY), UINT, POINTER(LONG)]


def SafeArrayGetLBound(pa, dim):
    result = LONG()
    _SafeArrayGetLBound(pa, dim, result)
    return result.value


_SafeArrayGetUBound = _oleaut32.SafeArrayGetUBound
_SafeArrayGetUBound.restype = HRESULT
_SafeArrayGetUBound.argtypes = [POINTER(SAFEARRAY), UINT, POINTER(LONG)]


def SafeArrayGetUBound(pa, dim):
    result = LONG()
    _SafeArrayGetUBound(pa, dim, result)
    return result.value


SafeArrayLock = _oleaut32.SafeArrayLock
SafeArrayLock.restype = HRESULT
SafeArrayLock.argtypes = [POINTER(SAFEARRAY)]
SafeArrayPtrOfIndex = _oleaut32.SafeArrayPtrOfIndex
SafeArrayPtrOfIndex.restype = HRESULT
# Last parameter manually changed from POINTER(c_void_p) to c_void_p:
SafeArrayPtrOfIndex.argtypes = [POINTER(SAFEARRAY), POINTER(LONG), c_void_p]
SafeArrayUnlock = _oleaut32.SafeArrayUnlock
SafeArrayUnlock.restype = HRESULT
SafeArrayUnlock.argtypes = [POINTER(SAFEARRAY)]
_SafeArrayGetIID = _oleaut32.SafeArrayGetIID
_SafeArrayGetIID.restype = HRESULT
_SafeArrayGetIID.argtypes = [POINTER(SAFEARRAY), POINTER(GUID)]


def SafeArrayGetIID(pa):
    result = GUID()
    _SafeArrayGetIID(pa, result)
    return result


SafeArrayDestroyDescriptor = _oleaut32.SafeArrayDestroyDescriptor
SafeArrayDestroyDescriptor.restype = HRESULT
SafeArrayDestroyDescriptor.argtypes = [POINTER(SAFEARRAY)]
