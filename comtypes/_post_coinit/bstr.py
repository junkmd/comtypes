from collections.abc import Callable
from ctypes import WinDLL, _SimpleCData, addressof, c_void_p
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from comtypes import hints  # type: ignore


_oleaut32 = WinDLL("oleaut32")

_SysFreeString = _oleaut32.SysFreeString


class BSTR(_SimpleCData):
    """The windows BSTR data type"""

    _type_ = "X"
    _needsfree = False

    def __repr__(self) -> str:
        return f"{self.__class__.__name__}({self.value!r})"

    def __ctypes_from_outparam__(self) -> Any:
        self._needsfree = True
        return self.value

    def __del__(self, _free: Callable[["BSTR"], Any] = _SysFreeString) -> None:
        # Free the string if self owns the memory
        # or if instructed by __ctypes_from_outparam__.
        if self._b_base_ is None or self._needsfree:
            _free(self)

    @classmethod
    def from_param(cls, value: Any) -> "hints.Self":
        """Convert into a foreign function call parameter."""
        if isinstance(value, cls):
            return value
        # Although the builtin SimpleCData.from_param call does the
        # right thing, it doesn't ensure that SysFreeString is called
        # on destruction.
        return cls(value)


_SysFreeString.argtypes = [BSTR]
_SysFreeString.restype = None

# A second handle to the same function, taking a raw address.  Freeing a
# BSTR that lives in a slot (an array element or a struct field) through
# the BSTR-typed function above would require wrapping the address in a
# BSTR instance, whose `_b_base_ is None` would make its `__del__` free
# the string a second time.  The separate `WinDLL` load keeps this
# function's `argtypes` from replacing the one used by `BSTR.__del__`.
_SysFreeStringAt = WinDLL("oleaut32").SysFreeString
_SysFreeStringAt.argtypes = [c_void_p]
_SysFreeStringAt.restype = None


def SysFreeString(obj: BSTR | c_void_p | int | None) -> None:
    """Free a BSTR, given the wrapper or its raw address."""
    if isinstance(obj, BSTR):
        _SysFreeString(obj)
        # Clear the slot so __del__ does not free a second time; for a
        # view, this clears the slot it views.
        c_void_p.from_address(addressof(obj)).value = None
        obj._needsfree = False
    elif isinstance(obj, c_void_p):
        _SysFreeStringAt(obj.value)
        obj.value = None
    elif obj is None or isinstance(obj, int):
        # A raw address, e.g. an array element or a struct field whose
        # access converts to `str`.  None is a NULL BSTR, a no-op.
        _SysFreeStringAt(obj)
    else:
        raise TypeError(
            f"SysFreeString() argument must be BSTR, c_void_p, int or None, "
            f"not {type(obj).__name__!r}"
        )
