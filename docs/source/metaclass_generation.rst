############################################
Metaclass-Based Class Generation in ``comtypes``
############################################

The metaclass of each interface class runs at class definition time
(``__new__``) and transforms the declarative lists (``_methods_``,
``_disp_methods_``) into executable Python classes. This happens once per
class; the resulting type is cached and reused.

.. contents::


Overall Generation Flow
=======================

.. list-table::
   :header-rows: 1

   * - Stage
     - Processing
     - Output
   * - 1. Read declarations
     - Fetch ``_methods_``, ``_disp_methods_``
     - Internal ``_ComMemberSpec``-like structures
   * - 2. Generate vtable types
     - Build ``WINFUNCTYPE`` from arg/return types
     - List of ctypes function pointer types
   * - 3. Compute vtable offsets
     - Parent method count + 3 (``IUnknown``)
     - Vtable index for each method
   * - 4. Inject low-level wrappers
     - ``__com_<name>`` functions calling function pointers
     - Class attributes
   * - 5. Inject high-level API
     - Python methods / properties with HRESULT checking
     - Class attributes
   * - 6. Register dispatch map
     - Build ``__dispatch__`` dict from ``_disp_methods_``
     - ``dispid`` → metadata mapping
   * - 7. Register in global registry
     - Map IID → interface type
     - ``com_interface_registry`` entry

The generated types are stored in ``sys.modules`` under ``comtypes.gen`` and
subsequent imports hit the cache.


Vtable Offset Calculation
=========================

The first three vtable slots are fixed: ``QueryInterface``, ``AddRef``,
``Release``. Subsequent slots follow the method order. The offset of the
first method in a derived interface is ``3 + parent_method_count``. Each slot
is 4 bytes on 32-bit, 8 bytes on 64-bit.

.. list-table::
   :header-rows: 1

   * - Environment
     - Slot size
     - ``IUnknown`` vtable size
   * - 32-bit
     - 4 bytes
     - 12 bytes
   * - 64-bit
     - 8 bytes
     - 24 bytes

The metaclass uses these offsets as indices into a ``POINTER(WINFUNCTYPE(...))``
array to fetch the correct function pointer.

Example
-------

For an interface inheriting from ``IUnknown`` with 2 methods:

.. code-block:: python

   class IBase(IUnknown):
       _methods_ = [COMMETHOD([], HRESULT, "BaseMethod")]

   class IDerived(IBase):
       _methods_ = [COMMETHOD([], HRESULT, "DerivedMethod")]

``IBase.BaseMethod`` gets vtable index 3 (0-based: slots 0,1,2 are IUnknown).
``IDerived.DerivedMethod`` gets vtable index 4 (3 for IUnknown + 1 for IBase).


Two-Layer Method Injection
==========================

For each method the metaclass generates two callable layers:

.. list-table::
   :header-rows: 1

   * - Layer
     - Naming
     - Role
     - Called by
   * - Low-level
     - ``__com_<methodname>``
     - Direct ctypes function pointer call; returns ``HRESULT`` and out params
     - High-level layer only
   * - High-level
     - ``<methodname>`` / property name
     - Argument conversion, ``HRESULT`` check, exception raise, out-param → Python
     - User code

This separation isolates raw pointer manipulation from Python's type safety
and exception model.

Low-Level Wrapper
-----------------

The low-level wrapper (``__com_<name>``) extracts the vtable pointer from the
instance, indexes at the precomputed offset, converts arguments via
``from_param``, calls the function pointer, and returns the raw ``HRESULT``
plus any output parameters.

High-Level Wrapper
------------------

The high-level wrapper is what users call. It:

1. Calls the low-level wrapper.
2. Checks the ``HRESULT`` — raises ``comtypes.COMError`` on failure.
3. Converts output parameters to Python objects.
4. Returns the result (single value or tuple for multiple out params).


Type Checking and HRESULT → Exception Conversion
================================================

High-level wrappers validate arguments via ctypes ``from_param``. A mismatch
raises ``ctypes.ArgumentError``. ``HRESULT`` values other than ``S_OK``
(0) raise ``comtypes.COMError`` with the error code and interface name.

.. list-table::
   :header-rows: 1

   * - HRESULT
     - ``comtypes`` behavior
   * - ``S_OK`` (0)
     - Normal return; out params converted to Python objects
   * - ``S_FALSE`` (1)
     - Partial success; usually no exception
   * - ``E_INVALIDARG`` etc.
     - Raise ``comtypes.COMError``
   * - ``E_NOINTERFACE`` (from ``QueryInterface``)
     - Treated as ``S_FALSE``; no exception

Pure vtable methods (no ``dispid``) surface type mismatches as
``ctypes.ArgumentError``. ``_disp_methods_`` ``Invoke`` failures surface
``VARIANT`` conversion errors as ``comtypes.COMError``.


Case-Insensitive Access
=======================

The metaclass builds a ``__map_case__`` dictionary mapping lowercased method
names to their canonical names. ``__getattr__`` consults this map, allowing
``obj.foo()`` and ``obj.Foo()`` to resolve to the same method. This applies
to both ``_methods_`` and ``_disp_methods_`` sources.

Example
-------

.. code-block:: python

   class IExample(IUnknown):
       _methods_ = [COMMETHOD([], HRESULT, "MyMethod")]

   ptr = create_instance()
   ptr.MyMethod()    # Works
   ptr.mymethod()    # Also works via __map_case__
   ptr.MYMETHOD()    # Also works


Automatic Python Protocol Injection
===================================

The metaclass detects specific ``dispid`` patterns and injects corresponding
Python data-model protocols:

.. list-table::
   :header-rows: 1

   * - Detection condition
     - Injected protocol
   * - ``DISPID_VALUE`` (dispid=8) on ``DISPPROPERTY``
     - ``__value__``
   * - ``DISPID_NEWOBJECT`` (dispid=-4) on ``DISPMETHOD``
     - ``__call__``
   * - ``DISPID_DEFAULT`` on ``DISPMETHOD``
     - ``__call__`` (default method)

These are descriptors that route through ``Invoke``; they are not explicit
mixins.

Example
-------

.. code-block:: python

   class IDispatchExample(IDispatch):
       _disp_methods_ = [
           DISPPROPERTY([dispid(8)], c_wchar_p, "Value"),  # DISPID_VALUE
           DISPMETHOD([dispid(-4)], HRESULT, "NewObject"), # DISPID_NEWOBJECT
       ]

   # After metaclass processing:
   # obj.__value__  → calls Invoke with DISPID_VALUE, DISPATCH_PROPERTYGET
   # obj()          → calls Invoke with DISPID_NEWOBJECT, DISPATCH_METHOD


POINTER Metaclass Resolution
============================

``POINTER(SomeInterface)`` must simultaneously satisfy ctypes's pointer type
requirements and the COM interface metaclass. The POINTER metaclass resolves
this dual inheritance, ensuring MRO correctness for both ``__ctypes_from_outparam__``
/ ``from_param`` (ctypes side) and vtable access / ``QueryInterface`` (COM
side). Failure results in ``TypeError`` from ``POINTER(IUnknown)``.

The generated POINTER type carries a ``__cominterface__`` attribute pointing
to the interface class, enabling ``QueryInterface`` and vtable method access
on pointer instances.

MRO Resolution
--------------

The POINTER metaclass ensures the method resolution order correctly handles:

- ctypes pointer operations (``__ctypes_from_outparam__``, ``from_param``)
- COM interface operations (vtable access, ``QueryInterface``)
- Python object lifecycle (``__del__``, ``__bool__``, ``__eq__``)


POINTER Base Class Responsibilities
===================================

The base class (``_compointer_base``) manages reference counting and identity:

.. list-table::
   :header-rows: 1

   * - Operation
     - Behavior
     - COM counterpart
   * - ``__del__``
     - Called by Python GC
     - ``Release`` once
   * - ``__bool__``
     - NULL check
     - Pointer value == 0
   * - ``__eq__``
     - Identity comparison
     - Pointer value equality
   * - ``QueryInterface``
     - Type cast
     - ``AddRef``'d pointer for requested IID
   * - ``__ctypes_from_outparam__``
     - Out-param conversion
     - Transfer ownership (internal ``AddRef``)

POINTER lifetime is tied to Python GC; COM refcount tracks Python reference
count 1:1.

Reference Counting Details
--------------------------

When a POINTER instance is created from an out parameter,
``__ctypes_from_outparam__`` calls ``AddRef``. The Python object now owns
one reference. When the object is garbage collected, ``__del__`` calls
``Release``. This maintains a 1:1 correspondence between Python references
and COM reference counts.

.. important::

   Explicitly calling ``Release()`` on a POINTER instance can cause
   double-free errors if the object is later garbage collected. Let the GC
   manage the lifetime.


CoClass Metaclass
=================

A CoClass represents a creatable COM class (interface set + factory). Its
metaclass performs:

.. list-table::
   :header-rows: 1

   * - Processing
     - Detail
   * - Read CLSID
     - ``_clsid_`` attribute (GUID string)
   * - Generate POINTER type
     - Dynamic ``POINTER(CoClass)`` with ``__ctypes_from_outparam__`` and ``from_param``
   * - Register in registry
     - CLSID → CoClass type in ``com_coclass_registry``
   * - Resolve default interface
     - ``_default_`` attribute if present

This enables ``CoCreateInstance`` and type coercion by CoClass name.

Example
-------

.. code-block:: python

   class MyCoClass(CoClass):
       _clsid_ = GUID("{...}")
       _default_ = IMyInterface  # Default interface for CreateObject

   # CreateObject(MyCoClass) returns POINTER(IMyInterface)


Dynamic VTable Generation (Server Side)
=======================================

``comtypes.server`` exposes Python objects as COM servers by building a vtable
at runtime. The metaclass reads the Python class's methods and signatures,
creates ``WINFUNCTYPE`` callbacks for each, and assembles them into a vtable
array.

Slots 0–2 are fixed: ``QueryInterface`` (refcount + interface pointer
return), ``AddRef`` / ``Release`` (manipulate ``__refcount__``). Slot 3+
correspond to user-defined methods in declaration order. Callbacks convert
Python return values to ctypes-compatible byte representations; exceptions
become ``DISP_E_EXCEPTION`` HRESULTs.

Server-Side VTable Layout
-------------------------

.. list-table::
   :header-rows: 1

   * - Slot
     - Method
     - Implementation
   * - 0
     - ``QueryInterface``
     - Checks requested IID, returns ``AddRef``'d pointer or ``E_NOINTERFACE``
   * - 1
     - ``AddRef``
     - Increments ``__refcount__``
   * - 2
     - ``Release``
     - Decrements ``__refcount__``, deletes object at zero
   * - 3+
     - User methods
     - Callbacks to Python implementations


Global Registries
=================

Two module-level registries map identifiers to types:

.. list-table::
   :header-rows: 1

   * - Registry
     - Key
     - Value
     - Consumers
   * - ``com_interface_registry``
     - IID (GUID string)
     - Interface type (``type``)
     - ``QueryInterface``, ``from_param``
   * - ``com_coclass_registry``
     - CLSID (GUID string)
     - CoClass type (``type``)
     - ``CoCreateInstance``, ``from_param``

Registration occurs automatically in each metaclass ``__new__``. No public
API exists for manual registration; unregistered IIDs yield ``E_NOINTERFACE``.


QueryInterface as Factory
=========================

``QueryInterface`` checks ``com_interface_registry`` for the requested IID.
If found, it returns an ``AddRef``'d pointer; otherwise ``E_NOINTERFACE``
(or ``S_FALSE``). The registry serves as the search index; ``from_param``
uses the same registry when converting IID strings to types.

.. list-table::
   :header-rows: 1

   * - Requested IID state
     - Returned HRESULT
     - Output pointer
   * - Registry has matching type
     - ``S_OK``
     - ``AddRef``'d pointer
   * - Registry has no match
     - ``E_NOINTERFACE`` (or ``S_FALSE``)
     - NULL


from_param Argument Processing
==============================

Before a C call, ctypes invokes ``from_param`` on each argument. For COM
interface pointers:

.. list-table::
   :header-rows: 1

   * - Argument state
     - ``from_param`` action
   * - Correct POINTER type
     - Pass through (no-op)
   * - ``IUnknown`` pointer (int / ``c_void_p``)
     - Look up in ``com_interface_registry``, cast to correct POINTER
   * - CoClass (CLSID string)
     - Look up in ``com_coclass_registry``, return CoClass type
   * - ``None``
     - Pass as NULL pointer

This allows passing any derived interface pointer where a base interface is
declared.


TYPE_CHECKING Dual Definitions
==============================

For static type checkers (mypy, etc.), ``comtypes`` declares stubs inside
``if TYPE_CHECKING:`` blocks. At runtime the metaclass generates the real
methods; at static analysis time the stubs are seen. The two definitions
never conflict because ``TYPE_CHECKING`` is ``False`` at runtime.

.. list-table::
   :header-rows: 1

   * - Target
     - Runtime
     - Static analysis
   * - Methods
     - Metaclass generates ``__com_XXX`` + high-level wrapper
     - ``TYPE_CHECKING`` ``def`` declarations
   * - Properties
     - Metaclass injects property descriptors
     - ``TYPE_CHECKING`` ``@property`` declarations
   * - POINTER types
     - ctypes + COM dual inheritance
     - ``typing`` abstract declarations

Example
-------

.. code-block:: python

   from typing import TYPE_CHECKING

   if TYPE_CHECKING:
       from comtypes import IUnknown
       class IMyInterface(IUnknown):
           def MyMethod(self, arg: int) -> int: ...
   else:
       class IMyInterface(IUnknown):
           _methods_ = [COMMETHOD([], HRESULT, "MyMethod", ...)]

The static type checker sees the explicit method signature; at runtime the
metaclass generates the actual implementation.


Instance Method Binding
=======================

Each ``_methods_`` entry becomes a bound instance method. The metaclass wraps
the low-level ctypes function type into a Python function that:

1. Extracts the vtable pointer from ``self`` (via ``_compointer_``).
2. Indexes the vtable at the precomputed offset.
3. Converts arguments via ``from_param``.
4. Calls the function pointer.
5. Checks ``HRESULT``, raises ``COMError`` on failure.
6. Converts out parameters to Python objects and returns them.

Users call ``interface_instance.MethodName(args)`` naturally.

Binding Process
---------------

The metaclass creates a closure for each method that captures:
- The vtable index
- The ctypes function pointer type (``WINFUNCTYPE``)
- The argument specifications (for ``from_param`` conversion)
- The output parameter handling logic

This closure is installed as a method on the class, so ``self`` is
automatically passed when called on an instance.


.. |comtypes| replace:: ``comtypes``