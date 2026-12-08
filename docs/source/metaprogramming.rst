####################################
Metaprogramming in ``comtypes``
####################################

This document describes the metaprogramming techniques used by ``comtypes`` to
bridge Python and COM. These mechanisms operate at class definition time and
import time to generate executable Python classes from declarative
specifications.

.. contents::


COM Binding Models and Declaration Formats
******************************************

COM objects support two distinct method invocation pathways, and ``comtypes``
represents both as declaration lists on interface classes. A metaclass consumes
these declarations to produce callable Python classes.

vtable Calls (Early Binding)
============================

Interfaces derived from ``IUnknown`` use a fixed virtual function table
(vtable). Each method occupies a fixed slot; the offset is known at class
definition time, so no runtime name resolution is needed.

In ``comtypes``, the ``_methods_`` class attribute holds a sequence of
``COMMETHOD`` or ``STDMETHOD`` descriptors. Each entry specifies the vtable
slot index, argument types, and return type. The metaclass extracts this
information and builds ``ctypes.WINFUNCTYPE`` function pointer types that map
directly to the vtable entries.

.. list-table::
   :header-rows: 1

   * - Aspect
     - Detail
   * - Declaration list
     - ``_methods_``
   * - Descriptors
     - ``COMMETHOD``, ``STDMETHOD``
   * - Invocation moment
     - Direct function pointer call
   * - Type resolution moment
     - Class definition time (metaclass ``__new__``)
   * - Runtime overhead
     - Near zero (offset addition + call)

``STDMETHOD`` is the simpler form for typical methods returning ``HRESULT``.
``COMMETHOD`` allows explicit vtable slot control and additional IDL flags
such as ``dispid(...)`` or ``helpstring(...)``.

IDispatch Calls (Late Binding)
==============================

``IDispatch`` has no vtable. To call a method, the client first invokes
``GetIDsOfNames`` to obtain a ``dispid`` (integer) from the method name, then
calls ``Invoke`` with the ``dispid`` and arguments. This runtime name
resolution is called *late binding* and enables scripting languages to drive
COM objects by name alone.

``comtypes`` represents this pathway via the ``_disp_methods_`` list. Each
entry is a ``DISPMETHOD`` (for methods) or ``DISPPROPERTY`` (for properties
with getter/setter). Every member must carry a ``dispid`` — the integer key
used in the ``Invoke`` call.

.. list-table::
   :header-rows: 1

   * - Aspect
     - Detail
   * - Declaration list
     - ``_disp_methods_``
   * - Descriptors
     - ``DISPMETHOD``, ``DISPPROPERTY``
   * - Invocation moment
     - ``GetIDsOfNames`` → ``Invoke``
   * - Type resolution moment
     - Runtime (before ``Invoke``)
   * - Runtime overhead
     - Name resolution + ``VARIANT`` conversion + ``Invoke``

For ``DISPPROPERTY``, getter and setter share the same ``dispid``; the
``invkind`` argument to ``Invoke`` distinguishes ``DISPATCH_PROPERTYGET`` from
``DISPATCH_PROPERTYPUT``.

Dual Interfaces
===============

A dual interface inherits from ``IDispatch`` but also provides a vtable.
``comtypes`` code generation emits only ``_methods_`` for dual interfaces,
embedding ``dispid(...)`` annotations inside the ``COMMETHOD`` descriptors.
The ``_disp_methods_`` list is not generated — maintaining both would be
redundant and increase maintenance cost.

Clients normally use the vtable pathway. If a client explicitly calls
``QueryInterface(IDispatch)`` on a dual coclass, the ``lazybind`` pathway
(see below) is used. There is no automatic fallback from vtable to
``IDispatch``.

Comparison Table
================

.. list-table::
   :header-rows: 1

   * - Interface kind
     - Generated attributes
     - Invocation pathway
     - Descriptors
   * - Pure vtable (``IUnknown``-derived)
     - ``_methods_``
     - Direct vtable offset call
     - ``COMMETHOD`` / ``STDMETHOD``
   * - Pure dispatch (``IDispatch``-derived)
     - ``_disp_methods_``
     - ``GetIDsOfNames`` → ``Invoke``
     - ``DISPMETHOD`` / ``DISPPROPERTY``
   * - Dual
     - ``_methods_`` (with ``dispid``)
     - Primarily vtable; ``IDispatch`` on demand
     - ``COMMETHOD`` (with ``dispid(...)``)

Dynamic IDispatch Invocation: Two Pathways
==========================================

When a coclass lacks ``_disp_methods_`` (pure dispinterface) and the client
uses ``IDispatch``, ``comtypes`` offers two dynamic dispatch routes. The
choice depends on whether the object provides type information
(``ITypeInfo``).

.. list-table::
   :header-rows: 1

   * - Pathway
     - Condition
     - Name resolution
     - Cache target
     - Entry point
   * - **lazybind** (``comtypes.client.lazybind``)
     - ``ITypeInfo`` available
     - ``ITypeComp.Bind`` → ``dispid`` + type info
     - Instance ``_tdesc`` keyed by ``(name, invkind)``
     - ``CreateObject(..., dynamic=True)``, ``lazybind.Dispatch``
   * - **Fully dynamic** (``comtypes.client.dynamic``)
     - No ``ITypeInfo``
     - ``GetIDsOfNames`` → ``dispid`` (no type info)
     - Instance ``_ids`` keyed by ``name → dispid``
     - ``dynamic.Dispatch`` (fallback when ``GetTypeInfo`` fails)

``comtypes.client.dynamic.Dispatch(obj)`` first attempts ``GetTypeInfo(0)``.
On success it delegates to ``lazybind.Dispatch``; on failure it uses the
fully dynamic route. The ``lazybind`` path caches the ``dispid`` and type
information after the first ``ITypeComp.Bind`` call, so subsequent calls
execute only ``Invoke``. The fully dynamic path calls ``GetIDsOfNames`` on
every cache miss.

``_FlagAsMethod`` can force a ``dispid`` that would be treated as a property
to be invoked as a method instead.

.. important::

   There is **no automatic fallback** from vtable calls to ``IDispatch``. To
   use the ``IDispatch`` pathway, the client must explicitly call
   ``QueryInterface(IDispatch)`` or use ``dynamic=True`` / ``Dispatch()``.
   For dual interfaces, the vtable pathway is used by default; ``lazybind``
   is only entered if the client deliberately queries for ``IDispatch``.


Metaclass-Based Declaration Consumption
***************************************

The metaclass of each interface class runs at class definition time
(``__new__``) and transforms the declarative lists into executable Python
classes. This happens once per class; the resulting type is cached and
reused.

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


Resource Ownership and Lifetime Management
******************************************

COM uses reference counting; ``comtypes`` aligns ctypes's ownership model
with COM's ``AddRef``/``Release`` semantics through several metaprogramming
mechanisms.

Ownership Categories
====================

.. list-table::
   :header-rows: 1

   * - Pattern
     - Owner
     - Release function
     - Release timing
   * - Owned interface pointer
     - Python (POINTER instance)
     - ``Release``
     - ``__del__`` (GC)
   * - Borrowed view
     - COM system
     - None (caller must not release)
     - Scope exit (COM auto-destroys)
   * - BSTR
     - Python (comtypes BSTR)
     - ``SysFreeString``
     - ``VariantClear`` or ``__del__``
   * - VARIANT
     - Python (comtypes VARIANT)
     - ``VariantClear``
     - ``__del__``
   * - SAFEARRAY
     - Python (comtypes SAFEARRAY)
     - ``SafeArrayDestroy``
     - ``__del__``

Core rule: the side that called ``AddRef`` (received ownership) must call
``Release``.

ctypes Internal Ownership Layer
===============================

ctypes manages its own internal buffers for return values and out parameters.
``comtypes`` layers COM ``AddRef``/``Release`` on top. If the two layers'
destruction timing diverges, double-free or leaks occur. ``comtypes`` POINTER
types use the ctypes buffer as a container for the raw COM pointer value and
execute ``Release`` in Python's ``__del__``.

__ctypes_from_outparam__ Role
=============================

This class method is invoked by ctypes when converting an out parameter to a
Python object. For COM interface pointers, it receives a raw ``c_void_p``
value, wraps it in the correct POINTER type, and performs ``AddRef`` —
transferring ownership to Python. Without it, ctypes would return a raw
integer and ownership would be ambiguous.

Interface Pointer Release
=========================

POINTER ``__del__`` calls ``Release``. The GC finalization phase is
non-deterministic; ``comtypes`` guards against unexpected ``Release`` return
values (e.g., 0) to avoid corrupting memory state. Exceptions in ``__del__``
are caught by the interpreter and warned, but do not crash the process.

BSTR Ownership
==============

.. list-table::
   :header-rows: 1

   * - Direction
     - Ownership transfer
     - Function
   * - Python ``str`` → BSTR (in param)
     - Python owns → COM owns
     - ``SysAllocString`` / ``_bstr_``
   * - BSTR → Python ``str`` (out param)
     - COM owns → Python owns
     - ``__ctypes_from_outparam__`` (schedules ``SysFreeString``)
   * - BSTR release
     - Owner executes
     - ``SysFreeString``

Out-parameter BSTRs are wrapped in a comtypes BSTR object; its destruction
frees the string.

VARIANT Ownership and Recursive Release
=======================================

A ``VARIANT`` carries a type tag (``vt``) and a data pointer. ``VariantClear``
recursively releases contained resources:

.. list-table::
   :header-rows: 1

   * - ``vt`` value
     - Contained data
     - ``VariantClear`` action
   * - ``VT_BSTR``
     - BSTR pointer
     - ``SysFreeString``
   * - ``VT_SAFEARRAY``
     - SAFEARRAY pointer
     - ``SafeArrayDestroy``
   * - ``VT_DISPATCH`` / ``VT_UNKNOWN``
     - COM interface pointer
     - ``Release``
   * - ``VT_VARIANT`` (nested)
     - Inner VARIANT
     - Recursive ``VariantClear``
   * - ``VT_EMPTY`` / ``VT_NULL``
     - None
     - No-op

Python ``__del__`` calls ``VariantClear``; ownership resides with Python.

SAFEARRAY Ownership and Copy Strategy
=====================================

.. list-table::
   :header-rows: 1

   * - Direction
     - Ownership
     - Function
   * - In param (Python → COM)
     - COM owns
     - ``SafeArrayCopy`` to create COM-owned copy
   * - Out param (COM → Python)
     - Python owns
     - ``__ctypes_from_outparam__`` wraps; ``__del__`` calls ``SafeArrayDestroy``
   * - Element release
     - Owner executes
     - ``SafeArrayDestroy`` internally calls ``Release`` / ``SysFreeString`` per element

In-parameters are copied so the original remains Python-owned.

Borrowed vs. Owned Pointers
===========================

A *borrowed view* is a temporary reference managed by COM; Python must not
call ``Release``. Example: ``GetIDsOfNames`` returns a dispid array freed by
``CoTaskMemFree`` — independent of COM refcounting.

.. list-table::
   :header-rows: 1

   * - Kind
     - Owner
     - ``Release`` allowed?
     - Typical example
   * - Owned pointer
     - Python
     - Yes (in ``__del__``)
     - ``QueryInterface`` result, out-param interface
   * - Borrowed view
     - COM system
     - No
     - vtable temporary, ``_methods_`` in-param

The metaclass distinguishes these via IDL direction attributes: ``[in]`` →
borrowed; ``[out]`` / ``[retval]`` → owned.

[out] Record Ownership
======================

Structures returned via ``[out]`` may contain embedded BSTRs, SAFEARRAYs, or
interface pointers. ctypes copies the raw bytes; ``comtypes``
``__ctypes_from_outparam__`` walks the structure fields and performs
``AddRef`` on contained COM resources. Without this walk, the Python
structure's destruction would leave dangling internal pointers.

atexit Safety Net
=================

Python interpreter shutdown does not guarantee ``__del__`` execution.
``comtypes`` registers an ``atexit`` handler that iterates surviving POINTER
instances and calls ``Release`` explicitly.

.. list-table::
   :header-rows: 1

   * - Phase
     - Action
   * - Normal execution
     - ``__del__`` → ``Release`` on GC collection
   * - ``atexit`` handler
     - Scan remaining instances → ``Release``
   * - Process exit
     - OS reclaims any remaining refcounts (COM server detects process death)

The handler runs once per session, skips remaining releases on exception, and
is a last resort — ``__del__`` normally runs first.


Dynamic Module Generation and Import System Manipulation
********************************************************

``comtypes`` generates Python modules from type libraries and injects them
into the import system so users can ``import comtypes.gen.<name>``.

Direct sys.modules Registration
===============================

``comtypes.client.GetModule`` parses a typelib, generates Python source,
compiles it, and registers the resulting module directly in ``sys.modules``:

1. Create ``types.ModuleType`` with the target ``__name__``.
2. ``compile`` the generated source to a code object.
3. ``exec`` the code object in the module's ``__dict__``.
4. Assign to ``sys.modules[module_name]``.

Subsequent ``import comtypes.gen.<name>`` hits the ``sys.modules`` cache
immediately — no filesystem access.

comtypes.gen.__path__ Extension
===============================

``comtypes.gen`` is a namespace package. On first ``GetModule`` call, the
cache directory is appended to ``comtypes.gen.__path__``. This allows the
import machinery to discover ``.py`` files written to the cache.

.. list-table::
   :header-rows: 1

   * - State
     - ``comtypes.gen.__path__`` contents
   * - Before first ``GetModule``
     - Empty or only comtypes package directory
   * - After first ``GetModule``
     - Cache directory appended
   * - Subsequent calls
     - Idempotent (already present)

``importlib.invalidate_caches()`` is called after extending ``__path__`` so
the import system rescans the directory.

Two-Layer Module Structure
==========================

Generated modules have two layers:

.. list-table::
   :header-rows: 1

   * - Layer
     - Module name
     - Content
     - Generation
   * - Friendly module
     - ``comtypes.gen.<user_name>``
     - Re-exports all interfaces, coclasses, enums, aliases
     - ``GetModule`` generates
   * - GUID wrapper
     - ``comtypes.gen.<IID_string>``
     - Actual class definitions
     - Friendly module imports

The friendly module is a thin façade; real definitions live in GUID-named
modules. This avoids duplicate definitions when multiple typelibs share
types.

In-Memory Generation (gen_dir=None)
===================================

Calling ``GetModule(tlb, gen_dir=None)`` generates modules only in memory:

.. list-table::
   :header-rows: 1

   * - Aspect
     - ``gen_dir`` specified
     - ``gen_dir=None``
   * - File write
     - ``.py`` saved to cache dir
     - None
   * - ``sys.modules`` registration
     - Yes
     - Yes
   * - ``__path__`` extension
     - Yes
     - No
   * - Next access
     - Import from file (cache hit)
     - Re-parse required (memory only)
   * - Use case
     - Normal development
     - Read-only env, throwaway scripts

Cache Directory Resolution
==========================

Priority order for cache location:

1. Explicit ``GetModule`` second argument.
2. ``COMTYPES_CACHE_DIR`` environment variable.
3. Caller module's ``__file__`` directory + ``comtypes_cache``.
4. ``os.getcwd()`` + ``comtypes_cache`` (if no ``__file__``).

``os.makedirs`` creates the directory recursively; on failure, falls back to
in-memory generation.

Timestamp / Version Validation
==============================

Cache files embed the typelib version string and generation timestamp in a
header comment. On load, ``GetModule`` compares the stored version against
the current typelib:

.. list-table::
   :header-rows: 1

   * - Check
     - Match → use cache
     - Mismatch → regenerate
   * - Typelib version string
     - ✓
     - Regenerate
   * - Typelib file mtime (auxiliary)
     - ✓
     - Regenerate
   * - comtypes version (syntax changes)
     - ✓
     - Regenerate

Version string comparison avoids filesystem clock skew issues.

Corruption Fallback and Regeneration
====================================

If ``import`` of a cache file raises ``SyntaxError``, ``AttributeError``, or
``ImportError``, ``comtypes`` deletes the file and re-parses the typelib.
Re-parse failure propagates the original exception. This also handles
disk-full or permission failures during write — the in-memory module keeps
the session functional.

importlib.invalidate_caches() Usage
===================================

After writing a new ``.py`` file to the cache directory, ``comtypes`` calls
``importlib.invalidate_caches()``. Without this, the import system's
directory cache would not see the new file, and ``import
comtypes.gen.<name>`` would raise ``ModuleNotFoundError``. This works with
the ``__path__`` extension to keep import resolution consistent.

Caller Module Directory Resolution
==================================

To determine the cache directory, ``GetModule`` inspects the call stack,
skipping ``comtypes.client`` frames, and reads the first non-comtypes frame's
``__file__``:

.. list-table::
   :header-rows: 1

   * - Caller type
     - ``__file__`` resolution
     - Cache target
   * - Normal ``.py`` module
     - ``inspect`` frame ``__file__``
     - That directory
   * - ``__main__`` script
     - Script path
     - Script directory
   * - IPython / Jupyter
     - No ``__file__``
     - ``os.getcwd()``
   * - ``python -c "..."``
     - No ``__file__``
     - ``os.getcwd()``

Permission Fallback (Admin → User)
==================================

On Windows, if comtypes is installed in ``Program Files`` (admin write), a
regular user cannot write the cache. ``comtypes`` detects this via
``os.access(path, os.W_OK)`` or catching ``PermissionError`` and falls back
to ``os.path.expanduser('~')`` + ``comtypes_cache``. This check runs once at
first ``comtypes.client`` import and is cached for the session.


Post-Hoc Type Modification and Direct C API Operations
******************************************************

To overcome ctypes public API limitations, ``comtypes`` employs internal
mechanisms that mutate existing types and call CPython C APIs directly.
These depend on CPython internals and carry version-compatibility risk.

comtypes.patcher.Patch Decorator
================================

``comtypes.patcher.Patch`` registers a replacement in ctypes's internal type
caches. Applied as a decorator:

.. list-table::
   :header-rows: 1

   * - Target
     - Effect
   * - ``POINTER(SomeInterface)``
     - ctypes returns comtypes's POINTER class instead of its own
   * - Structure type
     - ctypes argument conversion uses comtypes's structure
   * - Function type
     - ctypes return conversion uses comtypes's function type

Without ``Patch``, ctypes's cache and comtypes's metaclass cache diverge,
causing ``from_param`` to return incorrect types.

ctypes Pointer Type Cache Manipulation
======================================

ctypes maintains a ``(type) → POINTER(type)`` dictionary. ``comtypes`` writes
directly to this cache to:

- Insert comtypes POINTER classes so ``POINTER(IUnknown)`` resolves correctly.
- Overwrite existing ctypes-generated POINTER entries with comtypes versions.
- Remove corrupted entries to trigger regeneration (cooperates with cache
  fallback in :ref:`dynamic-module-generation`).

The cache key is the type object's identity. ``com_interface_registry`` is
kept in sync to avoid duplicate POINTER definitions.

Direct CPython C API via ctypes.pythonapi
=========================================

For operations not exposed by ctypes's Python API, ``comtypes`` calls CPython
C functions through ``ctypes.pythonapi``:

.. list-table::
   :header-rows: 1

   * - Operation
     - C API function
     - Use case
   * - Set attribute on type
     - ``PyObject_SetAttrString``
     - Redefine ``__ctypes_from_outparam__`` after type creation
   * - Finalize type
     - ``PyType_Ready``
     - Complete POINTER dual-inheritance setup
   * - Inspect internal dict
     - ``PyObject_GetAttrString`` (``__dict__``)
     - Verify cache consistency

This path is used for ``TYPE_CHECKING`` stub alignment and
``__ctypes_from_outparam__`` redefinition. It is CPython-specific; on
non-CPython (e.g., PyPy) the ``Patch`` mechanism serves as fallback.


.. |comtypes| replace:: ``comtypes``