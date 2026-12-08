####################################
COM Binding Models in ``comtypes``
####################################

``comtypes`` supports both of COM's method invocation pathways and represents
them as declaration lists on interface classes. A metaclass consumes these
declarations to produce callable Python classes.

.. contents::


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

Example
-------

.. code-block:: python

   from comtypes import IUnknown, COMMETHOD, HRESULT
   from ctypes import c_int

   class IMyInterface(IUnknown):
       _iid_ = GUID("{...}")
       _methods_ = [
           COMMETHOD([], HRESULT, "Add",
                     (['in'], c_int, "a"),
                     (['in'], c_int, "b"),
                     (['out', 'retval'], POINTER(c_int), "result")),
       ]

The metaclass generates a Python method ``Add(self, a, b)`` that calls the
vtable function pointer directly, checks the ``HRESULT``, and returns the
output parameter.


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

Example
-------

.. code-block:: python

   from comtypes import IDispatch, DISPMETHOD, DISPPROPERTY, HRESULT
   from ctypes import c_int, c_wchar_p

   class IDispatchExample(IDispatch):
       _iid_ = GUID("{...}")
       _disp_methods_ = [
           DISPMETHOD([dispid(1)], HRESULT, "Method1",
                      (['in'], c_int, "arg")),
           DISPPROPERTY([dispid(2)], c_wchar_p, "Name"),
       ]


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

Example
-------

.. code-block:: python

   from comtypes import IUnknown, COMMETHOD, HRESULT, dispid
   from ctypes import c_int

   class IDualExample(IUnknown):
       _iid_ = GUID("{...}")
       _methods_ = [
           COMMETHOD([dispid(1)], HRESULT, "DualMethod",
                     (['in'], c_int, "arg"),
                     (['out', 'retval'], POINTER(c_int), "result")),
       ]
       # No _disp_methods_ — dispid is embedded in COMMETHOD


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


lazybind Pathway Details
========================

The ``lazybind`` module (``comtypes.client.lazybind``) uses ``ITypeComp.Bind``
to resolve names to ``dispid`` and obtain type descriptions. This provides
rich type information for argument conversion.

.. code-block:: python

   from comtypes.client import CreateObject, lazybind

   # Explicit dynamic dispatch
   obj = CreateObject("Some.ProgID", dynamic=True)
   # Or wrap an existing pointer
   disp = lazybind.Dispatch(existing_pointer)

   # First call: ITypeComp.Bind resolves name → dispid + type info
   # Subsequent calls: cached dispid, direct Invoke
   result = disp.SomeMethod(42)

The cache is stored on the wrapper instance in ``_tdesc``, keyed by
``(name, invkind)``. The ``invkind`` distinguishes method calls
(``DISPATCH_METHOD``), property gets (``DISPATCH_PROPERTYGET``), and property
puts (``DISPATCH_PROPERTYPUT`` / ``DISPATCH_PROPERTYPUTREF``).


Fully Dynamic Pathway Details
=============================

The ``dynamic`` module (``comtypes.client.dynamic``) is the fallback when no
type information is available. It uses only ``GetIDsOfNames`` and ``Invoke``.

.. code-block:: python

   from comtypes.client import dynamic

   disp = dynamic.Dispatch(obj)  # Falls back to this if GetTypeInfo fails
   result = disp.SomeMethod(42)  # GetIDsOfNames called on first use

The cache is stored in ``_ids`` mapping ``name → dispid``. No type information
is cached; all arguments are packed into ``VARIANT`` arrays for ``Invoke``.
This pathway is slower but works with any ``IDispatch`` implementation.


.. |comtypes| replace:: ``comtypes``