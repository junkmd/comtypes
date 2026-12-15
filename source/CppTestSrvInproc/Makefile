# Builds the in-process COM test server DLL.
# Call with: nmake /f Makefile
# The DLL bitness follows the MSVC environment, so build it with
# the same architecture as the Python that will load it.
!MESSAGE Building in-process test server.

CPP_FLAGS = /c /MTd /Zi /Od /D_DEBUG /DUNICODE /EHsc /W3
DLL_LINK_FLAGS = /DEBUG /DLL /NODEFAULTLIB:LIBCMT
LIBS = kernel32.lib uuid.lib advapi32.lib ole32.lib oleaut32.lib gdi32.lib user32.lib

all : cpp_test_srv_inproc.dll

InprocServer.obj : InprocServer.cpp InprocPersistTest.h InprocViewObjectTest.h
	cl $(CPP_FLAGS) InprocServer.cpp

InprocPersistTest.obj : InprocPersistTest.cpp InprocPersistTest.h
	cl $(CPP_FLAGS) InprocPersistTest.cpp

InprocViewObjectTest.obj : InprocViewObjectTest.cpp InprocViewObjectTest.h
	cl $(CPP_FLAGS) InprocViewObjectTest.cpp

cpp_test_srv_inproc.dll : InprocServer.obj InprocPersistTest.obj InprocViewObjectTest.obj CppTestSrvInproc.def
	link $(DLL_LINK_FLAGS) /DEF:CppTestSrvInproc.def \
		/OUT:cpp_test_srv_inproc.dll \
		InprocServer.obj InprocPersistTest.obj InprocViewObjectTest.obj \
		libcmtd.lib libcpmtd.lib $(LIBS)
