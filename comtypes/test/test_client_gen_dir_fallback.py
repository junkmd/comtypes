import contextlib
import ctypes
import json
import os
import shutil
import subprocess
import sys
import tempfile
import textwrap
import unittest
from collections.abc import Iterator
from pathlib import Path
from unittest import mock

import comtypes

# The tests in this module need a directory that really rejects file
# creation. They apply an explicit deny ACE for Everyone and skip as a
# class when the probe below shows that the ACE has no effect, which
# can happen under an administrator token.
SKIP_REASON = "an explicit deny ACE does not block file creation here"

SE_FILE_OBJECT = 1
DACL_SECURITY_INFORMATION = 0x00000004
DENY_ACCESS = 3
NO_INHERITANCE = 0
TRUSTEE_IS_SID = 0
TRUSTEE_IS_WELL_KNOWN_GROUP = 5
FILE_ADD_FILE = 0x0002
FILE_ADD_SUBDIRECTORY = 0x0004
EVERYONE_SID = "S-1-1-0"


class _Trustee(ctypes.Structure):
    _fields_ = [
        ("pMultipleTrustee", ctypes.c_void_p),
        ("MultipleTrusteeOperation", ctypes.c_ulong),
        ("TrusteeForm", ctypes.c_ulong),
        ("TrusteeType", ctypes.c_ulong),
        ("ptstrName", ctypes.c_void_p),
    ]


class _ExplicitAccess(ctypes.Structure):
    _fields_ = [
        ("grfAccessPermissions", ctypes.c_ulong),
        ("grfAccessMode", ctypes.c_ulong),
        ("grfInheritance", ctypes.c_ulong),
        ("Trustee", _Trustee),
    ]


_advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
_advapi32.GetNamedSecurityInfoW.argtypes = [
    ctypes.c_wchar_p,
    ctypes.c_int,
    ctypes.c_ulong,
    ctypes.POINTER(ctypes.c_void_p),
    ctypes.POINTER(ctypes.c_void_p),
    ctypes.POINTER(ctypes.c_void_p),
    ctypes.POINTER(ctypes.c_void_p),
    ctypes.POINTER(ctypes.c_void_p),
]
_advapi32.GetNamedSecurityInfoW.restype = ctypes.c_ulong
_advapi32.SetEntriesInAclW.argtypes = [
    ctypes.c_ulong,
    ctypes.POINTER(_ExplicitAccess),
    ctypes.c_void_p,
    ctypes.POINTER(ctypes.c_void_p),
]
_advapi32.SetEntriesInAclW.restype = ctypes.c_ulong
_advapi32.SetNamedSecurityInfoW.argtypes = [
    ctypes.c_wchar_p,
    ctypes.c_int,
    ctypes.c_ulong,
    ctypes.c_void_p,
    ctypes.c_void_p,
    ctypes.c_void_p,
    ctypes.c_void_p,
]
_advapi32.SetNamedSecurityInfoW.restype = ctypes.c_ulong
_advapi32.ConvertStringSidToSidW.argtypes = [
    ctypes.c_wchar_p,
    ctypes.POINTER(ctypes.c_void_p),
]
_advapi32.ConvertStringSidToSidW.restype = ctypes.c_int
_kernel32.LocalFree.argtypes = [ctypes.c_void_p]
_kernel32.LocalFree.restype = ctypes.c_void_p


@contextlib.contextmanager
def _current_dacl(path: Path) -> Iterator[ctypes.c_void_p]:
    """Yields the current `DACL` of `path`."""
    old_dacl = ctypes.c_void_p()
    security_descriptor = ctypes.c_void_p()
    try:
        error = _advapi32.GetNamedSecurityInfoW(
            str(path),
            SE_FILE_OBJECT,
            DACL_SECURITY_INFORMATION,
            None,
            None,
            ctypes.byref(old_dacl),
            None,
            ctypes.byref(security_descriptor),
        )
        if error:
            raise OSError(error, "GetNamedSecurityInfoW failed", str(path))
        # `old_dacl` is owned by `security_descriptor`, so it stays
        # valid until this context manager frees the descriptor.
        yield old_dacl
    finally:
        _kernel32.LocalFree(security_descriptor)


@contextlib.contextmanager
def _everyone_sid() -> Iterator[ctypes.c_void_p]:
    """Yields the `SID` for Everyone."""
    sid = ctypes.c_void_p()
    try:
        if not _advapi32.ConvertStringSidToSidW(EVERYONE_SID, ctypes.byref(sid)):
            raise ctypes.WinError(ctypes.get_last_error())
        yield sid
    finally:
        _kernel32.LocalFree(sid)


@contextlib.contextmanager
def _deny_write_dacl(
    old_dacl: ctypes.c_void_p, sid: ctypes.c_void_p
) -> Iterator[ctypes.c_void_p]:
    """Yields a copy of `old_dacl` with a deny-write entry for `sid`."""
    explicit = _ExplicitAccess(
        FILE_ADD_FILE | FILE_ADD_SUBDIRECTORY,
        DENY_ACCESS,
        NO_INHERITANCE,
        _Trustee(
            None,
            0,
            TRUSTEE_IS_SID,
            TRUSTEE_IS_WELL_KNOWN_GROUP,
            sid,
        ),
    )
    new_dacl = ctypes.c_void_p()
    try:
        error = _advapi32.SetEntriesInAclW(
            1, ctypes.byref(explicit), old_dacl, ctypes.byref(new_dacl)
        )
        if error:
            raise OSError(error, "SetEntriesInAclW failed")
        yield new_dacl
    finally:
        _kernel32.LocalFree(new_dacl)


@contextlib.contextmanager
def deny_write(path: Path) -> Iterator[None]:
    """Yields with `path` rejecting new files and subdirectories."""
    with _current_dacl(path) as old_dacl:
        with _everyone_sid() as sid:
            with _deny_write_dacl(old_dacl, sid) as new_dacl:
                error = _advapi32.SetNamedSecurityInfoW(
                    str(path),
                    SE_FILE_OBJECT,
                    DACL_SECURITY_INFORMATION,
                    None,
                    None,
                    new_dacl,
                    None,
                )
                if error:
                    raise OSError(error, "SetNamedSecurityInfoW failed", str(path))
                try:
                    yield
                finally:
                    # Restore before the surrounding context managers
                    # free `new_dacl`, `sid`, and the descriptor that
                    # owns `old_dacl`, in that order.
                    error = _advapi32.SetNamedSecurityInfoW(
                        str(path),
                        SE_FILE_OBJECT,
                        DACL_SECURITY_INFORMATION,
                        None,
                        None,
                        old_dacl,
                        None,
                    )
                    if error:
                        raise OSError(error, "restoring the DACL failed", str(path))


def _deny_write_is_effective() -> bool:
    """Returns whether a deny ACE blocks file creation in this process."""
    try:
        with tempfile.TemporaryDirectory() as tmp:
            with deny_write(Path(tmp)):
                try:
                    (Path(tmp) / "probe").touch()
                except PermissionError:
                    return True
                return False
    except OSError:
        return False


DENY_WRITE_ACL_EFFECTIVE = _deny_write_is_effective()


def copy_comtypes_package(site: Path) -> Path:
    """Copies the `comtypes` package below `site` and returns its path."""
    package = site / "comtypes"
    shutil.copytree(
        Path(comtypes.__file__).parent,
        package,
        ignore=shutil.ignore_patterns("gen", "__pycache__", "test"),
    )
    return package


@contextlib.contextmanager
def child_env(site: Path, temp_dir: Path) -> Iterator[dict[str, str]]:
    """Yields an environment for a child importing the copied package."""
    with mock.patch.dict(
        os.environ,
        {
            "PYTHONPATH": str(site),
            "PYTHONNOUSERSITE": "1",
            "PYTHONDONTWRITEBYTECODE": "1",
            "TEMP": str(temp_dir),
            "TMP": str(temp_dir),
        },
    ):
        os.environ.pop("TMPDIR", None)
        yield dict(os.environ)


@unittest.skipUnless(DENY_WRITE_ACL_EFFECTIVE, SKIP_REASON)
class TestGenDirFallback(unittest.TestCase):
    def test_fallback_when_gen_cannot_be_created(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            site = root / "site-packages"
            package = copy_comtypes_package(site)
            temp_dir = root / "temp"
            temp_dir.mkdir()
            script = root / "child.py"
            script.write_text(
                textwrap.dedent(
                    """\
                    import json
                    import sys

                    sys.frozen = "console_exe"

                    import comtypes
                    import comtypes.client

                    scripting = comtypes.client.GetModule("scrrun.dll")
                    print(
                        json.dumps(
                            {
                                "comtypes_file": comtypes.__file__,
                                "gen_dir": comtypes.client.gen_dir,
                                "module_file": scripting.__file__,
                                "binary_compare": scripting.BinaryCompare,
                            }
                        )
                    )
                    """
                )
            )
            with deny_write(package), child_env(site, temp_dir) as env:
                result = subprocess.run(
                    [sys.executable, str(script)],
                    cwd=root,
                    env=env,
                    capture_output=True,
                    text=True,
                    timeout=120,
                )
            self.assertEqual(result.returncode, 0, result.stderr)
            report = json.loads(result.stdout)
            self.assertEqual(
                os.path.normcase(str(Path(report["comtypes_file"]).parent)),
                os.path.normcase(str(package)),
            )
            major, minor = sys.version_info[:2]
            expected_gen_dir = (
                temp_dir
                / "comtypes_cache"
                / f"{Path(sys.executable).stem}-{major}{minor}"
            )
            self.assertEqual(
                os.path.normcase(report["gen_dir"]),
                os.path.normcase(str(expected_gen_dir)),
            )
            self.assertEqual(
                os.path.normcase(str(Path(report["module_file"]).parent)),
                os.path.normcase(str(expected_gen_dir)),
            )
            self.assertEqual(report["binary_compare"], 0)
            self.assertFalse((package / "gen").exists())

    def test_gen_dir_none_when_gen_cannot_be_created(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            site = root / "site-packages"
            package = copy_comtypes_package(site)
            temp_dir = root / "temp"
            temp_dir.mkdir()
            script = root / "child.py"
            script.write_text(
                textwrap.dedent(
                    """\
                    import json
                    import sys

                    sys.frozen = "console_exe"

                    import comtypes
                    import comtypes.client

                    comtypes.client.gen_dir = None
                    scripting = comtypes.client.GetModule("scrrun.dll")
                    print(
                        json.dumps(
                            {
                                "comtypes_file": comtypes.__file__,
                                "module_file": scripting.__file__,
                                "binary_compare": scripting.BinaryCompare,
                            }
                        )
                    )
                    """
                )
            )
            with deny_write(package), child_env(site, temp_dir) as env:
                result = subprocess.run(
                    [sys.executable, str(script)],
                    cwd=root,
                    env=env,
                    capture_output=True,
                    text=True,
                    timeout=120,
                )
            self.assertEqual(result.returncode, 0, result.stderr)
            report = json.loads(result.stdout)
            self.assertEqual(
                os.path.normcase(str(Path(report["comtypes_file"]).parent)),
                os.path.normcase(str(package)),
            )
            self.assertEqual(report["module_file"], "<memory>")
            self.assertEqual(report["binary_compare"], 0)
            self.assertFalse((package / "gen").exists())

    def test_import_when_fallback_cannot_be_created(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            site = root / "site-packages"
            package = copy_comtypes_package(site)
            temp_dir = root / "temp"
            # Deny the cache parent instead of `temp_dir` itself, because
            # `tempfile.gettempdir` skips unwritable candidates and would
            # fall through to the real user temp directory.
            cache_parent = temp_dir / "comtypes_cache"
            cache_parent.mkdir(parents=True)
            script = root / "child.py"
            script.write_text(
                textwrap.dedent(
                    """\
                    import json
                    import sys

                    sys.frozen = "console_exe"

                    import comtypes.client

                    print(json.dumps({"gen_dir": comtypes.client.gen_dir}))
                    """
                )
            )
            with (
                deny_write(package),
                deny_write(cache_parent),
                child_env(site, temp_dir) as env,
            ):
                result = subprocess.run(
                    [sys.executable, str(script)],
                    cwd=root,
                    env=env,
                    capture_output=True,
                    text=True,
                    timeout=120,
                )
            self.assertNotEqual(
                result.returncode,
                0,
                "CHARACTERIZATION: importing `comtypes.client` fails when "
                "the fallback cache directory cannot be created; after a "
                "fix, the import is expected to succeed, for example with "
                f"`gen_dir` set to `None`, but it printed {result.stdout!r}",
            )
            self.assertIn(
                "PermissionError",
                result.stderr,
                "CHARACTERIZATION: the import failure is a "
                "`PermissionError` from creating the fallback cache "
                "directory; after a fix, the import is expected to "
                "succeed instead",
            )

    def test_getmodule_when_existing_gen_is_not_writeable(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            site = root / "site-packages"
            package = copy_comtypes_package(site)
            gen = package / "gen"
            gen.mkdir()
            (gen / "__init__.py").touch()
            temp_dir = root / "temp"
            temp_dir.mkdir()
            script = root / "child.py"
            script.write_text(
                textwrap.dedent(
                    """\
                    import json

                    import comtypes
                    import comtypes.client

                    print(
                        json.dumps(
                            {
                                "comtypes_file": comtypes.__file__,
                                "gen_dir": comtypes.client.gen_dir,
                            }
                        ),
                        flush=True,
                    )
                    scripting = comtypes.client.GetModule("scrrun.dll")
                    print(json.dumps({"module_file": scripting.__file__}))
                    """
                )
            )
            with deny_write(gen), child_env(site, temp_dir) as env:
                result = subprocess.run(
                    [sys.executable, str(script)],
                    cwd=root,
                    env=env,
                    capture_output=True,
                    text=True,
                    timeout=120,
                )
            report = json.loads(result.stdout.splitlines()[0])
            self.assertEqual(
                os.path.normcase(str(Path(report["comtypes_file"]).parent)),
                os.path.normcase(str(package)),
            )
            self.assertEqual(
                os.path.normcase(report["gen_dir"]),
                os.path.normcase(str(gen)),
                "CHARACTERIZATION: an existing but unwritable `gen` "
                "directory stays the `gen_dir` because `os.access` does "
                "not see the ACL on Windows; after a fix, `gen_dir` is "
                "expected to point at a writeable fallback directory",
            )
            self.assertNotEqual(
                result.returncode,
                0,
                "CHARACTERIZATION: `GetModule` fails when the existing "
                "`gen` directory is not writeable; after a fix, it is "
                "expected to generate into a fallback directory and "
                f"succeed, but it printed {result.stdout!r}",
            )
            self.assertIn(
                "PermissionError",
                result.stderr,
                "CHARACTERIZATION: the `GetModule` failure is a "
                "`PermissionError` from writing into `gen`; after a fix, "
                "`GetModule` is expected to succeed instead",
            )


if __name__ == "__main__":
    unittest.main()
