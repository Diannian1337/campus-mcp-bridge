"""Windows Unicode shortcut creation and read-back through IShellLinkW."""
import ctypes
from ctypes import wintypes as w
from pathlib import Path
import uuid


class GUID(ctypes.Structure):
    _fields_ = [("Data1", w.DWORD), ("Data2", w.WORD), ("Data3", w.WORD), ("Data4", ctypes.c_ubyte * 8)]

    def __init__(self, text):
        super().__init__()
        ctypes.memmove(ctypes.byref(self), uuid.UUID(text).bytes_le, 16)


CLSID_SHELL_LINK = GUID("00021401-0000-0000-C000-000000000046")
IID_SHELL_LINK_W = GUID("000214F9-0000-0000-C000-000000000046")
IID_PERSIST_FILE = GUID("0000010B-0000-0000-C000-000000000046")
HRESULT = ctypes.c_long


def _call(pointer, index, *types):
    table = ctypes.cast(pointer, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
    return ctypes.WINFUNCTYPE(HRESULT, ctypes.c_void_p, *types)(table[index])


def _check(result, operation):
    if result < 0:
        raise OSError(f"{operation} failed: HRESULT 0x{result & 0xffffffff:08X}")


def _create_link():
    ole = ctypes.WinDLL("ole32", use_last_error=True)
    ole.CoInitializeEx.argtypes = [ctypes.c_void_p, w.DWORD]
    ole.CoInitializeEx.restype = HRESULT
    ole.CoCreateInstance.argtypes = [
        ctypes.POINTER(GUID),
        ctypes.c_void_p,
        w.DWORD,
        ctypes.POINTER(GUID),
        ctypes.POINTER(ctypes.c_void_p),
    ]
    ole.CoCreateInstance.restype = HRESULT
    ole.CoUninitialize.argtypes = []
    result = ole.CoInitializeEx(None, 2)
    initialized = result in (0, 1)
    if result < 0 and (result & 0xffffffff) != 0x80010106:
        _check(result, "CoInitializeEx")
    link = ctypes.c_void_p()
    persist = ctypes.c_void_p()
    try:
        _check(
            ole.CoCreateInstance(
                ctypes.byref(CLSID_SHELL_LINK),
                None,
                1,
                ctypes.byref(IID_SHELL_LINK_W),
                ctypes.byref(link),
            ),
            "CoCreateInstance",
        )
        _check(
            _call(link, 0, ctypes.POINTER(GUID), ctypes.POINTER(ctypes.c_void_p))(
                link, ctypes.byref(IID_PERSIST_FILE), ctypes.byref(persist)
            ),
            "QueryInterface IPersistFile",
        )
        return ole, initialized, link, persist
    except Exception:
        if persist.value:
            _call(persist, 2)(persist)
        if link.value:
            _call(link, 2)(link)
        if initialized:
            ole.CoUninitialize()
        raise


def create_shortcut(path, executable, working_directory, arguments="--daemon"):
    path, executable, working_directory = map(
        lambda value: str(Path(value).resolve()), (path, executable, working_directory)
    )
    if not Path(executable).is_file():
        raise FileNotFoundError(executable)
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    ole, initialized, link, persist = _create_link()
    try:
        _check(_call(link, 20, w.LPCWSTR)(link, executable), "IShellLinkW.SetPath")
        _check(_call(link, 9, w.LPCWSTR)(link, working_directory), "IShellLinkW.SetWorkingDirectory")
        _check(_call(link, 11, w.LPCWSTR)(link, arguments), "IShellLinkW.SetArguments")
        _check(_call(link, 7, w.LPCWSTR)(link, "Outlook local mail synchronization"), "IShellLinkW.SetDescription")
        _check(_call(link, 15, ctypes.c_int)(link, 7), "IShellLinkW.SetShowCmd")
        _check(_call(persist, 6, w.LPCWSTR, w.BOOL)(persist, path, True), "IPersistFile.Save")
    finally:
        _call(persist, 2)(persist)
        _call(link, 2)(link)
        if initialized:
            ole.CoUninitialize()


def read_shortcut(path):
    ole, initialized, link, persist = _create_link()
    try:
        _check(_call(persist, 5, w.LPCWSTR, w.DWORD)(persist, str(Path(path).resolve()), 0), "IPersistFile.Load")
        target, cwd, arguments = (ctypes.create_unicode_buffer(32768) for _ in range(3))
        _check(_call(link, 3, w.LPWSTR, ctypes.c_int, ctypes.c_void_p, w.DWORD)(link, target, len(target), None, 4), "IShellLinkW.GetPath")
        _check(_call(link, 8, w.LPWSTR, ctypes.c_int)(link, cwd, len(cwd)), "IShellLinkW.GetWorkingDirectory")
        _check(_call(link, 10, w.LPWSTR, ctypes.c_int)(link, arguments, len(arguments)), "IShellLinkW.GetArguments")
        return {"target": target.value, "working_directory": cwd.value, "arguments": arguments.value}
    finally:
        _call(persist, 2)(persist)
        _call(link, 2)(link)
        if initialized:
            ole.CoUninitialize()
