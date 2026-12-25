# Windows' own "Select folder" window, opened by the tool instead of by the page: Edge asks
# "Upload N files to this site?" on every folder picked through a web page, and that cannot be turned off.
import os, ctypes, threading, uuid
from ctypes import wintypes as W

LOCK = threading.Lock()                 # one window at a time
MAX_FILES = 3000                        # a whole drive picked by mistake

def _guid(s): return (ctypes.c_byte * 16).from_buffer_copy(uuid.UUID(s).bytes_le)

def _call(obj, slot, *args, types=()):
    """Method number `slot` of a COM object; returns its HRESULT."""
    vt = ctypes.cast(obj, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
    f = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, *types)(vt[slot])
    return f(obj, *args)

def _release(obj):
    if obj: _call(obj, 2)

def ask_folder(owner=0, title="Chọn thư mục"):
    """Path of the folder picked, "" when closed without picking. Raises OSError when the window cannot open."""
    ole = ctypes.windll.ole32
    try:                                # sharp text on a scaled screen; Windows 10 1607 and later
        f = ctypes.windll.user32.SetThreadDpiAwarenessContext; f.restype = ctypes.c_void_p; f.argtypes = [ctypes.c_void_p]
        f(ctypes.c_void_p(-4))
    except Exception: pass
    hr = ole.CoInitializeEx(None, 2)                                          # apartment thread
    if hr < 0: raise OSError("CoInitializeEx 0x%08X" % (hr & 0xFFFFFFFF))
    dlg, item, name = ctypes.c_void_p(), ctypes.c_void_p(), ctypes.c_wchar_p()
    def ok(hr, what):
        if hr < 0: raise OSError("%s 0x%08X" % (what, hr & 0xFFFFFFFF))
    try:
        ok(ole.CoCreateInstance(_guid("DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7"), None, 1,
                                _guid("D57C7288-D4AD-4768-BE02-9D969532D960"), ctypes.byref(dlg)), "FileOpenDialog")
        opt = W.DWORD()
        ok(_call(dlg, 10, ctypes.byref(opt), types=(ctypes.c_void_p,)), "GetOptions")
        ok(_call(dlg, 9, opt.value | 0x20 | 0x40, types=(W.DWORD,)), "SetOptions")   # folders, file system only
        _call(dlg, 17, title, types=(ctypes.c_wchar_p,))
        hr = _call(dlg, 3, owner or None, types=(ctypes.c_void_p,))           # Show: waits for the user
        if hr & 0xFFFFFFFF == 0x800704C7: return ""                           # closed without picking
        ok(hr, "Show")
        ok(_call(dlg, 20, ctypes.byref(item), types=(ctypes.c_void_p,)), "GetResult")
        ok(_call(item, 5, 0x80058000, ctypes.byref(name), types=(W.DWORD, ctypes.c_void_p)), "GetDisplayName")
        return name.value or ""
    finally:
        if name: ole.CoTaskMemFree(name)
        _release(item); _release(dlg)
        ole.CoUninitialize()

def files_of(folder):
    """[(full path, "Folder/sub/x.pdf")], the same paths the browser gives; None when there are too many."""
    top = os.path.basename(os.path.normpath(folder)) or folder[:1]
    out = []
    for base, dirs, files in os.walk(folder):
        dirs.sort()
        rel = os.path.relpath(base, folder).replace("\\", "/")
        for f in sorted(files):
            out.append((os.path.join(base, f), "/".join(x for x in (top, "" if rel == "." else rel, f) if x)))
        if len(out) > MAX_FILES: return None
    return out
