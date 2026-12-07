"""Windows named-mutex guard to prevent duplicate dashboard instances."""

from __future__ import annotations

import ctypes


_ERROR_ALREADY_EXISTS = 183
_MUTEX_HANDLE: int | None = None


def acquire_single_instance(name: str = r"Local\CyfixTurtlleDashboard") -> bool:
    """Return True for the first process; later launches must exit."""
    global _MUTEX_HANDLE
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    create_mutex = kernel32.CreateMutexW
    create_mutex.argtypes = (ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p)
    create_mutex.restype = ctypes.c_void_p
    close_handle = kernel32.CloseHandle
    close_handle.argtypes = (ctypes.c_void_p,)
    close_handle.restype = ctypes.c_bool

    ctypes.set_last_error(0)
    handle = create_mutex(None, False, name)
    if not handle:
        raise ctypes.WinError(ctypes.get_last_error())
    if ctypes.get_last_error() == _ERROR_ALREADY_EXISTS:
        close_handle(handle)
        return False
    _MUTEX_HANDLE = handle  # Keep the handle alive for the whole application lifetime.
    return True
