"""Process resource measurement (standard library only)."""
from __future__ import annotations

import functools as _functools
import gc as _gc
import sys
import threading as _threading
from contextlib import contextmanager as _contextmanager


def peak_rss_mb() -> float:
    """Peak resident memory of this process in MiB (NaN when the platform does not report it)."""
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes

        class PMC(ctypes.Structure):
            _fields_ = [("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD),
                        ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
                        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
                        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t), ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                        ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t)]
        pmc = PMC()
        pmc.cb = ctypes.sizeof(PMC)
        k32, psapi = ctypes.windll.kernel32, ctypes.windll.psapi
        k32.GetCurrentProcess.restype = wintypes.HANDLE
        psapi.GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.POINTER(PMC), wintypes.DWORD]
        if not psapi.GetProcessMemoryInfo(k32.GetCurrentProcess(), ctypes.byref(pmc), pmc.cb):
            return float("nan")
        return pmc.PeakWorkingSetSize / 2**20
    try:
        import resource
    except ImportError:
        return float("nan")
    r = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    return r / 2**20 if sys.platform == "darwin" else r / 1024


# --- cyclic garbage collection during bulk work ------------------------------------------------------------
# A million-cell workbook keeps millions of container objects alive for a whole call (blueprint records, cell
# models, input rows). CPython's full collections rescan all of them each time: about 20 s of a 60 s plan.
# Inside a public API call, `retain()` moves what is alive into the permanent generation, which collections
# skip; the outermost call unfreezes on exit, so nothing stays exempt afterwards. Objects are still freed by
# reference counting as usual; only cyclic garbage alive at a `retain()` waits until the call returns.
# Left alone when the permanent generation is not empty at the start of the call or the collector is disabled:
# unfreeze() cannot be selective, so the scope only manages a permanent generation it found empty. A host using
# gc.freeze() is therefore never disturbed. On CPython 3.12 the interpreter and its full collections put objects
# there themselves (measured: a few hundred at start-up, again after gc.collect()), so the scope rarely engages.

_gc_lock = _threading.Lock()
_gc_depth = 0
_gc_owned = False


@_contextmanager
def bulk_phase():
    global _gc_depth, _gc_owned
    with _gc_lock:
        if _gc_depth == 0:
            _gc_owned = _gc.isenabled() and _gc.get_freeze_count() == 0
        _gc_depth += 1
    try:
        yield
    finally:
        with _gc_lock:
            _gc_depth -= 1
            if _gc_depth == 0 and _gc_owned:
                _gc.unfreeze()
                _gc_owned = False


def bulk(fn):
    """Decorator: run a public API call as a bulk phase."""
    @_functools.wraps(fn)
    def wrapper(*a, **kw):
        with bulk_phase():
            return fn(*a, **kw)
    return wrapper


def retain() -> None:
    """Large long-lived structures were just built: stop rescanning them for the rest of this call."""
    with _gc_lock:
        if _gc_depth and _gc_owned:
            _gc.freeze()


@_contextmanager
def building():
    """Build a large long-lived structure: no cyclic collections while it grows (each would rescan everything
    built so far), then retain it. Only for builders that create no significant cyclic garbage."""
    with _gc_lock:
        pause = _gc_depth > 0 and _gc_owned and _gc.isenabled()
        if pause:
            _gc.disable()
    try:
        yield
    finally:
        if pause:
            _gc.enable()
    retain()
