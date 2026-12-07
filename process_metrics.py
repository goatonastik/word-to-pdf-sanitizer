"""Best-effort process telemetry and scheduling, never conversion criteria."""
import os

def metrics():
    if os.name!='nt':return {}
    try:
        import ctypes
        from ctypes import wintypes
        class Memory(ctypes.Structure):
            _fields_=[('cb',wintypes.DWORD),('faults',wintypes.DWORD)]+[(name,ctypes.c_size_t) for name in ('peak_working','working','peak_paged','paged','peak_nonpaged','nonpaged','pagefile','peak_pagefile','private')]
        kernel=ctypes.WinDLL('kernel32',use_last_error=True);psapi=ctypes.WinDLL('psapi',use_last_error=True)
        kernel.GetCurrentProcess.restype=wintypes.HANDLE
        psapi.GetProcessMemoryInfo.argtypes=[wintypes.HANDLE,ctypes.POINTER(Memory),wintypes.DWORD]
        kernel.GetProcessHandleCount.argtypes=[wintypes.HANDLE,ctypes.POINTER(wintypes.DWORD)]
        handle=kernel.GetCurrentProcess();value=Memory();value.cb=ctypes.sizeof(value);count=wintypes.DWORD()
        if not psapi.GetProcessMemoryInfo(handle,ctypes.byref(value),value.cb):return {}
        kernel.GetProcessHandleCount(handle,ctypes.byref(count))
        return dict(pid=os.getpid(),private_bytes=value.private,working_bytes=value.working,handles=count.value)
    except (OSError,AttributeError):return {}

def set_priority(priority):
    if os.name!='nt' or priority!='belowNormal':return
    import ctypes
    from ctypes import wintypes
    kernel=ctypes.WinDLL('kernel32',use_last_error=True);kernel.GetCurrentProcess.restype=wintypes.HANDLE
    kernel.SetPriorityClass.argtypes=[wintypes.HANDLE,wintypes.DWORD]
    kernel.SetPriorityClass(kernel.GetCurrentProcess(),0x4000)
