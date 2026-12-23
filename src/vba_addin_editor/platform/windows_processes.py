"""Office host process detection via Win32 Toolhelp (plan 8.1). No psutil."""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

_TH32CS_SNAPPROCESS = 0x00000002
_INVALID_HANDLE_VALUE = wt.HANDLE(-1).value


class PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wt.DWORD),
        ("cntUsage", wt.DWORD),
        ("th32ProcessID", wt.DWORD),
        ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
        ("th32ModuleID", wt.DWORD),
        ("cntThreads", wt.DWORD),
        ("th32ParentProcessID", wt.DWORD),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", wt.DWORD),
        ("szExeFile", wt.WCHAR * 260),
    ]


class ProcessEnumerationError(OSError):
    def __init__(self, win32_error: int) -> None:
        super().__init__(f"Windows could not list running processes (Win32 error {win32_error}).")
        self.win32_error = win32_error


_PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
_STILL_ACTIVE = 259


def _has_exited(kernel32, pid: int) -> bool:
    """True only when Windows says the process has ended.

    An exited process stays in the snapshot while another process still holds a
    handle to it (an Office instance a COM add-in kept from unloading cleanly).
    Anything that cannot be queried counts as running, so a failed query never
    lets a save through.
    """
    kernel32.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
    kernel32.OpenProcess.restype = wt.HANDLE
    kernel32.GetExitCodeProcess.argtypes = [wt.HANDLE, ctypes.POINTER(wt.DWORD)]
    kernel32.GetExitCodeProcess.restype = wt.BOOL
    handle = kernel32.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return False
    try:
        code = wt.DWORD()
        if not kernel32.GetExitCodeProcess(handle, ctypes.byref(code)):
            return False
        return code.value != _STILL_ACTIVE
    finally:
        kernel32.CloseHandle(handle)


# Hidden Office processes this program started for itself (platform/office_icons.py):
# they hold no file of the user's, so they never count as "Office is running".
_helpers: set[int] = set()
_starting: dict[str, frozenset[int]] = {}  # exe name -> its processes before ours was started


def add_helper(pid: int) -> None:
    _helpers.add(pid)


def helper_alive(pid: int) -> bool:
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    return pid in _helpers and not _has_exited(kernel32, pid) and _exe_of(pid) is not None


def stop_helper(pid: int) -> None:
    """End a process given to ``add_helper`` (and no other), if it is still there."""
    if pid not in _helpers:
        return
    if helper_alive(pid):
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
        kernel32.OpenProcess.restype = wt.HANDLE
        kernel32.TerminateProcess.argtypes = [wt.HANDLE, wt.UINT]
        kernel32.WaitForSingleObject.argtypes = [wt.HANDLE, wt.DWORD]
        handle = kernel32.OpenProcess(0x0001 | 0x00100000, False, pid)  # TERMINATE | SYNCHRONIZE
        if handle:
            kernel32.TerminateProcess(handle, 0)
            kernel32.WaitForSingleObject(handle, 5000)
            kernel32.CloseHandle(handle)
    _helpers.discard(pid)  # Windows may give the number to another process


@contextmanager
def starting_helper(exe: str) -> Iterator[None]:
    """While COM starts a helper its process id is not known yet: note who was there before."""
    try:
        before = frozenset(pid for pid, name in _processes() if name == exe)
    except ProcessEnumerationError:
        yield
        return
    _starting[exe] = before
    try:
        yield
    finally:
        _starting.pop(exe, None)


def _is_ours(pid: int, name: str) -> bool:
    if pid in _helpers:
        return True
    before = _starting.get(name)
    return before is not None and pid not in before and "-embedding" in _command_line(pid).lower()


def _exe_of(pid: int) -> str | None:
    return next((name for found, name in _processes() if found == pid), None)


def _command_line(pid: int) -> str:
    """The command line of process ``pid``; "" when Windows will not say."""
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    ntdll = ctypes.WinDLL("ntdll")
    kernel32.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
    kernel32.OpenProcess.restype = wt.HANDLE
    query = ntdll.NtQueryInformationProcess
    query.argtypes = [wt.HANDLE, ctypes.c_int, ctypes.c_void_p, wt.ULONG, ctypes.POINTER(wt.ULONG)]
    query.restype = ctypes.c_long
    handle = kernel32.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return ""
    try:
        # ProcessCommandLineInformation: a UNICODE_STRING followed by its text.
        buffer = ctypes.create_string_buffer(8192)
        used = wt.ULONG()
        if query(handle, 60, buffer, len(buffer), ctypes.byref(used)) != 0:
            return ""
        length = int.from_bytes(buffer.raw[:2], "little")
        start = 2 * ctypes.sizeof(ctypes.c_void_p)
        return buffer.raw[start : start + length].decode("utf-16-le", "replace")
    finally:
        kernel32.CloseHandle(handle)


def running_process_names() -> set[str]:
    """Set of executable base names (upper-case) currently running, our own helpers left out.

    Raises ProcessEnumerationError when the snapshot cannot be taken. An empty
    set means no matching processes, not a failed probe.
    """
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    names: set[str] = set()
    for pid, name in _processes():
        if name not in names and not _has_exited(kernel32, pid) and not _is_ours(pid, name):
            names.add(name)
    return names


def _processes() -> list[tuple[int, str]]:
    """(process id, executable base name in upper case) of every process Windows lists."""
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    CreateToolhelp32Snapshot = kernel32.CreateToolhelp32Snapshot
    CreateToolhelp32Snapshot.argtypes = [wt.DWORD, wt.DWORD]
    CreateToolhelp32Snapshot.restype = wt.HANDLE
    Process32FirstW = kernel32.Process32FirstW
    Process32FirstW.argtypes = [wt.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
    Process32FirstW.restype = wt.BOOL
    Process32NextW = kernel32.Process32NextW
    Process32NextW.argtypes = [wt.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
    Process32NextW.restype = wt.BOOL

    snap = CreateToolhelp32Snapshot(_TH32CS_SNAPPROCESS, 0)
    if snap == _INVALID_HANDLE_VALUE:
        raise ProcessEnumerationError(ctypes.get_last_error())
    found: list[tuple[int, str]] = []
    entry = PROCESSENTRY32W()
    entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
    try:
        if Process32FirstW(snap, ctypes.byref(entry)):
            while True:
                found.append((entry.th32ProcessID, entry.szExeFile.upper()))
                if not Process32NextW(snap, ctypes.byref(entry)):
                    break
    finally:
        kernel32.CloseHandle(snap)
    return found


_HOST_PROCESS = {
    ".xlam": "EXCEL.EXE",
    ".ppam": "POWERPNT.EXE",
    ".pptm": "POWERPNT.EXE",
}

_HOST_LABEL = {
    ".xlam": "Excel",
    ".ppam": "PowerPoint",
    ".pptm": "PowerPoint",
}


@dataclass(frozen=True)
class HostProcessProbe:
    corresponding_host_running: bool
    enumeration_failed: bool
    win32_error: int | None = None
    exe_name: str | None = None
    label: str | None = None


def corresponding_host_label(path: Path) -> str:
    return _HOST_LABEL.get(path.suffix.lower(), "Office")


def corresponding_host_exe(path: Path) -> str | None:
    return _HOST_PROCESS.get(path.suffix.lower())


def probe_host_process(path: Path) -> HostProcessProbe:
    """Authoritative host-process probe. Enumeration failure is not 'not running'."""
    target = corresponding_host_exe(path)
    label = corresponding_host_label(path)
    if target is None:
        return HostProcessProbe(
            corresponding_host_running=False,
            enumeration_failed=False,
            label=label,
        )
    try:
        names = running_process_names()
    except ProcessEnumerationError as exc:
        return HostProcessProbe(
            corresponding_host_running=False,
            enumeration_failed=True,
            win32_error=exc.win32_error,
            exe_name=target,
            label=label,
        )
    return HostProcessProbe(
        corresponding_host_running=target in names,
        enumeration_failed=False,
        exe_name=target,
        label=label,
    )


def host_process_running(path: Path) -> bool:
    """True when the corresponding Office host for this file is running.

    If process enumeration fails, this returns True (fail closed for callers
    that only consume a boolean). Prefer probe_host_process for diagnostics.
    """
    probe = probe_host_process(path)
    return probe.corresponding_host_running or probe.enumeration_failed
