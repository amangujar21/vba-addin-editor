"""Read Office's own icons (imageMso) as pixels, exactly as Office draws them.

Office hands out an icon only inside its own process: ``GetImageMso`` returns a
GDI bitmap that cannot be passed to another one. So a private, hidden Excel
opens a small add-in whose one function returns the bitmaps' bytes. It is never
the Excel the user works in, it loads nothing of theirs, and it is gone again
within seconds. Excel knows PowerPoint's icon names too.

The add-in must never raise an error, not even one it handles: with "Break on
All Errors" set in the VBA editor's options (a user setting) Excel would stop
in an invisible dialog. Unknown names are therefore sorted out from here first.
"""

from __future__ import annotations

import threading
import time
from collections.abc import Callable, Iterable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from vba_addin_editor.platform import windows_processes as wp

EXE = "EXCEL.EXE"
TIME_LIMIT = 60.0  # seconds one reading may take before its Excel is stopped
QUIT_WAIT = 4.0  # COM add-ins can keep an Excel that has quit from ending
_INVALID_ARGUMENT = -2147024809  # E_INVALIDARG: there is no such icon

HELPER_CODE = """Option Explicit

Private Type BitmapInfo
    Size As Long
    Width As Long
    Height As Long
    Planes As Integer
    BitCount As Integer
    Compression As Long
    ImageSize As Long
    XPels As Long
    YPels As Long
    Used As Long
    Important As Long
    Colors(3) As Long
End Type

Private Declare PtrSafe Function GetDC Lib "user32" (ByVal window As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal window As LongPtr, ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function GetDIBits Lib "gdi32" (ByVal dc As LongPtr, ByVal bitmap As LongPtr, ByVal first As Long, ByVal lines As Long, bits As Any, info As BitmapInfo, ByVal usage As Long) As Long

Public Function ReadIcons(ByVal names As Variant, ByVal edge As Long) As Variant
    Dim found() As Variant, i As Long
    ReDim found(LBound(names) To UBound(names))
    For i = LBound(names) To UBound(names)
        found(i) = ReadIcon(CStr(names(i)), edge)
    Next
    ReadIcons = found
End Function

Private Function ReadIcon(ByVal iconName As String, ByVal edge As Long) As Variant
    Dim picture As Object, dc As LongPtr, info As BitmapInfo, bits() As Byte
    Set picture = Application.CommandBars.GetImageMso(iconName, edge, edge)
    info.Size = 40
    info.Width = edge
    info.Height = -edge
    info.Planes = 1
    info.BitCount = 32
    ReDim bits(0 To edge * edge * 4 - 1)
    dc = GetDC(0)
    If GetDIBits(dc, picture.Handle, 0, edge, bits(0), info, 0) > 0 Then ReadIcon = bits
    ReleaseDC 0, dc
End Function
"""


class IconReadError(Exception):
    """Office's icons could not be read; the message is for the user."""


@dataclass
class IconBits:
    """What one reading found: pixels are top-down BGRA with straight alpha."""

    pixels: dict[tuple[str, int], bytes] = field(default_factory=dict)  # (name, edge) -> bytes
    unknown: set[str] = field(default_factory=set)  # names Office has no icon for


def excel_path() -> Path | None:
    """Where Excel is installed (None: it is not)."""
    try:
        import winreg

        key = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{EXE}"
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key) as handle:
            path = Path(str(winreg.QueryValue(handle, None)).strip('"'))
    except (ImportError, OSError):
        return None
    return path if path.is_file() else None


def read_icons(
    names: Iterable[str],
    edges: Iterable[int],
    write_helper: Callable[[Path, str], object],
    folder: Path,
    *,
    cancelled: threading.Event | None = None,
) -> IconBits:
    """The icons ``names`` at each size of ``edges`` (pixels), from an Excel started for it.

    ``write_helper(path, code)`` writes an add-in holding ``code``; ``folder`` is
    an empty one to put it in. Runs on a worker thread.
    """
    wanted, sizes = sorted(set(names)), sorted(set(edges))
    try:
        import pythoncom
        import win32com.client
        import win32process
    except ImportError as exc:  # pragma: no cover - pywin32 is a declared dependency
        raise IconReadError("Reading Office's icons needs the pywin32 package.") from exc
    stop = cancelled or threading.Event()
    helper = folder / "vbaae-icons.xlam"
    write_helper(helper, HELPER_CODE)
    result = IconBits()
    app: Any = None
    pid = 0
    pythoncom.CoInitialize()
    with wp.starting_helper(EXE):  # it does not count as the user's Excel
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            pid = win32process.GetWindowThreadProcessId(int(app.Hwnd))[1]
            wp.add_helper(pid)
        except Exception as exc:
            app = None
            pythoncom.CoUninitialize()
            raise IconReadError("Excel could not be started to read its icons.") from exc
    guard = threading.Timer(TIME_LIMIT, wp.stop_helper, args=(pid,))
    guard.daemon = True
    guard.start()
    try:
        if stop.is_set():
            return result
        app.DisplayAlerts = False
        app.AutomationSecurity = 1  # msoAutomationSecurityLow, for this Excel only
        book = app.Workbooks.Open(str(helper), 0, True)
        known = [name for name in wanted if _known(app, name)]
        result.unknown.update(set(wanted) - set(known))
        for edge in sizes:
            if stop.is_set() or not known:
                break
            found = app.Run(f"'{book.Name}'!ReadIcons", known, edge)
            for name, bits in zip(known, found, strict=True):
                if bits is not None and len(bits) == edge * edge * 4:
                    result.pixels[name, edge] = bytes(bits)
        book.Close(False)
        return result
    except Exception as exc:
        raise IconReadError("Excel did not hand over its icons.") from exc
    finally:
        try:
            app.Quit()
        except Exception:  # noqa: BLE001, S110 - stopped below
            pass
        book = app = None
        pythoncom.CoUninitialize()
        deadline = time.monotonic() + (0 if stop.is_set() else QUIT_WAIT)
        while wp.helper_alive(pid) and time.monotonic() < deadline:
            time.sleep(0.1)
        wp.stop_helper(pid)
        guard.cancel()


def _known(app: Any, name: str) -> bool:
    """Whether Office has the icon: it refuses an unknown name, and cannot pass a known one here."""
    try:
        app.CommandBars.GetImageMso(name, 16, 16)
    except Exception as exc:  # noqa: BLE001 - pywintypes.com_error
        args = getattr(exc, "args", ())
        detail = args[2] if len(args) > 2 and args[2] else None
        code = detail[5] if detail else (args[0] if args else None)
        return code != _INVALID_ARGUMENT
    return True
