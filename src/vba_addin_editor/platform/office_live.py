"""Live reload: save an add-in while Excel or PowerPoint has it loaded.

Office keeps a loaded add-in open with a sharing lock, so the file cannot be
replaced while it is loaded. Office also builds an add-in's ribbon only when
it loads it, so new buttons need a reload anyway. ``HostSwap`` therefore
closes just this add-in in the running Office, lets the save commit, and
loads it again. Nothing else in Office is touched: other workbooks,
presentations and add-ins stay open.

This is the only module that talks to Office. It uses COM late binding
through pywin32 (imported lazily; without it ``available()`` is False and
saves behave as before: close Office first).

- Excel: an open workbook registers its full path in the Running Object
  Table, so the instance holding the file is found by path even with several
  Excel instances open. Unload = ``Auto_Close`` + ``Workbook.Close(False)``;
  reload = ``Workbooks.Open`` + ``Auto_Open``, which is what Excel runs when it
  loads an add-in at startup. Closing an installed add-in's workbook does not
  uninstall it.
- PowerPoint (one instance): a ``.ppam`` stays locked after
  ``AddIn.Loaded = False`` until it is removed from ``AddIns``, so unload =
  unload + remove and reload = add + load, restoring ``Registered`` and
  ``AutoLoad``. A ``.pptm`` is closed and opened again with a window.

COM objects belong to the thread that made them: create, use and drop a
``HostSwap`` on one thread (the save worker); ``locate`` is self-contained.
An Excel add-in can also be updated in place (``services.live_patch`` plans it).
``reload`` then loads it *primed*: read-only, which leaves its file unlocked,
and from a copy whose ribbon is hidden, which is at the add-in's path only
while Excel opens it. A small overlay add-in shows the ribbon instead.
``apply_patch`` later changes the code through the VBA object model and the
ribbon by opening the next overlay. Worksheets are copied from a workbook
opened for a moment, for which Excel has to treat the add-in as a workbook.

Never call ``GetObject(path)`` with a path that might not be open: it would
start Office and open the file. The ROT is searched instead.
"""

from __future__ import annotations

import contextlib
import glob
import os
import re
import tempfile
import time
import zipfile
from collections.abc import Callable, Iterator
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import TYPE_CHECKING, Any
from xml.sax.saxutils import quoteattr, unescape

from vba_addin_editor.platform import paths
from vba_addin_editor.platform import windows_file_ops as wfo

if TYPE_CHECKING:
    from vba_addin_editor.domain.document import LibraryReference
    from vba_addin_editor.services.live_patch import LivePatch, ModulePatch
    from vba_addin_editor.services.live_sheets import SheetPatch

EXCEL = "excel"
POWERPOINT = "powerpoint"

_HOST_OF = {".xlam": EXCEL, ".ppam": POWERPOINT, ".pptm": POWERPOINT}
_LABEL = {EXCEL: "Excel", POWERPOINT: "PowerPoint"}

# Office refuses calls while a cell is being edited or a modal dialog is up.
_RPC_E_CALL_REJECTED = -2147418111
_RPC_E_SERVERCALL_RETRYLATER = -2147417846
_BUSY = frozenset({_RPC_E_CALL_REJECTED, _RPC_E_SERVERCALL_RETRYLATER})
BUSY_WAIT_SECONDS = 15.0

_XL_AUTO_OPEN = 1
_XL_AUTO_CLOSE = 2
_XL_CALCULATION_MANUAL = -4135
_XL_FORMULAS = -4123
_MSO_GROUP = 6

# A custom XML part marks the workbook a primed load made (in memory only).
_MARKER_NS = "urn:vbaae:live-marker"

# Why the loaded add-in is not primed now (``HostSwap.prime_refusal``).
NOT_NOW = "not now"
NEVER = "never"  # Excel does not let the editor change this add-in's code
_HOLD_KIND = "live-hold"
_HOLD_MIN_AGE_SECONDS = 120.0


class LiveHostError(Exception):
    """Office could not close or reopen the add-in; the message is for the user."""


def available() -> bool:
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except ImportError:
        return False
    return True


def host_of(path: Path) -> str | None:
    return _HOST_OF.get(path.suffix.lower())


@dataclass(frozen=True)
class LiveState:
    """Where ``path`` is loaded, as plain data (safe to hand to the Tk thread)."""

    host: str | None  # EXCEL / POWERPOINT, None for other files
    loaded: bool
    unsaved: bool = False  # Office holds changes to it that were never saved
    error: str | None = None  # COM failed: nothing can be said about the file

    @property
    def label(self) -> str:
        return _LABEL.get(self.host or "", "Office")


def _same(a: str, b: Path) -> bool:
    try:
        return Path(a).resolve() == b.resolve() or a.casefold() == str(b).casefold()
    except OSError:
        return a.casefold() == str(b).casefold()


def _com_error_code(exc: BaseException) -> int | None:
    code = getattr(exc, "hresult", None)
    if code is None and getattr(exc, "args", None):
        code = exc.args[0]
    return code if isinstance(code, int) else None


def _retry(call: Callable[[], Any], *, what: str, label: str, wait: float = BUSY_WAIT_SECONDS) -> Any:
    """Run one COM call, retrying while Office says it is busy."""
    import pywintypes

    deadline = time.monotonic() + wait
    while True:
        try:
            return call()
        except pywintypes.com_error as exc:
            if _com_error_code(exc) in _BUSY and time.monotonic() < deadline:
                time.sleep(0.25)
                continue
            if _com_error_code(exc) in _BUSY:
                raise LiveHostError(
                    f"{label} is busy (a cell is being edited or a dialog is open), "
                    f"so it could not {what}."
                ) from exc
            raise LiveHostError(f"{label} could not {what}: {_describe(exc)}") from exc


def _describe(exc: BaseException) -> str:
    args = getattr(exc, "args", ())
    # pywintypes.com_error: (hresult, text, (wcode, source, description, ...), argerr)
    if len(args) >= 3 and isinstance(args[2], tuple) and len(args[2]) >= 3 and args[2][2]:
        return str(args[2][2]).strip()
    if len(args) >= 2 and args[1]:
        return str(args[1])
    return str(exc)


def _dispatch(obj: Any) -> Any:
    import pythoncom
    import win32com.client.dynamic as dyn

    return dyn.Dispatch(obj.QueryInterface(pythoncom.IID_IDispatch))


class _Pause:
    """Hold off Excel's background error checking while the editor talks to it.

    Excel checks the formulas on screen again when a workbook or add-in opens,
    the user scrolls or a cell changes, and lets in one call per few cells
    meanwhile: up to 2 s each, for 17 s, with a screen of ``SUMIFS`` over a
    million rows. It does not check while ``Application.Interactive`` is False
    (the user's option for the check stays as it is) and goes on afterwards.

    ``begin`` therefore comes before any other call, and by dispatch ids: late
    binding looks names up in Excel, which costs several calls more.
    """

    _APPLICATION = 148
    _INTERACTIVE = 361

    def __init__(self) -> None:
        self._app: Any = None  # set while Excel is held
        self.was_interactive = True  # False: another program or macro holds Excel

    def begin(self, book: Any) -> None:
        """``book``: the workbook's bare IDispatch. Best effort: without it calls are only slower."""
        import pythoncom

        if self._app is not None:
            return
        try:
            app = book.Invoke(self._APPLICATION, 0, pythoncom.DISPATCH_PROPERTYGET, 1)
            before = app.Invoke(self._INTERACTIVE, 0, pythoncom.DISPATCH_PROPERTYGET, 1)
            self.was_interactive = before is not False
            if before is True:
                self._app = app  # first: a call that fails half way is undone too
                app.Invoke(self._INTERACTIVE, 0, pythoncom.DISPATCH_PROPERTYPUT, 0, False)
        except Exception:  # noqa: BLE001, S110 - busy, or not Excel
            pass

    def end(self) -> None:
        """Give Excel back to the user; it would ignore the keyboard and mouse otherwise."""
        import pythoncom

        app, self._app = self._app, None
        if app is None:
            return
        deadline = time.monotonic() + BUSY_WAIT_SECONDS
        while True:
            try:
                app.Invoke(self._INTERACTIVE, 0, pythoncom.DISPATCH_PROPERTYPUT, 0, True)
                return
            except Exception as exc:  # noqa: BLE001 - Excel may have closed
                if _com_error_code(exc) not in _BUSY or time.monotonic() >= deadline:
                    return
                time.sleep(0.05)


def user_in_excel() -> bool:
    """Is an Excel window in front? Asks Windows only, so Excel is not disturbed."""
    import win32gui
    import win32process

    front = win32gui.GetForegroundWindow()
    if not front:
        return False
    owner = win32process.GetWindowThreadProcessId(front)[1]
    window = 0
    while window := win32gui.FindWindowEx(0, window, "XLMAIN", None):
        if win32process.GetWindowThreadProcessId(window)[1] == owner:
            return True
    return False


def _excel_workbook(path: Path, pause: _Pause | None = None) -> Any | None:
    """The open Excel workbook for ``path`` from the ROT, or None. Never opens anything.

    With ``pause``, its Excel is held (see ``_Pause``) before anything else is asked of it.
    """
    import pythoncom
    import win32com.client.dynamic as dyn

    # pywin32's stubs miss that the ROT iterates monikers and CreateBindCtx's argument.
    rot: Any = pythoncom.GetRunningObjectTable()
    ctx: Any = pythoncom.CreateBindCtx(0)  # pyright: ignore[reportCallIssue]
    for moniker in rot:
        try:
            name = moniker.GetDisplayName(ctx, None)
        except pythoncom.com_error:
            continue
        if not name or name.startswith("!") or not _same(name, path):
            continue
        try:
            raw = rot.GetObject(moniker).QueryInterface(pythoncom.IID_IDispatch)
            if pause is not None:
                pause.begin(raw)
            book = dyn.Dispatch(raw)
            # Only an Excel workbook has these; anything else registered under
            # the path (another program) is not ours to close.
            if str(book.Application.Name).startswith("Microsoft Excel") and _same(book.FullName, path):
                return book
        except Exception:  # noqa: BLE001, S112 - not an Excel workbook
            continue
    return None


def _holds_unsaved(book: Any) -> bool:
    """Does Office hold changes to ``book`` (a workbook or presentation) that a reload would lose?

    ``Saved`` goes False for much more than VBA edits: Excel
    recompiling a project whose compiled cache the editor invalidated, an
    ``Auto_Open`` or ribbon ``onLoad`` that writes to the add-in's sheets,
    volatile recalculation. When the VBA project can be inspected (Trust
    access to the VBA project object model), its own ``Saved`` flag says
    whether code was edited; otherwise the workbook's flag is all there is.
    """
    if bool(book.Saved):
        return False
    try:
        project_saved = bool(book.VBProject.Saved)
    except Exception:  # noqa: BLE001 - access to the VBA project not trusted
        return True
    return not project_saved


def _mark_clean(item: Any, value: Any) -> None:
    """Office now shows exactly the file on disk: clear the changed flag that loading it set."""
    try:
        item.Saved = value
    except Exception:  # noqa: BLE001, S110 - only spares a needless question at the next save
        pass


def _powerpoint_app() -> Any | None:
    import pythoncom

    try:
        return _dispatch(pythoncom.GetActiveObject("PowerPoint.Application"))
    except pythoncom.com_error:
        return None


def _powerpoint_item(app: Any, path: Path) -> Any | None:
    """The loaded AddIn (.ppam) or open Presentation (.pptm) for ``path``."""
    items = app.AddIns if path.suffix.lower() == ".ppam" else app.Presentations
    for i in range(1, int(items.Count) + 1):
        item = items.Item(i)
        if _same(str(item.FullName), path):
            if path.suffix.lower() == ".ppam" and not int(item.Loaded):
                return None  # listed, not loaded: it does not hold the file
            return item
    return None


def _with_com(work: Callable[[], LiveState], host: str) -> LiveState:
    import pythoncom

    pythoncom.CoInitialize()
    try:
        return work()
    except LiveHostError as exc:
        return LiveState(host, loaded=False, error=str(exc))
    except Exception as exc:  # noqa: BLE001 - COM reports anything at all
        return LiveState(host, loaded=False, error=_describe(exc))
    finally:
        pythoncom.CoUninitialize()


def locate(path: Path) -> LiveState:
    """Is ``path`` loaded in a running Office, and does Office hold unsaved changes to it?

    Runs on any thread (it initialises COM itself). A file Office has not
    loaded gives ``loaded=False``; whether something else holds it is for the
    exclusive-access probe to say.
    """
    host = host_of(path)
    if host is None:
        return LiveState(None, loaded=False)
    if not available():
        return LiveState(host, loaded=False, error="pywin32 is not installed")

    def work() -> LiveState:
        if host == EXCEL:
            pause = _Pause()
            try:
                book = _excel_workbook(path, pause)
                if book is None:
                    return LiveState(host, loaded=False)
                unsaved = _retry(lambda: _holds_unsaved(book), what="report on the add-in", label="Excel")
                return LiveState(host, loaded=True, unsaved=unsaved)
            finally:
                pause.end()
        app = _powerpoint_app()
        if app is None:
            return LiveState(host, loaded=False)
        item = _retry(lambda: _powerpoint_item(app, path), what="list its add-ins", label="PowerPoint")
        if item is None:
            return LiveState(host, loaded=False)
        unsaved = path.suffix.lower() == ".pptm" and _holds_unsaved(item)
        return LiveState(host, loaded=True, unsaved=unsaved)

    return _with_com(work, host)


def _marker(book: Any) -> str | None:
    """The token of the primed load that made ``book``, or None."""
    try:
        parts = book.CustomXMLParts.SelectByNamespace(_MARKER_NS)
        if int(parts.Count) < 1:
            return None
        return str(parts.Item(1).DocumentElement.Text) or None
    except Exception:  # noqa: BLE001 - then it is not known to be ours
        return None


def _user_is_busy_in(app: Any) -> bool:
    """Is the user in this Excel now, or one of its VBA forms or a dialog open there?"""
    import win32gui
    import win32process

    pid = win32process.GetWindowThreadProcessId(int(app.Hwnd))[1]

    def ours(hwnd: int) -> bool:
        return win32process.GetWindowThreadProcessId(hwnd)[1] == pid

    front = win32gui.GetForegroundWindow()
    if (front and ours(front)) or not bool(app.Ready):
        return True
    found: list[int] = []

    def look(hwnd: int, _extra: Any) -> bool:
        name = win32gui.GetClassName(hwnd) or ""
        if win32gui.IsWindowVisible(hwnd) and ours(hwnd) and (name.startswith("Thunder") or name == "#32770"):
            found.append(hwnd)
        return True

    win32gui.EnumWindows(look, None)
    return bool(found)


def recover_held(path: Path) -> bool:
    """Undo a primed load that was cut short (the editor was killed, the PC lost power).

    While Excel opened its copy, the saved file was kept beside the add-in
    under a ``live-hold`` name. True when it was put back. A recent one may
    belong to another editor window at work and is left alone.
    """
    restored = False
    for hold in sorted(path.parent.glob(f".{glob.escape(path.stem)}.vbaae-{_HOLD_KIND}-*{path.suffix}")):
        try:
            stamp = hold.name.split(f"{_HOLD_KIND}-", 1)[1].split("-", 1)[0]
            made = datetime.strptime(stamp, "%Y%m%dT%H%M%SZ").replace(tzinfo=timezone.utc)
            if (datetime.now(timezone.utc) - made).total_seconds() < _HOLD_MIN_AGE_SECONDS:
                continue
            if os.path.samefile(hold, path):
                hold.unlink()  # cut short before the copy took its place
            elif _is_primed_copy(path, hold):
                os.replace(hold, path)
                restored = True
        except (OSError, ValueError):
            continue  # locked, or not ours: the file stays as it is
    return restored


def _is_primed_copy(path: Path, saved: Path) -> bool:
    """Is ``path`` the copy of ``saved`` Excel was given: the same but for its ribbon being hidden?"""
    try:
        with zipfile.ZipFile(path) as copy, zipfile.ZipFile(saved) as original:
            a, b = ({i.filename: i.CRC for i in package.infolist()} for package in (copy, original))
            differs = [name for name in {*a, *b} if a.get(name) != b.get(name)]
            if len(differs) != 1:
                return False
            changed = copy.read(differs[0])
            if differs[0] == "_rels/.rels":
                return b"ui/extensibility" not in changed
            return differs[0].lower().startswith("customui/") and b"urn:vbaae:live:hidden" in changed
    except (OSError, KeyError, zipfile.BadZipFile):
        return False


def pinned_controls(path: Path) -> frozenset[str]:
    """Ids of this add-in's ribbon controls the user pinned to Excel's own toolbar or tabs.

    Excel names such a control by a namespace that is the add-in's full path. A
    pinned *macro* also names the add-in, but in what it runs: it needs no
    ribbon, so it does not count.
    """
    file = Path(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Office", "Excel.officeUI")
    try:
        text = file.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return frozenset()

    def attributes(name: str) -> list[tuple[str, str]]:
        found = re.findall(rf"""\s{name}\s*=\s*(?:"([^"]*)"|'([^']*)')""", text)
        return [(prefix, unescape(a or b, {"&quot;": '"', "&apos;": "'"})) for prefix, a, b in found]

    ours = {
        prefix
        for prefix, space in attributes(r"xmlns:([\w.-]+)")
        if re.split(r"[\\/]", space)[-1].casefold() == path.name.casefold()
    }
    pins = (value.partition(":") for _none, value in attributes("()idQ"))
    return frozenset(control for prefix, _colon, control in pins if prefix in ours)


def _open_overlays(app: Any, token: str) -> list[str]:
    """Names of the overlay add-ins of a primed load that are open."""
    from vba_addin_editor.services.live_patch import overlay_name

    prefix = overlay_name(token, 0).rsplit("-", 1)[0]
    # Add-ins are not in Workbooks' enumeration, but every one has a VBA project.
    names = []
    for project in app.VBE.VBProjects:
        try:
            names.append(Path(str(project.FileName)).name)
        except Exception:  # noqa: BLE001, S112 - a workbook never saved has no file name
            continue
    return [name for name in names if name.startswith(prefix)]


def _close_overlays(app: Any, names: list[str]) -> None:
    for name in names:
        app.Workbooks(name).Close(False)


def _lines(body: str) -> list[str]:
    """Module text as the VBA editor holds it: lines, without the blank ones at the end."""
    lines = body.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    return lines


def _same_code(a: list[str], b: list[str]) -> bool:
    """Equal but for what the VBA editor changes itself: letter case and spacing."""

    def plain(line: str) -> str:
        return "".join(line.split()).casefold()

    return len(a) == len(b) and all(plain(x) == plain(y) for x, y in zip(a, b))


@contextlib.contextmanager
def _setting(app: Any, name: str, value: Any) -> Iterator[None]:
    """An Application property at ``value`` for a while; best effort."""
    try:
        before = getattr(app, name)
        setattr(app, name, value)
    except Exception:  # noqa: BLE001 - only spares repaints and other add-ins' events
        yield
        return
    try:
        yield
    finally:
        try:
            setattr(app, name, before)
        except Exception:  # noqa: BLE001, S110
            pass


def _held_lines(code: Any) -> list[str]:
    count = int(code.CountOfLines)
    return str(code.Lines(1, count)).replace("\r\n", "\n").split("\n") if count else []


def _blank_lead(held: list[str], body: list[str]) -> int:
    """How many blank lines ``held`` has before the code that ``body`` starts with.

    The editor reads a module without the blank line after its hidden header,
    and importing a form puts one there.
    """
    lead = 0
    while len(_lines("\n".join(held))) - lead > len(body) and not held[lead].strip():
        lead += 1
    return lead


def _remove_modules(project: Any, names: tuple[str, ...]) -> None:
    for name in names:
        component = project.VBComponents.Item(name)
        # VBA may let go of a component late: its name has to be free at once.
        component.Name = f"vbaaeOld{os.urandom(4).hex()}"
        project.VBComponents.Remove(component)


def _rename_modules(project: Any, renamed: tuple[tuple[str, str], ...]) -> None:
    components = [(project.VBComponents.Item(old), new) for old, new in renamed]
    for component, _new in components:  # two modules may swap names
        component.Name = f"vbaaeTmp{os.urandom(4).hex()}"
    for component, new in components:
        component.Name = new


def _import_module(project: Any, patch: ModulePatch) -> None:
    if patch.old is not None:
        _remove_modules(project, (patch.name,))
    folder = Path(tempfile.mkdtemp(prefix="vbaae-live-"))
    files = [(folder / f"{patch.name}{patch.suffix}", patch.source or b"")]
    if patch.binary is not None:
        files.append((folder / f"{patch.name}.frx", patch.binary))
    try:
        for file, data in files:
            file.write_bytes(data)
        component = project.VBComponents.Import(str(files[0][0]))
    finally:
        for file, _data in files:
            with contextlib.suppress(OSError):
                file.unlink(missing_ok=True)
        with contextlib.suppress(OSError):
            folder.rmdir()
    code = component.CodeModule
    new = _lines(patch.new)
    held = _held_lines(code)
    extra = _blank_lead(held, new)
    if extra:
        code.DeleteLines(1, extra)
    if str(component.Name).casefold() != patch.name.casefold() or not _same_code(_lines("\n".join(held[extra:])), new):
        raise LiveHostError(f"Excel did not take {patch.name} as it is in the file.")


def _patch_module(project: Any, patch: ModulePatch) -> None:
    if patch.source is not None:
        _import_module(project, patch)
        return
    new = _lines(patch.new)
    code = project.VBComponents.Item(patch.name).CodeModule
    count = int(code.CountOfLines)
    old = _lines(patch.old or "")
    held = _held_lines(code)
    lead = _blank_lead(held, old)
    if _same_code(_lines("\n".join(held[lead:])), old):
        # Only the lines that differ, so a large module costs no more than a small one.
        first = 0
        while first < min(len(old), len(new)) and old[first] == new[first]:
            first += 1
        last = 0
        while last < min(len(old), len(new)) - first and old[-1 - last] == new[-1 - last]:
            last += 1
        removed = len(old) - first - last
        added = new[first : len(new) - last]
        if removed:
            code.DeleteLines(lead + first + 1, removed)
        if added:
            code.InsertLines(lead + first + 1, "\r\n".join(added))
        expected = count - removed + len(added)
    else:
        if count:
            code.DeleteLines(1, count)
        if new:
            code.InsertLines(1, "\r\n".join(new))
        expected = len(new)
    if int(code.CountOfLines) != expected:
        raise LiveHostError(f"Excel did not take the new code of {patch.name}.")


def _name_sheet_modules(project: Any, names: list[tuple[str, str]]) -> None:
    """Give sheets' modules the names code knows them by: (as Excel named it, new name)."""
    _rename_modules(project, tuple((old, new) for old, new in names if old != new))


def _give_macros(sheet: Any, macros: tuple[tuple[str, str], ...]) -> None:
    """Let the shapes on a copied sheet run the add-in's macros. Shapes may share a name: by order."""
    left = list(macros)

    def visit(shapes: Any) -> None:
        for shape in shapes:
            if left and str(shape.Name) == left[0][0]:
                shape.OnAction = left.pop(0)[1]
            if left and int(shape.Type) == _MSO_GROUP:
                visit(shape.GroupItems)

    if left:
        visit(sheet.Shapes)
    if left:
        raise LiveHostError(f"Excel has no shape {left[0][0]} on {sheet.Name}.")


def _copy_sheets(app: Any, book: Any, carrier: Any, patch: SheetPatch) -> None:
    """Put the sheets of ``patch`` in ``book``, which is no add-in and has a window meanwhile."""
    spare = None
    old = [s.name for s in patch.sheets if s.replaces]
    for name in patch.old_names:  # those that go with the sheets come back with them
        book.Names.Item(name).Delete()
    if old:
        # A workbook keeps one sheet to show, also when all of them are replaced.
        spare = book.Sheets.Add(None, book.Sheets.Item(book.Sheets.Count))
        for name in old:
            book.Sheets.Item(name).Visible = -1
            book.Sheets.Item(name).Delete()
    if patch.sheets:
        carrier.Sheets.Item([s.name for s in patch.sheets]).Copy(None, book.Sheets.Item(book.Sheets.Count))
    if spare is not None:
        spare.Delete()
    for place, name in enumerate(patch.order, start=1):
        if str(book.Sheets.Item(place).Name) != name:
            book.Sheets.Item(name).Move(book.Sheets.Item(place))
    here = {str(n.Name).casefold(): n for n in book.Names}
    for name in patch.names:
        held = here.get(name.name.casefold())
        # It comes with the sheets, but may still refer to those in the carrier.
        if held is None or _leads_away(str(held.RefersTo), name.refers_to, str(carrier.Name)):
            if re.search(r"_xl(?:fn|pm|ws|eta|udf)\.", name.refers_to, re.IGNORECASE):
                raise LiveHostError(f"Excel cannot be given the name {name.name} by itself.")
            if held is None:
                held = book.Names.Add(name.name, name.refers_to)
            else:
                held.RefersTo = name.refers_to
        held.Visible = not name.hidden
    for state in patch.sheets:
        _give_macros(book.Sheets.Item(state.name), state.macros)
    links = _links_to(book, str(carrier.Name))
    if links:
        # Formulas that call the add-in's functions have found them here, but Excel still
        # lists where they came from. A real link would lose its formula: nothing may.
        before = _formula_count(book, patch)
        for link in links:
            book.BreakLink(link, 1)
        if _formula_count(book, patch) != before:
            raise LiveHostError("A copied sheet refers to the workbook it came from.")


def _leads_away(held: str, wanted: str, carrier: str) -> bool:
    return ("#REF!" in held and "#REF!" not in wanted) or carrier.casefold() in held.casefold()


def _formula_count(book: Any, patch: SheetPatch) -> int:
    count = 0
    for state in patch.sheets:
        used = book.Sheets.Item(state.name).UsedRange
        if used.HasFormula is not False:  # None: some of its cells
            # SpecialCells on a single cell would look at the whole sheet.
            count += 1 if used.CountLarge == 1 else int(used.SpecialCells(_XL_FORMULAS).CountLarge)
    return count


def _links_to(book: Any, workbook: str) -> list[str]:
    return [str(link) for link in book.LinkSources(1) or () if str(link).casefold().endswith(workbook.casefold())]


def _check_sheets(book: Any, patch: SheetPatch, carrier: str) -> None:
    """Has ``book`` the sheets of the file, and nothing that leads to the workbook they came from?"""
    held = [str(s.Name) for s in book.Sheets]
    if held != list(patch.order):
        raise LiveHostError(f"Excel has the sheets {held}, the file {list(patch.order)}.")
    if _links_to(book, carrier):
        raise LiveHostError("A copied sheet refers to the workbook it came from.")
    names = {str(n.Name).casefold(): str(n.RefersTo) for n in book.Names}
    for name in patch.names:
        if name.name.casefold() not in names or _leads_away(names[name.name.casefold()], name.refers_to, carrier):
            raise LiveHostError(f"Excel did not take the name {name.name}.")
    for state in patch.sheets:
        tables = {str(t.Name).casefold() for t in book.Sheets.Item(state.name).ListObjects}
        if tables != {t.casefold() for t in state.tables}:
            raise LiveHostError(f"Excel gave the tables on {state.name} other names.")


def _add_reference(project: Any, reference: LibraryReference) -> None:
    for existing in project.References:
        if str(existing.Guid).casefold() == reference.guid.casefold():
            return
    project.References.AddFromGuid(reference.guid, reference.major, reference.minor)


class HostSwap:
    """Close ``path`` in the Office that has it loaded, then load it again.

    ``unload()`` before the commit, ``reload()`` after it, whatever the commit
    did (a failed save reloads the old file). Both are no-ops when Office did
    not have the file loaded. Make, use and drop it on one thread.
    """

    def __init__(self, path: Path, *, discard_unsaved: bool = False) -> None:
        self.path = path
        self.host = host_of(path)
        self.label = _LABEL.get(self.host or "", "Office")
        self.discard_unsaved = discard_unsaved
        self.unloaded = False
        self.reloaded = False
        self.seconds_unloaded = 0.0
        self._app: Any = None
        self._ppam_flags: tuple[bool, bool] | None = None
        self._excel_ui_state: tuple[bool | None, int | None] | None = None
        self._started = 0.0
        self._pause = _Pause()  # from the first call to Excel until __exit__
        self._com = False
        self._book: Any = None  # the workbook can_patch found, for apply_patch
        self.can_prime = False  # Excel lets the editor change the add-in's code
        self.primed = False  # reload() left it ready for apply_patch

    # -- COM lifetime -----------------------------------------------------

    def __enter__(self):  # returns self (typing.Self needs 3.11)
        import pythoncom

        pythoncom.CoInitialize()
        self._com = True
        return self

    def __exit__(self, *_exc) -> None:
        self._restore_excel_ui()
        self._pause.end()
        self._book = None
        self._app = None
        if self._com:
            import pythoncom

            self._com = False
            pythoncom.CoUninitialize()

    # -- the swap ---------------------------------------------------------

    def unload(self) -> bool:
        """Close the add-in in Office. True when it was loaded (and is now closed)."""
        if self.host == EXCEL:
            done = self._unload_excel()
        elif self.host == POWERPOINT:
            done = self._unload_powerpoint()
        else:
            done = False
        if done:
            self.unloaded = True
            self._started = time.monotonic()
        return done

    def reload(
        self, token: str | None = None, package: Path | None = None, overlay: bytes | None = None
    ) -> None:
        """Load the add-in again; raises LiveHostError when Office refuses.

        ``token``: load it primed, so ``apply_patch`` can update it later, from
        the file ``package`` when given (used up), with ``overlay`` for its
        ribbon. Excel only; when that does not work out the add-in is loaded
        plainly and ``primed`` stays False.
        """
        if not self.unloaded or self.reloaded:
            return
        try:
            if self.host == EXCEL and token is not None and self.can_prime:
                self._reload_excel_primed(token, package, overlay)
            elif self.host == EXCEL:
                self._reload_excel()
            else:
                self._reload_powerpoint()
        finally:
            self.seconds_unloaded = time.monotonic() - self._started
        self.reloaded = True

    # Excel

    def _suspend_excel_ui(self, app: Any) -> None:
        """Pause ScreenUpdating and automatic calculation across unload/reload.

        With a heavy workbook open, closing and reopening an add-in otherwise
        triggers full recalculation and screen repaints. Restored in
        ``_restore_excel_ui`` (after reload, on unload error, or on ``__exit__``).
        """
        if self._excel_ui_state is not None:
            return
        prev_screen: bool | None = None
        prev_calc: int | None = None
        try:
            prev_screen = bool(app.ScreenUpdating)
            if prev_screen:
                app.ScreenUpdating = False
        except Exception:  # noqa: BLE001 - best-effort speed optimization
            prev_screen = None
        try:
            if int(app.Workbooks.Count) > 0:
                calc = int(app.Calculation)
                if calc != _XL_CALCULATION_MANUAL:
                    app.Calculation = _XL_CALCULATION_MANUAL
                    prev_calc = calc
        except Exception:  # noqa: BLE001 - Excel rejects Calculation with no visible workbooks
            prev_calc = None
        if prev_screen is not None or prev_calc is not None:
            self._excel_ui_state = (prev_screen, prev_calc)

    def _restore_excel_ui(self) -> None:
        state = self._excel_ui_state
        app = self._app
        self._excel_ui_state = None
        if state is None or app is None:
            return
        prev_screen, prev_calc = state
        if prev_calc is not None:
            try:
                app.Calculation = prev_calc
            except Exception:  # noqa: BLE001, S110 - Excel may have closed or have no workbooks
                pass
        if prev_screen is not None:
            try:
                app.ScreenUpdating = prev_screen
            except Exception:  # noqa: BLE001, S110
                pass

    def _unload_excel(self) -> bool:
        book = _excel_workbook(self.path, self._pause)
        if book is None:
            return False
        label = self.label
        unsaved = _retry(lambda: _holds_unsaved(book), what="report on the add-in", label=label)
        if unsaved and not self.discard_unsaved:
            raise LiveHostError(
                f"Excel holds unsaved changes to {self.path.name} (edits in the VBA "
                "editor?). Save or discard them in Excel first."
            )
        self._app = _retry(lambda: book.Application, what="report on the add-in", label=label)
        try:
            self.can_prime = int(book.VBProject.Protection) == 0
        except Exception:  # noqa: BLE001 - access to the VBA project not trusted
            self.can_prime = False
        self._suspend_excel_ui(self._app)
        try:
            token = _marker(book)
            if token is not None:
                try:
                    _close_overlays(self._app, _open_overlays(self._app, token))
                except Exception:  # noqa: BLE001, S110 - spare buttons left behind stop no save
                    pass
            # Auto_Close runs when Excel unloads an add-in, not on Workbook.Close from COM.
            _retry(lambda: book.RunAutoMacros(_XL_AUTO_CLOSE), what="run Auto_Close", label=label)
            _retry(lambda: book.Close(False), what=f"close {self.path.name}", label=label)
            if _excel_workbook(self.path, self._pause) is not None:
                raise LiveHostError(
                    f"Excel kept {self.path.name} open (its BeforeClose cancelled the close)."
                )
        except Exception:
            self._restore_excel_ui()
            raise
        return True

    def _reload_excel_primed(self, token: str, package: Path | None, overlay: bytes | None) -> None:
        """Load the add-in read-only, from ``package`` when given.

        ``package`` takes the add-in's path only while Excel opens it: a hard
        link keeps the saved file, which goes back (the same file, not a copy)
        once Excel is done. The path always holds a complete add-in.
        """
        hold: Path | None = None
        try:
            if package is not None:
                hold = paths.sibling_temp_path(self.path, kind=_HOLD_KIND)
                try:
                    os.link(self.path, hold)
                    os.replace(package, self.path)
                except OSError:  # no hard links here (FAT, some network drives)
                    hold.unlink(missing_ok=True)
                    hold = None
                    self._reload_excel()
                    return
            try:
                self._reload_excel(read_only=True, token=token, overlay=overlay)
            except LiveHostError:
                if hold is None:
                    raise
                self._put_back(hold)
                hold = None
                self.primed = False
                self._reload_excel()
        finally:
            if hold is not None:
                self._put_back(hold)

    def _put_back(self, hold: Path) -> None:
        deadline = time.monotonic() + BUSY_WAIT_SECONDS
        while True:
            try:
                os.replace(hold, self.path)
                return
            except OSError as exc:
                if time.monotonic() >= deadline:
                    self.primed = False
                    raise LiveHostError(
                        f"the saved file could not be put back in place ({exc}). It is "
                        f"complete, next to the add-in, as {hold.name}"
                    ) from exc
                time.sleep(0.05)

    def _reload_excel(
        self, *, read_only: bool = False, token: str | None = None, overlay: bytes | None = None
    ) -> None:
        app = self._app
        label = self.label
        if app is None:
            raise LiveHostError("Excel is no longer running.")
        extra = {"ReadOnly": True} if read_only else {}
        try:
            book = _retry(
                lambda: app.Workbooks.Open(str(self.path), UpdateLinks=0, AddToMru=False, **extra),
                what=f"reopen {self.path.name}",
                label=label,
            )
            if token is not None and overlay is not None:
                from vba_addin_editor.services.live_patch import overlay_name

                try:
                    self._open_overlay(app, overlay_name(token, 1), overlay)
                except LiveHostError:
                    book.Close(False)  # without a ribbon it is no use
                    raise
            _retry(lambda: book.RunAutoMacros(_XL_AUTO_OPEN), what="run Auto_Open", label=label)
            # Opening it recompiled the VBA (the save invalidated the compiled cache)
            # and Auto_Open may have written to it: Excel now calls it changed, and
            # the next save would ask to discard "unsaved changes" nobody made.
            if token is not None:
                try:
                    book.CustomXMLParts.Add(f"<live xmlns={quoteattr(_MARKER_NS)}>{token}</live>")
                    self.primed = bool(book.ReadOnly)
                except Exception:  # noqa: BLE001 - loaded; later saves reload it
                    self.primed = False
            _mark_clean(book, True)
        finally:
            self._restore_excel_ui()

    # Excel, in place

    def prime_refusal(self) -> str | None:
        """Why the add-in should not be closed and loaded primed right now; None when it may be."""
        try:
            book = _excel_workbook(self.path, self._pause)
            if book is None:
                return NOT_NOW
            app = book.Application
            if not self._pause.was_interactive or _user_is_busy_in(app) or _holds_unsaved(book):
                return NOT_NOW
        except Exception:  # noqa: BLE001 - Excel is busy
            return NOT_NOW
        try:
            return None if int(book.VBProject.Protection) == 0 else NEVER
        except Exception:  # noqa: BLE001 - access to the VBA project not trusted
            return NEVER

    def can_patch(self, token: str) -> bool:
        """Is the primed add-in of ``token`` still what Excel has loaded, unchanged and open to us?"""
        if self.host != EXCEL or self.discard_unsaved:
            return False
        try:
            book = _excel_workbook(self.path, self._pause)
            if (
                book is None
                or not bool(book.ReadOnly)
                or _marker(book) != token
                or int(book.VBProject.Protection) != 0
                or _holds_unsaved(book)
            ):
                return False
            self._app = book.Application
        except Exception:  # noqa: BLE001 - busy or not trusted: the reload path says why
            return False
        self._book = book
        return True

    def apply_patch(self, patch: LivePatch) -> None:
        """Bring the loaded add-in up to the saved file; raises when Excel refuses any of it."""
        app, book = self._app, self._book
        label = self.label
        with _setting(app, "ScreenUpdating", False):
            if patch.changes_code:
                self._patch_code(app, book, patch)
            if not patch.keep_overlay:
                self._patch_ribbon(app, patch)
            if patch.changes_code:
                _retry(lambda: book.RunAutoMacros(_XL_AUTO_OPEN), what="run Auto_Open", label=label)
            _mark_clean(book, True)

    def _patch_code(self, app: Any, book: Any, patch: LivePatch) -> None:
        """Change the loaded project, running what a reload runs before and after.

        Changed code loses the project's variables, so code that sets the
        add-in up when it loads has to do so again.
        """
        label = self.label
        project = _retry(lambda: book.VBProject, what="open its code", label=label)
        code_name = str(book.CodeName)
        prefix = "'" + str(book.Name).replace("'", "''") + f"'!{code_name}."
        _retry(lambda: book.RunAutoMacros(_XL_AUTO_CLOSE), what="run Auto_Close", label=label)
        if code_name.casefold() in patch.before_close:
            _retry(lambda: app.Run(prefix + "Workbook_BeforeClose", False), what="run BeforeClose", label=label)
        for reference in patch.references:
            _retry(lambda ref=reference: _add_reference(project, ref), what=f"add {reference.name}", label=label)
        _retry(lambda: _remove_modules(project, patch.removed), what="remove modules", label=label)
        _retry(lambda: _rename_modules(project, patch.renamed), what="rename modules", label=label)
        for module in patch.modules:
            _retry(lambda m=module: _patch_module(project, m), what=f"update {module.name}", label=label)
        if patch.sheets is not None:
            # After the code: formulas may use its functions.
            self._patch_sheets(app, book, project, patch)
        if code_name.casefold() in patch.open:
            _retry(lambda: app.Run(prefix + "Workbook_Open"), what="run Workbook_Open", label=label)

    def _patch_sheets(self, app: Any, book: Any, project: Any, patch: LivePatch) -> None:
        sheets = patch.sheets
        assert sheets is not None
        name = f"vbaae-sheets-{os.urandom(4).hex()}.xlsx"
        front = app.ActiveWorkbook
        self._suspend_excel_ui(app)
        try:
            with _setting(app, "EnableEvents", False), _setting(app, "DisplayAlerts", False):
                carrier = self._open_hidden(app, name, sheets.carrier)
                try:
                    book.IsAddin = False  # Excel copies sheets into no add-in
                    try:
                        _copy_sheets(app, book, carrier, sheets)
                        project = book.VBProject  # asked for again: only then have the new sheets modules
                        modules = [(str(book.Sheets.Item(s.name).CodeName), s.code_name) for s in sheets.sheets]
                        _name_sheet_modules(project, modules)
                        for module in patch.sheet_modules:
                            _patch_module(project, module)
                        for state in sheets.sheets:
                            book.Sheets.Item(state.name).Visible = state.visible
                    finally:
                        book.IsAddin = True
                finally:
                    carrier.Close(False)
                _check_sheets(book, sheets, name)
                if front is not None:
                    front.Activate()
        finally:
            self._restore_excel_ui()

    def _patch_ribbon(self, app: Any, patch: LivePatch) -> None:
        from vba_addin_editor.services.live_patch import overlay_name

        last = _retry(lambda: _open_overlays(app, patch.token), what="update its buttons", label=self.label)
        if patch.overlay is not None:
            self._open_overlay(app, overlay_name(patch.token, patch.overlay_number), patch.overlay)
        # Only now: a tab both have stays, and stays selected.
        with _setting(app, "EnableEvents", False):
            _retry(lambda: _close_overlays(app, last), what="update its buttons", label=self.label)

    def _open_overlay(self, app: Any, name: str, data: bytes) -> None:
        with _setting(app, "EnableEvents", False):  # none for other add-ins
            self._open_hidden(app, name, data)

    def _open_hidden(self, app: Any, name: str, data: bytes) -> Any:
        """Open the package ``data`` read-only, from a file that is gone afterwards."""
        folder = Path(tempfile.mkdtemp(prefix="vbaae-live-"))
        file = folder / name
        try:
            wfo.write_verified(file, data)
            return _retry(
                lambda: app.Workbooks.Open(str(file), UpdateLinks=0, ReadOnly=True, AddToMru=False),
                what="read what was saved",
                label=self.label,
            )
        finally:
            # Read-only: Excel keeps no lock on it and needs it no more.
            try:
                file.unlink(missing_ok=True)
                folder.rmdir()
            except OSError:
                pass

    # PowerPoint

    def _unload_powerpoint(self) -> bool:
        app = _powerpoint_app()
        if app is None:
            return False
        label = self.label
        item = _retry(lambda: _powerpoint_item(app, self.path), what="list its add-ins", label=label)
        if item is None:
            return False
        self._app = app
        if self.path.suffix.lower() == ".ppam":
            name = str(item.Name)
            self._ppam_flags = (bool(int(item.Registered)), bool(int(item.AutoLoad)))
            _retry(lambda: setattr(item, "Loaded", 0), what=f"unload {self.path.name}", label=label)
            # PowerPoint keeps an unloaded add-in's file open until it leaves AddIns.
            try:
                _retry(lambda: app.AddIns.Remove(name), what=f"unload {self.path.name}", label=label)
            except LiveHostError:
                try:  # the save stops here: give the user the add-in back
                    item.Loaded = -1
                except Exception:  # noqa: BLE001, S110 - the error below says enough
                    pass
                raise
            return True
        if _holds_unsaved(item) and not self.discard_unsaved:
            raise LiveHostError(
                f"PowerPoint holds unsaved changes to {self.path.name}. Save or discard them first."
            )
        if not int(item.Saved):
            item.Saved = -1  # discard: Close would otherwise ask
        _retry(lambda: item.Close(), what=f"close {self.path.name}", label=label)
        return True

    def _reload_powerpoint(self) -> None:
        app = self._app
        label = self.label
        if self.path.suffix.lower() == ".ppam":
            addin = _retry(lambda: app.AddIns.Add(str(self.path)), what=f"reload {self.path.name}", label=label)
            _retry(lambda: setattr(addin, "Loaded", -1), what=f"reload {self.path.name}", label=label)
            if self._ppam_flags is not None:
                registered, autoload = self._ppam_flags
                try:
                    addin.Registered = -1 if registered else 0
                    addin.AutoLoad = -1 if autoload else 0
                except Exception:  # noqa: BLE001, S110 - loaded; the flags are a nicety
                    pass
            return
        presentation = _retry(
            lambda: app.Presentations.Open(str(self.path), ReadOnly=0, Untitled=0, WithWindow=-1),
            what=f"reopen {self.path.name}",
            label=label,
        )
        _mark_clean(presentation, -1)
