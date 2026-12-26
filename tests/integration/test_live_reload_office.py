"""Live gate for saving while Office has the add-in loaded.

Real Excel / PowerPoint load a copy of the Office-authored fixture. The editor
window then adds a macro and a ribbon button and saves *while the add-in stays
loaded*: the save closes it in Office, commits, and loads it again. Office is
then asked directly:

- the new macro runs (``Application.Run``), so the reloaded VBA is the saved one;
- the new button is on the ribbon Office built, found by its label through UI
  Automation (``scripts/ribbon_click.ps1``) and clicked, which runs its macro.

A second round adds another macro and button to the same group the same way,
the "keep adding things while Office is open" workflow, but puts the button
*before* the first one: Office must show them in that order.

In Excel both rounds are applied in place (``services/live_patch.py``): the
add-in is got ready while the user "edits", no save closes it, and the file on
disk is still exactly the saved one. PowerPoint reloads it, which is quick there.

Needs ``VBAAE_LIVE_OFFICE=1`` and the fixtures from
``scripts/make_office_fixtures.py``. Office is started visibly (a ribbon is
only built for a window) as its own instance and quit at the end. PowerPoint
runs one instance, so its test skips when PowerPoint is already open.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
import zipfile
from pathlib import Path

import pytest

from vba_addin_editor.domain.document import (
    LibraryReference,
    ModuleDisplayKind,
    ModuleDraft,
    new_module_id,
)
from vba_addin_editor.platform import office_live
from vba_addin_editor.services import form_service, icon_service
from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui.ribbon_dialogs import ButtonSpec

REAL_LOCATE = office_live.locate  # before the autouse fixture swaps it out
ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT / "tests" / "fixtures"
CLICKER = ROOT / "scripts" / "ribbon_click.ps1"
PART = "customUI/customUI14.xml"
OFFICE = os.environ.get("VBAAE_LIVE_OFFICE") == "1"
TAB = "VBAAE Live"

pytestmark = [
    pytest.mark.live,
    pytest.mark.skipif(not OFFICE, reason="set VBAAE_LIVE_OFFICE=1 to drive real Office"),
]

MODULE = "LiveMacros"
CODE_V1 = """Option Explicit

Public gClicks As Long

Public Sub LiveHello(control As IRibbonControl)
    gClicks = gClicks + 1
End Sub

Public Function LiveClicks() As Long
    LiveClicks = gClicks
End Function

Public Function LiveProbe() As String
    LiveProbe = "v1"
End Function
"""
CODE_V2_EXTRA = """
Public Sub LiveSecond(control As IRibbonControl)
    gClicks = gClicks + 100
End Sub

Public Function LiveProbe2() As String
    LiveProbe2 = "v2"
End Function
"""


@pytest.fixture
def root():
    try:
        tk_root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    tk_root.withdraw()
    yield tk_root
    tk_root.destroy()


@pytest.fixture
def ui(monkeypatch):
    """Real Office lookup; message boxes recorded; the review answers Save."""
    monkeypatch.setattr(office_live, "locate", REAL_LOCATE)
    shown: list[str] = []

    def record(*args, **_kwargs):
        shown.append(str(args[1] if len(args) > 1 else ""))
        return True

    for name in ("showinfo", "showwarning", "showerror", "askyesno", "askokcancel"):
        monkeypatch.setattr(f"vba_addin_editor.ui.main_window.messagebox.{name}", record)
    monkeypatch.setattr("vba_addin_editor.ui.main_window.ask_review", lambda *_a, **_k: "save")
    return shown


def _pid(hwnd: int) -> int:
    import win32process

    return win32process.GetWindowThreadProcessId(hwnd)[1]


def _switch_to(hwnd: int) -> None:
    """Bring Office to the front, as a user does to use the new button.

    Office rebuilds a reloaded add-in's ribbon only once its window is active
    again; while the editor has the foreground the new tab is not there yet.
    Windows lets a process that is not in the foreground take it only after
    input, hence the key tap when the plain call is refused: F24, which no program
    uses (Alt would open the key tips of an Office that came forward after all).
    """
    import win32api
    import win32con
    import win32gui

    for _attempt in range(3):
        try:
            win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
            win32gui.SetForegroundWindow(hwnd)
        except Exception:  # noqa: BLE001, S110 - refused by the foreground lock
            pass
        if win32gui.GetForegroundWindow() == hwnd:
            return
        win32api.keybd_event(win32con.VK_F24, 0, 0, 0)
        win32api.keybd_event(win32con.VK_F24, 0, win32con.KEYEVENTF_KEYUP, 0)
        time.sleep(0.2)
    assert win32gui.GetForegroundWindow() == hwnd, "could not bring Office to the front"


def _ribbon_button(pid: int, label: str, *, click: bool, tab: str = TAB) -> str:
    args = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(CLICKER),
            "-ProcessId", str(pid), "-Tab", tab, "-Button", label]
    if click:
        args.append("-Click")
    run = subprocess.run(args, capture_output=True, text=True, timeout=90, check=False)
    return (run.stdout + run.stderr).strip()


def _add_macros(window: mw.MainWindow, code: str) -> ModuleDraft:
    draft = window.draft
    assert draft is not None
    existing = draft.find_current(MODULE)
    if existing is not None:
        window._batch_edit(lambda: setattr(existing, "body", existing.body + code))
        return existing
    module = ModuleDraft(
        id=new_module_id(), origin_name=None, current_name=MODULE, body=code,
        kind=ModuleDisplayKind.STANDARD, pyopenvba_kind="standard", is_new=True,
        is_deleted=False, destructive_ops_safe=True, can_delete=True, can_rename=True,
        project_item_kind="standard",
    )
    window._batch_edit(lambda: draft.modules.append(module))
    return module


def _add_button(window: mw.MainWindow, module: ModuleDraft, control_id: str, label: str, macro: str) -> None:
    draft = window.draft
    assert draft is not None
    if draft.xml_part_by_path(PART) is None:
        assert window.apply_starter_ribbon(ss.StarterRibbonSpec(TAB, "Live Tools"))
    part = draft.xml_part_by_path(PART)
    assert part is not None and part.text is not None
    group = next(c for c in rs.find_containers(part.text, PART) if c.element == "group")
    spec = ButtonSpec(group, control_id, label, "HappyFace", "large", "", "")
    window.apply_ribbon_button(module.id, macro, None, spec)
    assert rs.check_ribbon(draft) == []


def _prime(window: mw.MainWindow) -> None:
    """What a pause in editing does: Excel loads the add-in ready for in-place updates."""
    import ctypes

    draft = window.draft
    assert draft is not None
    on_disk = draft.baseline.path.read_bytes()
    _switch_to(ctypes.windll.user32.GetShellWindow())  # it keeps out of the way while the user is in Excel
    assert window._primer.start(draft, window.save_service)
    window._primer.settle()
    assert window._primer.state == "ready", window._primer.error
    assert draft.baseline.path.read_bytes() == on_disk and draft.is_dirty()


def _put_first(window: mw.MainWindow, control_id: str) -> None:
    """Move a control to the start of its group, as dragging it there does."""
    draft = window.draft
    assert draft is not None
    part = draft.xml_part_by_path(PART)
    assert part is not None and part.text is not None
    text = part.text
    tree = rs.element_tree(text)
    button = next(e for e in tree if e.attr("id") == control_id)
    first = next(e for e in tree if e.parent == button.parent)
    markup = text[button.start : button.end]
    moved = text[: first.start] + markup + text[first.start : button.start] + text[button.end :]
    window._batch_edit(lambda: setattr(part, "text", moved))


def _save_live(
    window: mw.MainWindow, root, shown: list[str], host: str, *, in_place: bool = False
) -> float:
    window._last_result = None  # the last save's must not pass for this one's
    started = time.perf_counter()
    window.save()
    root.update()
    elapsed = time.perf_counter() - started
    result = window._last_result
    assert result is not None and result.kind == "success", (result, shown)
    assert result.details.get("live_host") == host, result.details
    assert result.details.get("live_reloaded") is True, (result.details.get("live_reload_error"), shown[-1:])
    assert bool(result.details.get("live_in_place")) is in_place, result.details
    assert f"{'updated' if in_place else 'reloaded'} in {host}" in window.status.cget("text")
    assert window.draft is not None and not window.draft.is_dirty()
    return elapsed


def _run_until(call, expect, *, timeout: float = 20.0):
    deadline = time.monotonic() + timeout
    value = None
    while time.monotonic() < deadline:
        try:
            value = call()
            if value == expect:
                return value
        except Exception as exc:  # noqa: BLE001 - Office still loading the add-in
            value = exc
        time.sleep(0.25)
    return value


def _rounds(window, root, ui, host, *, run, hwnd, work, in_place: bool | None = None) -> list[float]:
    """Both rounds of the live workflow; returns the two save times.

    ``hwnd`` may be a function: a document that is opened again gets a new window.
    """
    in_place = host == "Excel" if in_place is None else in_place
    front = hwnd if callable(hwnd) else lambda: hwnd
    times = []
    assert window.load_path(work)
    module = _add_macros(window, CODE_V1)
    _add_button(window, module, "btnLiveHello", "Live Hello", "LiveHello")
    if in_place:
        _prime(window)
    times.append(_save_live(window, root, ui, host, in_place=in_place))

    pid = _pid(front())
    assert _run_until(lambda: run("LiveProbe"), "v1") == "v1"
    _switch_to(front())
    out = _ribbon_button(pid, "Live Hello", click=True)
    assert "CLICKED" in out, out
    assert _run_until(lambda: run("LiveClicks"), 1) == 1  # the click ran the new macro

    # Round two: more macros and a second button while the add-in stays loaded.
    module = _add_macros(window, CODE_V2_EXTRA)
    _add_button(window, module, "btnLiveSecond", "Live Second", "LiveSecond")
    _put_first(window, "btnLiveSecond")
    times.append(_save_live(window, root, ui, host, in_place=in_place))

    assert _run_until(lambda: run("LiveProbe2"), "v2") == "v2"
    _switch_to(front())
    out = _ribbon_button(pid, "Live Hello", click=False)
    assert "FOUND" in out, out
    if in_place:  # updated in place: the new tab the user was on is still selected
        assert "WAS SELECTED" in out, out
    out = _ribbon_button(pid, "Live Second", click=True)
    assert "CLICKED" in out, out
    assert "ORDER: Live Second | Live Hello" in out, out
    assert _run_until(lambda: run("LiveClicks"), 100) == 100  # fresh project: only the new click
    return times


def _procs():
    sys.path.insert(0, str(ROOT / "scripts"))
    from _office_procs import live_pids, stop_new  # pyright: ignore[reportMissingImports]

    return live_pids, stop_new


def test_excel_add_macros_and_buttons_while_loaded(root, ui, tmp_path: Path):
    source = FIXTURES / "xlam" / "RealAddin.xlam"
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    import pythoncom
    import win32com.client as com

    live_pids, stop_new = _procs()
    work = tmp_path / "LiveAddin.xlam"
    shutil.copy2(source, work)
    before = live_pids("EXCEL.EXE")
    pythoncom.CoInitialize()
    app = com.DispatchEx("Excel.Application")
    try:
        app.Visible = True
        app.Workbooks.Add()
        book = app.Workbooks.Open(str(work))
        assert book.IsAddin
        book = None
        hwnd = int(app.Hwnd)

        excel = app

        def run(macro):
            return excel.Run(f"'{work.name}'!{MODULE}.{macro}")

        window = mw.MainWindow(root)
        window.settings.live_reload = True  # GUI tests share a settings file
        times = _rounds(window, root, ui, "Excel", run=run, hwnd=hwnd, work=work)
        # The ribbon Excel shows has shared ids; the saved file must not.
        with zipfile.ZipFile(work) as saved:
            ribbon = saved.read(PART).decode("utf-8")
        assert "vbaaelive" not in ribbon and "btnLiveSecond" in ribbon
        assert not [p.name for p in tmp_path.iterdir() if ".vbaae-live" in p.name]
        # The add-in is still the one loaded from the same path.
        assert any(Path(str(b.FullName)) == work for b in app.Workbooks) or app.Workbooks(work.name)
        print(f"\nExcel live saves: {times[0]:.2f}s, {times[1]:.2f}s")
    finally:
        app.DisplayAlerts = False
        for b in list(app.Workbooks):
            b.Close(False)
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("EXCEL.EXE", before)


PROBE = """Option Explicit
Public gRibbon As IRibbonUI
Public gLog As String
Public Sub Loaded(ribbon As IRibbonUI)
    Set gRibbon = ribbon
End Sub
Public Sub Go(control As IRibbonControl)
    gLog = gLog & control.ID & ";"
End Sub
Public Sub LabelOf(control As IRibbonControl, ByRef v)
    v = "Dyn " & control.ID
End Sub
Public Function Log() As String
    Log = gLog & (gRibbon Is Nothing)
End Function
Public Function FormInfo(name As String) As String
    Dim form As Object
    Set form = VBA.UserForms.Add(name)
    FormInfo = form.Caption & "/" & form.Controls.Count
    Unload form
End Function
"""
CLASS = """Option Explicit
Public Function Value() As Long
Attribute Value.VB_UserMemId = 0
    Value = 77
End Function
"""


def test_excel_every_kind_of_change_in_place(ui, tmp_path: Path):
    """No save after the first may close the add-in, whatever it changes."""
    from conftest import PORT_ICON_PNG
    from helpers import make_service
    from sheet_builders import build_template_source

    source = FIXTURES / "xlam" / "FormSource.xlam"
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    import pythoncom
    import win32com.client as com

    live_pids, stop_new = _procs()
    work = tmp_path / "Every Change's.xlam"
    shutil.copy2(source, work)
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work)
    times: dict[str, float] = {}

    def module(name: str, body: str, kind: str = ModuleDisplayKind.STANDARD, header: str = "") -> ModuleDraft:
        standard = kind == ModuleDisplayKind.STANDARD
        draft.modules.append(ModuleDraft(
            id=new_module_id(), origin_name=None, current_name=name, body=body, kind=kind,
            pyopenvba_kind="standard" if standard else "other", is_new=True, is_deleted=False,
            destructive_ops_safe=True, can_delete=True, can_rename=True, hidden_header=header,
            project_item_kind="standard" if standard else "class"))
        return draft.modules[-1]

    def find(name: str) -> ModuleDraft:
        found = draft.find_current(name)
        assert found is not None, name
        return found

    def ribbon(buttons: str, tab: str = TAB) -> None:
        part = draft.xml_part_by_path(PART)
        if part is None:
            part = ss.add_starter_ribbon(draft, ss.StarterRibbonSpec(TAB, "Tools"))
        part.text = (
            '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="Loaded"><ribbon><tabs>'
            f'<tab id="tabLive" label="{tab}"><group id="grpLive" label="Tools">{buttons}</group></tab>'
            "</tabs></ribbon></customUI>"
        )

    def save(what: str, *, in_place: bool = True) -> None:
        results = []

        def work_() -> None:  # COM for the swap lives on the save's own thread, as in the editor
            with office_live.HostSwap(work) as swap:
                results.append(service.save_addin(draft, swap=swap))

        started = time.perf_counter()
        thread = threading.Thread(target=work_)
        thread.start()
        while thread.is_alive():  # this thread's Excel objects need their messages pumped
            pythoncom.PumpWaitingMessages()
            thread.join(0.005)
        times[what] = time.perf_counter() - started
        assert results and results[0].kind == "success", (what, results)
        details = results[0].details
        assert details.get("live_reloaded") is True, (what, details)
        assert bool(details.get("live_in_place")) is in_place, (what, details)
        assert bool(app.Interactive), what  # held during the save: the keyboard and mouse work again
        in_file = {m.current_name: m.body for m in DocumentService().open(work).modules}
        for component in app.Workbooks(work.name).VBProject.VBComponents:
            code = component.CodeModule
            count = int(code.CountOfLines)
            held = str(code.Lines(1, count)).splitlines() if count else []
            body = re.sub(r"(?m)^Attribute .*\n?", "", in_file.pop(str(component.Name)))
            assert office_live._same_code(office_live._lines("\n".join(held)), office_live._lines(body)), component.Name
        assert not in_file, (what, in_file)

    def run(macro: str, *args):
        return app.Run(f"'{work.name.replace(chr(39), chr(39) * 2)}'!{macro}", *args)

    def seen(label: str, *, click: bool = False) -> str:
        _switch_to(hwnd)
        out = _ribbon_button(_pid(hwnd), label, click=click)
        assert "FOUND" in out, out
        return out

    before = live_pids("EXCEL.EXE")
    pythoncom.CoInitialize()
    app = com.DispatchEx("Excel.Application")
    try:
        app.Visible = True
        app.Workbooks.Add()
        app.Workbooks.Open(str(work))
        hwnd = int(app.Hwnd)
        b1 = '<button id="b1" label="One" imageMso="HappyFace" onAction="Go"/>'
        b2 = '<button id="b2" label="Two" imageMso="Copy" onAction="Probe.Go"/>'

        module("Probe", PROBE)
        module("Spare", "Public Function Spare1() As Long\n    Spare1 = 1\nEnd Function\n")
        ribbon(b1 + b2)
        save("first save", in_place=False)
        assert "ORDER: One | Two" in seen("One", click=True)
        assert _run_until(lambda: run("Log"), "b1;False") == "b1;False"

        ribbon(b2 + b1.replace("One", "Uno") + '<button id="b3" getLabel="LabelOf"/>')
        save("move, relabel and add buttons")
        out = seen("Uno")
        assert "ORDER: Two | Uno | Dyn b3" in out and "WAS SELECTED" in out, out
        assert run("Log") == "b1;False"  # only the ribbon changed: the add-in's variables are as they were

        ribbon(b2)
        start = next(e.start for e in rs.element_tree(draft.xml_part_by_path(PART).text or "") if e.attr("id") == "b2")
        icon_service.set_custom_icon(draft, PART, start, icon_service.IconImage(PORT_ICON_PNG, 16, ""))
        save("custom icon, buttons deleted")
        out = seen("Two")
        assert re.search(r"ORDER: Two\s*$", out) and "WAS SELECTED" in out, out

        find("Spare").current_name = "Renamed"
        save("rename a module")
        assert run("Renamed.Spare1") == 1
        seen("Two", click=True)  # the ribbon object survived the code change
        assert _run_until(lambda: str(run("Log"))[-8:], "b2;False") == "b2;False"

        find("Renamed").is_deleted = True
        module("Tool", CLASS, ModuleDisplayKind.CLASS, 'Attribute VB_Name = "Tool"\nAttribute VB_PredeclaredId = True')
        module("Uses", "Public Function Uses1() As Long\n    Uses1 = Tool\nEnd Function\n")
        save("delete a module, add a class")
        assert run("Uses1") == 77

        form_service.edit_layout(draft, find("frmDemo"), lambda e: e.set_form_caption("Edited"))
        blank = form_service.add_blank_form(draft, "frmNew", "Fresh")
        form_service.edit_layout(draft, blank, lambda e: e.add_control("CommandButton", "cmdGo"))
        save("edit a form, add a form")
        assert run("FormInfo", "frmDemo") == "Edited/13" and run("FormInfo", "frmNew") == "Fresh/1"
        find("frmNew").is_deleted = True
        find("frmDemo").body += "\nPrivate Sub Extra()\nEnd Sub\n"
        save("delete a form, edit a form's code")
        assert run("FormInfo", "frmDemo") == "Edited/13"

        draft.added_references.append(LibraryReference("Scripting", "{420B2830-E718-11CF-893D-00A0C9054228}"))
        module("Refs", "Public Function Refs1() As String\n    Dim d As New Scripting.Dictionary\n"
                       '    d("k") = 5: Refs1 = d("k")\nEnd Function\n')
        save("add a reference")
        assert run("Refs1") == "5"

        log = tmp_path / "log.txt"
        write = f'    Open "{log}" For Append As #1: Print #1, "%s": Close #1\n'
        book = next(m for m in draft.modules if m.current_name == "ThisWorkbook")
        book.body = book.body.rstrip() + ("\n" if book.body.strip() else "") + (
            "Private Sub Workbook_Open()\n" + write % "open" + "End Sub\n"
            "Private Sub Workbook_BeforeClose(Cancel As Boolean)\n" + write % "before close" + "End Sub\n"
        )
        module("Auto", "Sub Auto_Open()\n" + write % "auto open" + "End Sub\nSub Auto_Close()\n"
               + write % "auto close" + "End Sub\n")
        save("add load-time code")
        find("Uses").body += "' changed\n"
        save("edit code of an add-in with load-time code")
        assert log.read_text().split("\n")[:-1] == ["open", "auto open", "auto close", "before close", "open", "auto open"]

        # Worksheets that come with an exported button, then changed and exported again.
        for what, price in (("export a button with its template", "10"), ("export the changed template again", "99")):
            exported = DocumentService().open(build_template_source(tmp_path / price / "Source.xlam", price=price))
            item = next(c for c in ps.portable_controls(exported) if c.control_id == "btnApply")
            plan = ps.plan_export(
                exported, draft, [ps.ExportItem.of_control(item)], suffix="_Live", check_references=False
            )
            assert plan.ok, plan.describe()
            ps.apply_port(draft, plan)
            save(what)
            book = app.Workbooks(work.name)
            assert [s.Name for s in book.Sheets][-2:] == ["TPL_INDEX", "TPL_A"]
            template = book.Worksheets("TPL_A")
            assert (template.Visible, template.CodeName) == (2, sc.book_of(draft).sheet_named("TPL_A").code_name)
            assert template.ChartObjects(1).Chart.SeriesCollection(1).Formula == "=SERIES(,TPL_A!$A$2,TPL_A!$B$2,1)"
            assert template.Comments.Count == 1 and template.ListObjects(1).Name == "tblPrices"
            assert template.Shapes("Logo").OnAction.endswith("LogoClick_Live")
            # The add-in's own function, a name that is in the other sheet, a formula that spills.
            assert [template.Range(a).Value for a in ("E2", "F2", "D4", "E3")] == [2 * float(price), float(price) / 2, 3, 6]
            assert not book.LinkSources(1) and book.IsAddin

        ribbon(b1, "Live Renamed")
        save("rename the tab")
        _switch_to(hwnd)
        tabs = _ribbon_button(_pid(hwnd), "One", click=False, tab="Live Renamed")
        assert "WAS SELECTED" in tabs and re.search(r"ORDER: One\s*$", tabs), tabs
        assert not [p.name for p in tmp_path.iterdir() if ".vbaae-live" in p.name]
        print("\n" + "\n".join(f"{seconds:6.2f}s  {what}" for what, seconds in times.items()))
    finally:
        app.DisplayAlerts = False
        for b in list(app.Workbooks):
            b.Close(False)
        app.Quit()
        app = b = None
        pythoncom.CoUninitialize()
        stop_new("EXCEL.EXE", before)


def test_powerpoint_add_macros_and_buttons_while_loaded(root, ui, tmp_path: Path):
    source = FIXTURES / "ppam" / "RealAddin.ppam"
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    live_pids, stop_new = _procs()
    before = live_pids("POWERPNT.EXE")
    if before:
        pytest.skip("PowerPoint runs one instance: close it before this test")
    import pythoncom
    import win32com.client as com

    work = tmp_path / "LiveAddin.ppam"
    shutil.copy2(source, work)
    pythoncom.CoInitialize()
    app = com.DispatchEx("PowerPoint.Application")
    try:
        app.Visible = -1
        app.AutomationSecurity = 1
        app.Presentations.Add(WithWindow=-1)
        addin = app.AddIns.Add(str(work))
        addin.Loaded = -1
        addin = None
        import win32gui

        # PowerPoint runs one instance (this test's), so its frame is the only one.
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        assert hwnd, "PowerPoint's window was not found"

        powerpoint = app

        def run(macro):
            return powerpoint.Run(f"{work.name}!{MODULE}.{macro}")

        window = mw.MainWindow(root)
        window.settings.live_reload = True  # GUI tests share a settings file
        times = _rounds(window, root, ui, "PowerPoint", run=run, hwnd=hwnd, work=work)
        loaded = [a for a in app.AddIns if Path(str(a.FullName)) == work]
        assert loaded and int(loaded[0].Loaded)
        print(f"\nPowerPoint live saves: {times[0]:.2f}s, {times[1]:.2f}s")
    finally:
        for a in list(app.AddIns):
            if Path(str(a.FullName)) == work:
                a.Loaded = 0
                app.AddIns.Remove(a.Name)
        for p in list(app.Presentations):
            p.Saved = -1
            p.Close()
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("POWERPNT.EXE", before)
