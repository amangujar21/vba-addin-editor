"""Live gate for copying between add-ins open in two tabs.

Two copies of the Office-authored fixture are opened as two tabs. The first
(the source) gets, through the editor, a module of macros, a class module, a
library reference (Microsoft Scripting Runtime) its code uses, and a ribbon tab
whose buttons run the macros (one with an imageMso, one with a custom icon). In
Excel it also gets cells, a formula calling one of its own functions, a defined
name, code in its sheet's module, and a macro that reads the sheet three ways
(tab name, defined name, code name). The source is saved. Its whole tab and
some macros are then copied into the second tab (the target) with the copy
dialog's plan, and the target is saved.

Real Excel / PowerPoint then load *both* add-ins at once and are asked:

- the copied macros run under their new names, and each add-in keeps its own
  state (the target's counter is not the source's);
- a macro name the source still uses resolves to the source alone (no clash);
- the copied code compiles against the reference the copy added;
- (Excel) the copied sheet is in the target under "<name> (<source>)", its
  formula calls the target's renamed function, its code module is bound to it,
  and the copied macro reads the copied sheet, not the target's own;
- both tabs are on the ribbon Office built, the copied one labelled
  "<label> (<target>)", and clicking the copied buttons runs the target's
  macros, the source's buttons the source's.

Needs ``VBAAE_LIVE_OFFICE=1`` and the fixtures from
``scripts/make_office_fixtures.py``. PowerPoint runs one instance, so its test
skips when PowerPoint is already open.
"""

from __future__ import annotations

import io
import re
import shutil
import time
import tkinter as tk
import zipfile
from pathlib import Path

import pytest
from test_live_reload_office import (  # shared live helpers (same folder)
    CLICKER,
    FIXTURES,
    OFFICE,
    _pid,
    _procs,
    _run_until,
    _switch_to,
)

from vba_addin_editor.adapters.pyopenvba_adapter import PyOpenVBAAdapter
from vba_addin_editor.domain.document import (
    LibraryReference,
    ModuleDisplayKind,
    ModuleDraft,
    new_module_id,
)
from vba_addin_editor.services import icon_service
from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui.ribbon_dialogs import ButtonSpec

pytestmark = [
    pytest.mark.live,
    pytest.mark.skipif(not OFFICE, reason="set VBAAE_LIVE_OFFICE=1 to drive real Office"),
]

PART = "customUI/customUI14.xml"
SOURCE_TAB = "VBAAE Source"
MODULE, CLASS, SHEETS = "CopyMacros", "CopyCounter", "CopySheets"
SCRIPTING = LibraryReference(
    "Scripting", "{420B2830-E718-11CF-893D-00A0C9054228}", 1, 0, 0,
    "C:\\Windows\\System32\\scrrun.dll", "Microsoft Scripting Runtime",
)
CODE = """Option Explicit

Public gHits As Long

Public Sub CopyHello(control As IRibbonControl)
    gHits = gHits + 1
End Sub

Public Sub CopyIcon(control As IRibbonControl)
    gHits = gHits + 1000
End Sub

Public Sub CopyPlain()
    Dim c As New CopyCounter
    gHits = gHits + c.Step
End Sub

Public Function CopyHits() As Long
    CopyHits = gHits
End Function

Public Function CopyWho() As String
    CopyWho = ThisName()
End Function

Private Function ThisName() As String
    ThisName = "copied code"
End Function

Public Function CopyWords() As Long
    Dim seen As New Scripting.Dictionary
    seen("a") = 1
    seen("b") = 2
    CopyWords = seen.Count
End Function
"""
SHEET_MODULE_CODE = """Public Sub CopyWhere()
    Me.Range("C1").Value = Me.Name
End Sub
"""
SHEET_DATA = (
    '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Rate</t></is></c><c r="B1"><v>0.2</v></c></row>'
    '<row r="2"><c r="A2" t="inlineStr"><is><t>Double</t></is></c><c r="B2"><f>CopyDouble(B1)</f><v>0.4</v></c>'
    "</row></sheetData>"
)


def _sheet_code(tab: str, code_name: str) -> str:
    """Excel-only macros: a worksheet function and a macro reading the sheet three ways."""
    return f"""Option Explicit

Public Function CopyDouble(ByVal x As Double) As Double
    CopyDouble = 2 * x
End Function

Public Function CopySheetValue() As Double
    Dim total As Double
    total = ThisWorkbook.Worksheets("{tab}").Range("B1").Value
    total = total + ThisWorkbook.Names("CopyRate").RefersToRange.Value
    total = total + {code_name}.Range("B1").Value
    CopySheetValue = total
End Function
"""
CLASS_CODE = """Option Explicit

Public Function Step() As Long
    Step = 10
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
    shown: list[str] = []

    def record(*args, **_kwargs):
        shown.append(str(args[1] if len(args) > 1 else ""))
        return True

    for name in ("showinfo", "showwarning", "showerror", "askyesno", "askokcancel"):
        monkeypatch.setattr(f"vba_addin_editor.ui.main_window.messagebox.{name}", record)
    monkeypatch.setattr("vba_addin_editor.ui.main_window.ask_review", lambda *_a, **_k: "save")
    return shown


def _png() -> bytes:
    from PIL import Image

    out = io.BytesIO()
    Image.new("RGBA", (32, 32), (220, 40, 40, 255)).save(out, "PNG")
    return out.getvalue()


def _module(name: str, body: str, *, standard: bool) -> ModuleDraft:
    return ModuleDraft(
        id=new_module_id(), origin_name=None, current_name=name, body=body,
        kind=ModuleDisplayKind.STANDARD if standard else ModuleDisplayKind.CLASS,
        pyopenvba_kind="standard" if standard else "other", is_new=True, is_deleted=False,
        destructive_ops_safe=True, can_delete=True, can_rename=True,
        project_item_kind="standard" if standard else "class",
    )


def _save(window: mw.MainWindow, root, shown: list[str]) -> None:
    window.save()
    root.update()
    result = window._last_result
    assert result is not None and result.kind == "success", (result, shown)
    assert not window.draft.is_dirty()


def _add_sheet_data(window: mw.MainWindow) -> tuple[str, str]:
    """Cells, a formula, a defined name and sheet-module code on the first worksheet, and a
    module of macros that use them, as a user adds them in the Package XML and Code views."""
    draft = window.draft
    book = sc.book_of(draft)
    assert book is not None
    sheet = book.worksheets()[0]
    assert sheet.code_name, "the fixture's first sheet has no code name"
    part, workbook = draft.xml_part_by_path(sheet.part), draft.xml_part_by_path(book.path)
    module = draft.find_current(sheet.code_name)
    assert part is not None and workbook is not None and module is not None
    sheet_text, found = re.subn(r"<sheetData\s*/>|<sheetData\b.*?</sheetData>", SHEET_DATA, part.text or "",
                                count=1, flags=re.DOTALL)
    assert found == 1
    name = f'<definedName name="CopyRate">{sc.sheet_reference((sheet.name,))}$B$1</definedName>'
    # Schema order: Office-authored add-ins carry <functionGroups> after <sheets>, and Excel
    # refuses a workbook whose <definedNames> comes before it.
    book_text = sc._insert_children(
        workbook.text or "", "definedNames", name, ("sheets", "functionGroups", "externalReferences")
    )
    macros = _module(SHEETS, _sheet_code(sheet.name, sheet.code_name), standard=True)

    def edit() -> None:
        part.text = sheet_text
        workbook.text = book_text
        kept = module.body.rstrip("\n")
        module.body = (kept + "\n\n" if kept.strip() else "") + SHEET_MODULE_CODE
        draft.modules.append(macros)

    window._batch_edit(edit)
    return sheet.name, sheet.code_name


def _make_source(window: mw.MainWindow, root, shown, *, excel: bool) -> None:
    """Macros, a class, a reference and a ribbon tab with two buttons, added through the editor
    (and in Excel, worksheet data and the macros that read it)."""
    draft = window.draft
    code, counter = _module(MODULE, CODE, standard=True), _module(CLASS, CLASS_CODE, standard=False)
    window._batch_edit(lambda: draft.modules.extend([code, counter]))
    window._batch_edit(lambda: draft.added_references.append(SCRIPTING))
    if excel:
        _add_sheet_data(window)
    assert window.apply_starter_ribbon(ss.StarterRibbonSpec(SOURCE_TAB, "Copy Tools"))
    for control_id, label, macro in (("btnCopyHello", "Copy Hello", "CopyHello"), ("btnCopyIcon", "Copy Icon", "CopyIcon")):
        part = draft.xml_part_by_path(PART)
        group = next(c for c in rs.find_containers(part.text, PART) if c.element == "group")
        window.apply_ribbon_button(code.id, macro, None, ButtonSpec(group, control_id, label, "HappyFace", "large", "", ""))
    part = draft.xml_part_by_path(PART)
    button = next(e for e in rs.element_tree(part.text) if e.attr("id") == "btnCopyIcon")
    assert window.apply_ribbon_icon(PART, button.start, icon_service.icon_from_bytes(_png()))
    assert rs.check_ribbon(draft) == []
    _save(window, root, shown)


def _copy(window: mw.MainWindow, source_tab, target_tab, monkeypatch, *, excel: bool) -> ps.PortPlan:
    """Export the whole tab and some macros (and in Excel the sheet macro) into the target."""
    source = source_tab.draft
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    seen: list[ps.PortPlan] = []

    def ask(src, tgt, *, preselect=(), title="", everything=False):
        assert src is source and tgt is target_tab.draft
        where = ps.port_targets(tgt, tab)[0]
        items = [
            ps.ExportItem.of_control(tab, where),
            ps.ExportItem.of_macro(MODULE, "CopyPlain"),
            ps.ExportItem.of_macro(MODULE, "CopyHits"),
            ps.ExportItem.of_macro(MODULE, "CopyWho"),
            ps.ExportItem.of_macro(MODULE, "CopyWords"),
        ]
        if excel:
            items.append(ps.ExportItem.of_macro(SHEETS, "CopySheetValue"))
        plan = ps.plan_export(src, tgt, items, suffix=ps.default_suffix(tgt))
        seen.append(plan)
        return plan

    monkeypatch.setattr(window, "ask_export", ask)
    assert window.select_tab(source_tab.key)
    assert window.export_to(target_tab.key)
    assert window.active_tab is target_tab
    plan = seen[0]
    assert plan.ok, plan.describe()
    return plan


def _click(pid: int, tab: str, label: str) -> str:
    import subprocess

    args = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(CLICKER),
            "-ProcessId", str(pid), "-Tab", tab, "-Button", label, "-Click"]
    run = subprocess.run(args, capture_output=True, text=True, timeout=90, check=False)
    return (run.stdout + run.stderr).strip()


def _check_package(path: Path) -> None:
    with zipfile.ZipFile(path) as package:
        names = package.namelist()
        rels = package.read("customUI/_rels/customUI14.xml.rels").decode("utf-8")
        ribbon = package.read(PART).decode("utf-8")
    assert any(n.startswith("customUI/images/") for n in names), names
    assert rs.IMAGE_REL_TYPE in rels and rs.LEGACY_IMAGE_REL_TYPE not in rels
    assert 'imageMso="HappyFace"' in ribbon


class Copied:
    """What the workflow copied, for the checks in Office."""

    def __init__(self, source: Path, target: Path, suffix: str, tab_label: str) -> None:
        self.source, self.target, self.suffix, self.tab_label = source, target, suffix, tab_label
        self.sheet = self.code_name = ""  # Excel: the copied sheet's tab and code name
        self.sheet_count = 0


def _workflow(root, ui, monkeypatch, tmp_path: Path, fixture: Path, extension: str) -> Copied:
    excel = extension == ".xlam"
    source_path = tmp_path / f"CopySource{extension}"
    target_path = tmp_path / f"CopyTarget{extension}"
    shutil.copy2(fixture, source_path)
    shutil.copy2(fixture, target_path)
    window = mw.MainWindow(root)
    assert window.load_path(target_path) and window.load_path(source_path)
    source_tab, target_tab = window.tab_for_path(source_path), window.tab_for_path(target_path)
    _make_source(window, root, ui, excel=excel)
    plan = _copy(window, source_tab, target_tab, monkeypatch, excel=excel)
    suffix = ps.default_suffix(target_tab.draft)
    macros = {old: new for what, old, new in plan.renames if what == "macro"}
    assert macros.get("CopyHello") == f"CopyHello{suffix}", plan.renames
    assert macros.get("CopyPlain") == f"CopyPlain{suffix}" and macros.get("CopyWords") == f"CopyWords{suffix}"
    draft = target_tab.draft
    assert [r.guid for r in draft.added_references] == [SCRIPTING.guid], plan.describe()
    # Both tabs on one ribbon: the copy is labelled with the target's name.
    copied = Copied(source_path, target_path, suffix, f"{SOURCE_TAB} ({target_path.stem})")
    assert f'label="{copied.tab_label}"' in draft.xml_part_by_path(PART).text
    if excel:
        book = sc.book_of(draft)
        source_book = sc.book_of(source_tab.draft)
        assert book is not None and source_book is not None
        first = source_book.worksheets()[0]
        copied.sheet = f"{first.name} ({source_path.stem})"  # the target has a sheet of that name
        sheet = book.sheet_named(copied.sheet)
        assert sheet is not None, [s.name for s in book.sheets]
        copied.code_name, copied.sheet_count = sheet.code_name, len(book.worksheets())
        assert copied.code_name and copied.code_name.casefold() != first.code_name.casefold()
        assert macros.get("CopyDouble") == f"CopyDouble{suffix}"  # its formula uses it
        assert f"<f>CopyDouble{suffix}(B1)</f>" in book.part_text(sheet.part)
        code = draft.find_current(SHEETS).body
        assert f'ThisWorkbook.Worksheets("{copied.sheet}")' in code
        assert f"total = total + {copied.code_name}.Range" in code
        assert 'Me.Range("C1").Value = Me.Name' in draft.find_current(copied.code_name).body
    _save(window, root, ui)
    _check_package(target_path)
    body = target_tab.draft.find_current(MODULE).body
    assert f"Public Sub CopyPlain{suffix}()" in body and "Private Function ThisName" in body
    assert "Dim seen As New Scripting.Dictionary" in body
    assert target_tab.draft.find_current(CLASS) is not None
    assert SCRIPTING.guid in {r.guid for r in PyOpenVBAAdapter().declared_references(target_path)}
    return copied


def _assert_in_office(run, src: str, tgt: str, copied: Copied, pid: int, hwnd: int) -> None:
    suffix = copied.suffix
    # Copied macros run under their new names; each add-in keeps its own state.
    assert _run_until(lambda: run(f"{tgt}!CopyWho{suffix}"), "copied code") == "copied code"
    # Both compile against Microsoft Scripting Runtime: the source's saved reference, the
    # target's added by the copy.
    assert run(f"{src}!{MODULE}.CopyWords") == 2
    assert run(f"{tgt}!CopyWords{suffix}") == 2
    run(f"{tgt}!CopyPlain{suffix}")
    assert run(f"{tgt}!CopyHits{suffix}") == 10
    assert run(f"{src}!{MODULE}.CopyHits") == 0
    # The name the source keeps runs the source's macro.
    run(f"{src}!CopyPlain")
    assert run(f"{src}!{MODULE}.CopyHits") == 10 and run(f"{tgt}!CopyHits{suffix}") == 10
    # Both tabs are on the ribbon; each add-in's buttons run its own macros.
    _switch_to(hwnd)
    assert "CLICKED" in (out := _click(pid, copied.tab_label, "Copy Hello")), out
    assert _run_until(lambda: run(f"{tgt}!CopyHits{suffix}"), 11) == 11
    assert "CLICKED" in (out := _click(pid, copied.tab_label, "Copy Icon")), out
    assert _run_until(lambda: run(f"{tgt}!CopyHits{suffix}"), 1011) == 1011
    assert "CLICKED" in (out := _click(pid, SOURCE_TAB, "Copy Hello")), out
    assert _run_until(lambda: run(f"{src}!{MODULE}.CopyHits"), 11) == 11
    assert run(f"{tgt}!CopyHits{suffix}") == 1011


def _assert_sheets_in_excel(app, copied: Copied) -> None:
    """The copied sheet, its formula, name and code module work in the target, apart from the source."""
    src, tgt, suffix = f"'{copied.source.name}'", f"'{copied.target.name}'", copied.suffix
    # Tab name, defined name and code name all reach the copied sheet (0.2 three times),
    # not the target's own sheet of the source's name (empty).
    assert abs(app.Run(f"{tgt}!CopySheetValue{suffix}") - 0.6) < 1e-9
    assert abs(app.Run(f"{src}!{SHEETS}.CopySheetValue") - 0.6) < 1e-9
    # The copied code module is the sheet's own: Me is that worksheet. (Application.Run does
    # not hand back a sheet-module function's value, so the macro writes it into a cell.)
    app.Run(f"{tgt}!{copied.code_name}.CopyWhere")
    book = app.Workbooks(copied.target.name)
    assert book.Worksheets(copied.sheet).Range("C1").Value == copied.sheet
    assert book.Worksheets.Count == copied.sheet_count
    cell = book.Worksheets(copied.sheet).Range("B2")
    assert cell.Formula == f"=CopyDouble{suffix}(B1)"
    cell.Calculate()
    assert abs(cell.Value - 0.4) < 1e-9  # the target's renamed function, not #NAME?


def test_excel_copy_between_two_open_add_ins(root, ui, monkeypatch, tmp_path: Path):
    fixture = FIXTURES / "xlam" / "RealAddin.xlam"
    if not fixture.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    copied = _workflow(root, ui, monkeypatch, tmp_path, fixture, ".xlam")
    source, target = copied.source, copied.target
    import pythoncom
    import win32com.client as com

    live_pids, stop_new = _procs()
    before = live_pids("EXCEL.EXE")
    pythoncom.CoInitialize()
    app = com.DispatchEx("Excel.Application")
    try:
        app.Visible = True
        app.Workbooks.Add()
        for path in (source, target):
            assert app.Workbooks.Open(str(path)).IsAddin
        excel = app
        _assert_sheets_in_excel(excel, copied)
        _assert_in_office(
            lambda macro: excel.Run(macro), f"'{source.name}'", f"'{target.name}'", copied,
            _pid(int(app.Hwnd)), int(app.Hwnd),
        )
    finally:
        app.DisplayAlerts = False
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("EXCEL.EXE", before)


def test_powerpoint_copy_between_two_open_add_ins(root, ui, monkeypatch, tmp_path: Path):
    fixture = FIXTURES / "ppam" / "RealAddin.ppam"
    if not fixture.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    live_pids, stop_new = _procs()
    before = live_pids("POWERPNT.EXE")
    if before:
        pytest.skip("PowerPoint runs one instance: close it before this test")
    copied = _workflow(root, ui, monkeypatch, tmp_path, fixture, ".ppam")
    source, target = copied.source, copied.target
    import pythoncom
    import win32com.client as com
    import win32gui

    pythoncom.CoInitialize()
    app = com.DispatchEx("PowerPoint.Application")
    try:
        app.Visible = -1
        app.AutomationSecurity = 1
        app.Presentations.Add(WithWindow=-1)
        for path in (source, target):
            app.AddIns.Add(str(path)).Loaded = -1
        time.sleep(1)
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        assert hwnd, "PowerPoint's window was not found"
        powerpoint = app
        _assert_in_office(
            lambda macro: powerpoint.Run(macro), source.name, target.name, copied, _pid(hwnd), hwnd
        )
    finally:
        for addin in list(app.AddIns):
            if Path(str(addin.FullName)) in (source, target):
                addin.Loaded = 0
                app.AddIns.Remove(addin.Name)
        for presentation in list(app.Presentations):
            presentation.Saved = -1
            presentation.Close()
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("POWERPNT.EXE", before)
