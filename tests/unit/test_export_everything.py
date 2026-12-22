"""Export everything: the whole add-in, its startup code, built-in ribbon places, shared state."""

from __future__ import annotations

import shutil
import zipfile
from pathlib import Path

import pytest
from conftest import build_port_source, build_xlam, build_xlam_with_ribbon
from helpers import make_service
from pyopenvba import ExcelFile, PowerPointFile
from pyopenvba.vba import VBAModuleKind

from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services.document_service import DocumentService

PART = "customUI/customUI14.xml"
NS = "http://schemas.microsoft.com/office/2009/07/customui"


def _crlf(text: str) -> str:
    return text.replace("\n", "\r\n")


def _addin(
    path: Path,
    modules: dict[str, str],
    *,
    ribbon: str | None = None,
    book: str | None = None,
    classes: dict[str, str] | None = None,
    powerpoint: bool = False,
) -> Path:
    """An add-in made by pyOpenVBA from Office's blank template: modules, ThisWorkbook code, a ribbon."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".ppam":  # pyOpenVBA writes .pptm; the tests use it as an add-in
        made = _addin(path.with_suffix(".pptm"), modules, ribbon=ribbon, classes=classes, powerpoint=True)
        shutil.copy2(made, path)
        return path
    host_cls = PowerPointFile if powerpoint else ExcelFile
    with host_cls.create_new(path) as host:
        if book is not None:
            host.set_module("ThisWorkbook", _crlf(book))
        project = host.vba_project()
        for name, code in modules.items():
            project.add_module(name, _crlf(code))
        for name, code in (classes or {}).items():
            project.add_module(name, _crlf(code), kind=VBAModuleKind.other)
        host.save()
    if ribbon is not None:
        with zipfile.ZipFile(path, "a") as package:
            package.writestr(PART, ribbon.encode("utf-8"))
        _link_ribbon(path)
    return path


def _link_ribbon(path: Path) -> None:
    """Add the root relationship to customUI14.xml (pyOpenVBA's template has none)."""
    with zipfile.ZipFile(path) as package:
        members = {name: package.read(name) for name in package.namelist()}
    rels = members["_rels/.rels"].decode("utf-8")
    if "customUI14.xml" not in rels:
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="rIdUI14" Type="http://schemas.microsoft.com/office/2007/relationships/'
            'ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>',
        )
        members["_rels/.rels"] = rels.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for name, data in members.items():
            package.writestr(name, data)


def _open(path: Path):
    return DocumentService().open(path)


def _body(draft, name: str) -> str:
    module = draft.find_current(name)
    assert module is not None, [m.current_name for m in draft.modules]
    return module.body


def _apply_save_reopen(target, plan):
    assert plan.ok, plan.describe()
    ps.apply_port(target, plan)
    result = make_service().save_addin(target)
    assert result.kind == "success", (result.kind, getattr(result, "message", ""))
    return _open(target.baseline.path)


# -- everything --------------------------------------------------------------------------------


def test_everything_lists_and_copies_the_whole_add_in(tmp_path: Path):
    source = _open(build_port_source(tmp_path / "src" / "Source.xlam"))
    target = _open(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam"))
    items, notes = ps.everything(source, target)
    kinds = sorted({item.kind for item in items})
    assert kinds == ["control", "module"] and notes == []
    tab = next(item for item in items if item.kind == "control")
    assert tab.control.element == "tab" and tab.where.container.element == "tabs"
    assert {item.module for item in items if item.kind == "module"} >= {"RibbonCode", "Helpers", "Counter"}

    plan = ps.plan_everything(source, target, suffix="_R", check_references=False)
    assert plan.ok, plan.describe()
    ribbon = plan.draft.xml_part_by_path(PART).text
    # The copied tab is told apart from the source's by its label.
    assert '<tab id="tabSrc" label="Source (Ribbon)">' in ribbon
    assert 'onAction="RunReport_R"' in ribbon and 'onAction="Unrelated_R"' in ribbon
    # Every public procedure has a name of its own: nothing is shared with Source.xlam.
    code, helpers = _body(plan.draft, "RibbonCode"), _body(plan.draft, "Helpers")
    for name in ("RunReport_R", "AfterReport_R", "Unrelated_R", "OnLoadRibbon_R"):
        assert f"Public Sub {name}(" in code
    assert "Public Function Utility_R()" in helpers and "Public Function NotNeeded_R()" in helpers
    assert rs.new_issues(plan.draft) == []

    reopened = _apply_save_reopen(target, plan)
    assert "Public Sub RunReport_R(control As IRibbonControl)" in _body(reopened, "RibbonCode")
    assert reopened.find_current("Counter") is not None
    assert rs.new_issues(reopened) == []
    assert 'label="Source (Ribbon)"' in reopened.xml_part_by_path(PART).text


def test_everything_into_an_add_in_without_a_ribbon(tmp_path: Path):
    source = _open(build_port_source(tmp_path / "src" / "Source.xlam"))
    target = _open(build_xlam(tmp_path / "work" / "Plain.xlam"))
    plan = ps.plan_everything(source, target, suffix="_P", check_references=False)
    assert plan.ok, plan.describe()
    ribbon = plan.draft.xml_part_by_path(PART)
    assert ribbon is not None and ribbon.is_new
    assert '<tab id="tabSrc" label="Source (Plain)">' in ribbon.text
    reopened = _apply_save_reopen(target, plan)
    assert rs.new_issues(reopened) == []
    with zipfile.ZipFile(target.baseline.path) as package:
        assert "customUI14.xml" in package.read("_rels/.rels").decode("utf-8")
        assert "customUI/images/btnReport.png" in package.namelist()


def test_second_export_adds_to_what_the_first_copied(tmp_path: Path):
    source = _open(build_port_source(tmp_path / "src" / "Source.xlam"))
    target_path = build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam")
    target = _open(target_path)
    macro = [ps.ExportItem.of_macro("Helpers", "BuildReport")]
    _apply_save_reopen(target, ps.plan_export(source, target, macro, suffix="_R", check_references=False))
    target = _open(target_path)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("RibbonCode", "RunReport")], suffix="_Two", check_references=False)
    assert plan.ok, plan.describe()
    # RunReport calls BuildReport and Utility: the first export's copies serve it, under their names.
    helpers = [m for m in plan.draft.modules if "Utility" in m.body and "Sub BuildReport" in m.body]
    assert [m.current_name for m in helpers] == [m.current_name for m in target.modules if "Utility" in m.body]
    assert helpers[0].body == target.find_current(helpers[0].current_name).body  # nothing in it changed
    assert "BuildReport_R" in next(m.body for m in plan.draft.modules if "RunReport_Two" in m.body)
    assert plan.outcomes == {"m:RibbonCode.RunReport": ps.NEW}


# -- the source ribbon's onLoad ------------------------------------------------------------------

FLAG_RIBBON = f"""<customUI xmlns="{NS}" onLoad="StartUp">
  <ribbon>
    <tabs>
      <tab id="tabFlag" label="Flag">
        <group id="grpFlag" label="Flag">
          <button id="btnRun" label="Run" onAction="RunIt" imageMso="HappyFace" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""

FLAG_CODE = """Option Explicit
Private gRibbon As IRibbonUI
Private gReady As Boolean

Public Sub StartUp(ribbon As IRibbonUI)
    Set gRibbon = ribbon
    gReady = True
End Sub

Public Sub RunIt(control As IRibbonControl)
    If Not gReady Then Exit Sub
    gRibbon.InvalidateControl "btnRun"
    MsgBox "ran"
End Sub
"""


def _on_load_of(draft) -> str:
    root = rs.root_element(draft.xml_part_by_path(PART).text)
    return rs.unescape(root.attr("onLoad") or "")


def _procedure_body(draft, name: str) -> str:
    for module in draft.modules:
        body = module.body
        at = body.lower().find(f"sub {name.lower()}(")
        if at != -1:
            return body[at : body.lower().index("end sub", at)]
    raise AssertionError(f"no Sub {name}")


def test_everything_runs_the_copied_on_load(tmp_path: Path):
    """The source onLoad sets a flag its button checks: the target ribbon must run its copy."""
    source = _open(_addin(tmp_path / "src" / "Flag.xlam", {"FlagCode": FLAG_CODE}, ribbon=FLAG_RIBBON))
    target = _open(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam"))
    plan = ps.plan_everything(source, target, suffix="_R", check_references=False)
    assert plan.ok, plan.describe()
    on_load = _on_load_of(plan.draft)
    assert on_load and "gReady = True" in _procedure_body(plan.draft, on_load)
    # The copy sets the ribbon variable itself: no second hook for it.
    assert not any("RibbonLoaded" in m.body for m in plan.draft.modules)
    assert rs.new_issues(plan.draft) == []
    reopened = _apply_save_reopen(target, plan)
    assert _on_load_of(reopened) == on_load
    assert "gReady = True" in _procedure_body(reopened, on_load)


def test_target_on_load_calls_the_copied_one(tmp_path: Path):
    source = _open(_addin(tmp_path / "src" / "Flag.xlam", {"FlagCode": FLAG_CODE}, ribbon=FLAG_RIBBON))
    own = f"""<customUI xmlns="{NS}" onLoad="Mine"><ribbon><tabs><tab id="tabMine" label="Mine">
<group id="grpMine" label="Mine"><button id="btnMine" label="Mine" imageMso="Help" /></group></tab></tabs></ribbon>
</customUI>"""
    target = _open(_addin(tmp_path / "work" / "Mine.xlam", {"Main": "Public Sub Mine(r As IRibbonUI): End Sub\n"},
                          ribbon=own))
    plan = ps.plan_everything(source, target, suffix="_M", check_references=False)
    assert plan.ok, plan.describe()
    assert _on_load_of(plan.draft) == "Mine"
    main = _body(plan.draft, "Main")
    assert main.startswith("Public Sub Mine(r As IRibbonUI)\n    StartUp_M r\nEnd Sub"), main
    assert any("Mine (the onLoad, in Main) now calls StartUp_M" in line for line in plan.summary)
    _apply_save_reopen(target, plan)


def test_one_button_without_its_on_load_is_reported(tmp_path: Path):
    source = _open(_addin(tmp_path / "src" / "Flag.xlam", {"FlagCode": FLAG_CODE}, ribbon=FLAG_RIBBON))
    target = _open(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam"))
    button = next(c for c in ps.portable_controls(source) if c.control_id == "btnRun")
    targets = ps.port_targets(target, button)
    plan = ps.plan_port(source, target, button, targets[ps.default_target(button, targets)], suffix="_R",
                        check_references=False)
    assert plan.ok, plan.describe()
    assert any("onLoad StartUp also sets gReady" in w for w in plan.warnings), plan.warnings
    # The ribbon variable still gets its hook.
    assert _on_load_of(plan.draft).startswith("RibbonLoaded")


# -- built-in places in the ribbon --------------------------------------------------------------

BUILTIN_RIBBON = f"""<customUI xmlns="{NS}">
  <commands>
    <command idMso="FileSave" onAction="SaveCheck" />
  </commands>
  <ribbon>
    <tabs>
      <tab idMso="TabHome">
        <group id="grpQuick" label="Quick" insertAfterMso="GroupClipboard">
          <button id="btnQuick" label="Quick" onAction="QuickRun" imageMso="HappyFace" />
          <button idMso="Copy" />
        </group>
        <group idMso="GroupFont" visible="false" />
      </tab>
    </tabs>
  </ribbon>
  <contextMenus>
    <contextMenu idMso="ContextMenuCell">
      <button id="btnCellTool" label="Cell Tool" onAction="CellTool" insertBeforeMso="Cut" />
    </contextMenu>
  </contextMenus>
</customUI>
"""

BUILTIN_CODE = """Option Explicit
Public Sub QuickRun(control As IRibbonControl)
    MsgBox "quick"
End Sub
Public Sub CellTool(control As IRibbonControl)
    MsgBox "cell"
End Sub
Public Sub SaveCheck(control As IRibbonControl, ByRef cancelDefault)
    cancelDefault = False
End Sub
"""


def test_built_in_places_are_matched_or_added(tmp_path: Path):
    source = _open(_addin(tmp_path / "src" / "Builtin.xlam", {"Quick": BUILTIN_CODE}, ribbon=BUILTIN_RIBBON))
    target = _open(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam"))
    controls = {c.control_id: c for c in ps.portable_controls(source)}
    assert controls["grpQuick"].home == (("ribbon", ""), ("tabs", ""), ("tab", "TabHome"))
    assert controls["btnCellTool"].home == (("contextMenus", ""), ("contextMenu", "ContextMenuCell"))
    assert controls["FileSave"].builtin and controls["GroupFont"].builtin
    group_targets = ps.port_targets(target, controls["grpQuick"])
    assert not group_targets[0].exists and "Built-in tab TabHome" in group_targets[0].describe()
    assert ps.default_target(controls["grpQuick"], group_targets) == 0

    plan = ps.plan_everything(source, target, suffix="_R", check_references=False)
    assert plan.ok, plan.describe()
    ribbon = plan.draft.xml_part_by_path(PART).text
    elements = rs.element_tree(ribbon)
    names = [rs.local_name(e.name) for e in elements if e.parent == 0]
    assert names == ["commands", "ribbon", "contextMenus"]  # schema order kept
    home = next(e for e in elements if e.attr("idMso") == "TabHome")
    assert rs.local_name(elements[home.parent].name) == "tabs"
    assert '<group id="grpQuick" label="Quick (Ribbon)">' in ribbon  # on a built-in tab: told apart
    assert 'insertAfterMso' not in ribbon and 'insertBeforeMso' not in ribbon
    assert '<group idMso="GroupFont" visible="false" />' in ribbon
    assert '<command idMso="FileSave" onAction="SaveCheck_R" />' in ribbon
    assert 'onAction="CellTool_R"' in ribbon and 'onAction="QuickRun_R"' in ribbon
    assert any("FileSave" in w and "only one" in w for w in plan.warnings)
    assert rs.new_issues(plan.draft) == []
    reopened = _apply_save_reopen(target, plan)
    assert rs.new_issues(reopened) == []

    # Exporting again finds the places it made; the built-in tweaks are not doubled.
    plan = ps.plan_everything(source, reopened, suffix="_Two", check_references=False)
    assert plan.ok, plan.describe()
    ribbon = plan.draft.xml_part_by_path(PART).text
    assert ribbon.count('idMso="TabHome"') == 1 and ribbon.count("<contextMenus>") == 1
    assert ribbon.count('idMso="FileSave"') == 1 and ribbon.count('idMso="GroupFont"') == 1
    # Nothing changed in the source, so nothing changes here.
    assert ribbon == reopened.xml_part_by_path(PART).text
    assert [m.body for m in plan.draft.modules] == [m.body for m in reopened.modules]
    assert set(plan.outcomes.values()) == {ps.SAME}, plan.outcomes


def test_group_on_a_built_in_tab_the_target_has(tmp_path: Path):
    source = _open(_addin(tmp_path / "src" / "Builtin.xlam", {"Quick": BUILTIN_CODE}, ribbon=BUILTIN_RIBBON))
    target_ribbon = f"""<customUI xmlns="{NS}">
  <ribbon>
    <tabs>
      <tab idMso="TabHome">
        <group id="grpMine" label="Mine">
          <button id="btnMine" label="Mine" imageMso="Help" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""
    target = _open(build_xlam_with_ribbon(tmp_path / "work" / "Mine.xlam", target_ribbon))
    group = next(c for c in ps.portable_controls(source) if c.control_id == "grpQuick")
    targets = ps.port_targets(target, group)
    assert targets[0].exists and targets[0].path[-1] == ("tab", "TabHome")
    plan = ps.plan_port(source, target, group, targets[0], suffix="_M", check_references=False)
    assert plan.ok, plan.describe()
    ribbon = plan.draft.xml_part_by_path(PART).text
    assert ribbon.count('idMso="TabHome"') == 1
    home = ribbon.split('<tab idMso="TabHome">')[1].split("</tab>")[0]
    assert 'id="grpMine"' in home and '<group id="grpQuick" label="Quick (Mine)">' in home


# -- startup and shutdown code ------------------------------------------------------------------

SOURCE_BOOK = """Private WithEvents App As Application
Public Greeting As String

Private Sub Workbook_Open()
    Set App = Application
    Greeting = "hi " & Me.Name & Worksheets.Count
    Init Me
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Cleanup
End Sub

Private Sub App_NewWorkbook(ByVal Wb As Workbook)
    Debug.Print Me.Greeting
End Sub
"""

SOURCE_TOOLS = """Option Explicit
Private Const APP_KEY As String = "SrcTools"

Public Sub Init(wb As Workbook)
    Debug.Print ThisWorkbook.Greeting, ThisWorkbook.Path
    SaveSetting APP_KEY, "Main", "Opened", "1"
End Sub

Public Sub Cleanup()
    DeleteSetting "SrcTools"
    On Error Resume Next
    Application.CommandBars("Src Bar").Delete
    Application.CommandBars("Cell").Controls("Src Item").Delete
End Sub

Public Sub MakeBar()
    Dim bar As CommandBar
    Set bar = Application.CommandBars.Add(Name:="Src Bar", Temporary:=True)
    With bar.Controls.Add(Type:=msoControlButton)
        .Caption = "Src Item"
        .Tag = "SrcTag"
        .OnAction = "Cleanup"
    End With
    Set bar = Nothing
    Debug.Print Application.CommandBars.FindControl(Tag:="SrcTag") Is Nothing
End Sub

Sub Auto_Open()
    Application.OnKey "^+T", "Cleanup"
    MakeBar
End Sub
"""


def _startup_pair(tmp_path: Path, *, target_book: str | None, target_main: str | None):
    source = _open(_addin(tmp_path / "src" / "Source.xlam", {"Tools": SOURCE_TOOLS}, book=SOURCE_BOOK))
    modules = {"Main": target_main} if target_main else {}
    target = _open(_addin(tmp_path / "work" / "Target.xlam", modules, book=target_book))
    return source, target


def test_startup_code_runs_from_the_target_workbook(tmp_path: Path):
    source, target = _startup_pair(
        tmp_path,
        target_book='Private Sub Workbook_Open()\n    MsgBox "target"\nEnd Sub\n',
        target_main="Sub Auto_Open()\n    If Weekday(Now) = 0 Then Exit Sub\n    MsgBox \"t\"\nEnd Sub\n",
    )
    assert "ThisWorkbook (Workbook_Open, Workbook_BeforeClose)" in ps.startup_code(source)
    assert "Tools.Auto_Open" in ps.startup_code(source)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_startup()], suffix="_Target", check_references=False)
    assert plan.ok, plan.describe()
    draft = plan.draft

    klass = draft.find_current("SourceWorkbook")
    assert klass is not None and klass.project_item_kind == "class"
    assert "Private WithEvents App As Application" in klass.body
    assert "Public Sub Workbook_Open()" in klass.body  # called from the target's ThisWorkbook
    assert 'Greeting = "hi " & ThisWorkbook.Name & ThisWorkbook.Worksheets.Count' in klass.body
    assert "Init_Target ThisWorkbook" in klass.body
    assert "Debug.Print Me.Greeting" in klass.body  # its own member stays Me
    holder = _body(draft, "SourceStartup")
    assert "Public SourceBook As New SourceWorkbook" in holder

    book = _body(draft, "ThisWorkbook")
    assert 'MsgBox "target"\n    SourceBook.Workbook_Open\nEnd Sub' in book
    assert "Private Sub Workbook_BeforeClose(Cancel As Boolean)\n    SourceBook.Workbook_BeforeClose Cancel\nEnd Sub" in book

    tools = _body(draft, "Tools")
    assert "Debug.Print SourceBook.Greeting, ThisWorkbook.Path" in tools
    assert "Sub Auto_Open_Target()" in tools  # the target has its own Auto_Open ...
    main = _body(draft, "Main")
    # ... which calls the copy first, as it can leave early.
    assert main.index("Auto_Open_Target") < main.index("Exit Sub")

    reopened = _apply_save_reopen(target, plan)
    assert "SourceBook.Workbook_Open" in _body(reopened, "ThisWorkbook")
    assert reopened.find_current("SourceWorkbook").project_item_kind == "class"


def _statements_outside_procedures(body: str) -> list[str]:
    """Executable lines at module level: VBA refuses to compile them."""
    toks = ps._lex(body)
    return [
        body[line.start : line.end].strip()
        for item in ps._parse_items(body, toks)
        if item.kind == "decl"
        for line in ps._logical_lines(body, toks)
        if item.code_start <= line.start < item.end and ps._classify(line.toks)[0] == "other"
    ]


def test_calls_go_inside_one_line_procedures(tmp_path: Path):
    source, target = _startup_pair(
        tmp_path,
        target_book=(
            'Private Sub Workbook_Open(): MsgBox "target": End Sub\n'
            "Private Sub Workbook_BeforeClose(Cancel As Boolean): End Sub\n"
        ),
        target_main='Sub Auto_Open(): If Weekday(Now) = 0 Then Exit Sub\n    MsgBox "t"\nEnd Sub\n',
    )
    plan = ps.plan_export(source, target, [ps.ExportItem.of_startup()], suffix="_Target", check_references=False)
    assert plan.ok, plan.describe()
    book = _body(plan.draft, "ThisWorkbook")
    assert book.startswith(
        'Private Sub Workbook_Open()\n    MsgBox "target"\n    SourceBook.Workbook_Open\nEnd Sub\n'
        "Private Sub Workbook_BeforeClose(Cancel As Boolean)\n    SourceBook.Workbook_BeforeClose Cancel\nEnd Sub\n"
    ), book
    main = _body(plan.draft, "Main")
    # It can leave early: the call goes first, before the statement on the declaration line.
    assert main.startswith("Sub Auto_Open()\n    Auto_Open_Target\n    If Weekday(Now) = 0 Then Exit Sub\n"), main
    for name in ("ThisWorkbook", "Main"):
        assert _statements_outside_procedures(_body(plan.draft, name)) == []
    reopened = _apply_save_reopen(target, plan)
    assert _statements_outside_procedures(_body(reopened, "ThisWorkbook")) == []


def test_one_line_procedure_is_one_item():
    body = 'Sub A(): x = 1: End Sub\nSub B()\n    y = 2: End Sub\nPublic Z As Long\n'
    items = ps._parse_items(body, ps._lex(body))
    assert [(it.kind, sorted(it.names)) for it in items] == [
        ("proc", ["a"]), ("proc", ["b"]), ("decl", ["z"])
    ]


def test_auto_open_keeps_its_name_when_the_target_has_none(tmp_path: Path):
    source, target = _startup_pair(tmp_path, target_book=None, target_main=None)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_startup()], suffix="_Target", check_references=False)
    assert plan.ok, plan.describe()
    assert "\nSub Auto_Open()" in _body(plan.draft, "Tools")
    book = _body(plan.draft, "ThisWorkbook")
    assert "Private Sub Workbook_Open()\n    SourceBook.Workbook_Open\nEnd Sub" in book


def test_shared_state_gets_names_of_its_own(tmp_path: Path):
    source, target = _startup_pair(tmp_path, target_book=None, target_main=None)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_module("Tools")], suffix="_Target", check_references=False)
    assert plan.ok, plan.describe()
    tools = _body(plan.draft, "Tools")
    # Registry settings: the constant and the literal both follow.
    assert 'Private Const APP_KEY As String = "SrcTools_Target"' in tools
    assert 'DeleteSetting "SrcTools_Target"' in tools
    # The toolbar it makes, and its tag; built-in toolbars ("Cell") and captions keep theirs.
    assert 'CommandBars.Add(Name:="Src Bar (Target)", Temporary:=True)' in tools
    assert 'CommandBars("Src Bar (Target)").Delete' in tools
    assert 'CommandBars("Cell").Controls("Src Item").Delete' in tools
    assert '.Tag = "SrcTag_Target"' in tools and 'FindControl(Tag:="SrcTag_Target")' in tools
    assert '.OnAction = "Cleanup_Target"' in tools
    renames = {(what, old) for what, old, _new in plan.renames}
    assert {("registry settings", "SrcTools"), ("toolbar", "Src Bar"), ("control tag", "SrcTag")} <= renames
    # A keyboard shortcut cannot be split between the two: said.
    assert any('"^+T"' in w and "loaded last" in w for w in plan.warnings)


def test_workbook_events_are_not_copied_into_powerpoint(tmp_path: Path):
    source = _open(_addin(tmp_path / "src" / "Source.xlam", {"Tools": SOURCE_TOOLS}, book=SOURCE_BOOK))
    target = _open(_addin(tmp_path / "work" / "Target.ppam", {}, powerpoint=True))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_startup()], suffix="_T", check_references=False)
    assert plan.ok, plan.describe()
    assert plan.draft.find_current("SourceWorkbook") is None
    assert any("only runs in Excel" in w for w in plan.warnings)
    assert "\nSub Auto_Open()" in _body(plan.draft, "Tools")  # PowerPoint runs Auto_Open too


# -- PowerPoint ------------------------------------------------------------------------------------


@pytest.mark.parametrize("suffix", [".ppam", ".pptm"])
def test_everything_between_powerpoint_add_ins(tmp_path: Path, suffix: str):
    made = build_port_source(tmp_path / "src" / "Source.pptm", powerpoint=True)
    source = _open(shutil.copy2(made, tmp_path / "src" / f"Source{suffix}") if suffix == ".ppam" else made)
    target = _open(_addin(tmp_path / "work" / f"Deck{suffix}", {"Mine": "Public Sub Auto_Open()\nEnd Sub\n"}, powerpoint=True))
    plan = ps.plan_everything(source, target, suffix="_D", check_references=False)
    assert plan.ok, plan.describe()
    reopened = _apply_save_reopen(target, plan)
    assert rs.new_issues(reopened) == []
    assert "Public Sub RunReport_D(control As IRibbonControl)" in _body(reopened, "RibbonCode")
    assert '<tab id="tabSrc" label="Source (Deck)">' in reopened.xml_part_by_path(PART).text


# -- strings that only look like ribbon XML -------------------------------------------------------

JOBS = """Option Explicit

Public Function CountInvoiceJobs(ByVal externalDoc As Object) As Long
    CountInvoiceJobs = externalDoc.SelectNodes({query}).Length
End Function
"""
INVOICE = """
Public Sub ProcessInvoice({params})
End Sub
"""
REPORTED_QUERY = "\"//job[@onAction='ProcessInvoice']\""
JOB_XML = '<batch><job onAction="ProcessInvoice"/></batch>'


def _query_line(body: str) -> str:
    return next(line.strip() for line in body.splitlines() if "SelectNodes(" in line)


def _matches(query_line: str, xml: str) -> int:
    """How many elements of ``xml`` the query in ``query_line`` (its strings joined) selects."""
    import xml.etree.ElementTree as ET

    query = "".join(t.text for t in ps._lex(query_line.replace("Chr(39)", "\"'\"")) if t.kind == "str")
    assert query.startswith("//"), query
    return len(ET.fromstring(xml).findall("." + query))


@pytest.mark.parametrize("suffix", [".xlam", ".ppam"])
def test_everything_keeps_an_xpath_query_naming_a_macro(tmp_path: Path, suffix: str):
    """v0.15.4 read the query's [@onAction='ProcessInvoice'] as a ribbon callback attribute and
    renamed it with the macro: the copy then matched no job. Only the macro gets the new name."""
    code = JOBS.format(query=REPORTED_QUERY) + INVOICE.format(params="")
    powerpoint = suffix == ".ppam"
    source = _open(_addin(tmp_path / "src" / f"Source{suffix}", {"Jobs": code}, powerpoint=powerpoint))
    target = _open(_addin(tmp_path / "work" / f"Target{suffix}", {"Mine": "Public Sub X()\nEnd Sub\n"}, powerpoint=powerpoint))
    assert _matches(_query_line(code), JOB_XML) == 1
    plan = ps.plan_everything(source, target, suffix="_T", check_references=False)
    body = _body(_apply_save_reopen(target, plan), "Jobs")
    assert "Public Sub ProcessInvoice_T()" in body
    assert "Sub ProcessInvoice()" not in body
    assert _query_line(body) == f"CountInvoiceJobs_T = externalDoc.SelectNodes({REPORTED_QUERY}).Length"
    assert _matches(_query_line(body), JOB_XML) == 1
    assert not any("ProcessInvoice" in w for w in plan.warnings), plan.warnings


@pytest.mark.parametrize(
    ("query", "xml"),
    [
        # No "@": the attribute guard does not apply, how the string is used decides.
        ("\"//job[onAction='ProcessInvoice']\"", "<batch><job><onAction>ProcessInvoice</onAction></job></batch>"),
        ("\"//job[onAction='\" & \"ProcessInvoice\" & \"']\"", "<batch><job><onAction>ProcessInvoice</onAction></job></batch>"),
        ("\"//job[@onAction='\" & \"ProcessInvoice\" & \"']\"", JOB_XML),
        ("\"//job[@onAction=\" & Chr(39) & \"ProcessInvoice\" & Chr(39) & \"]\"", JOB_XML),
    ],
)
def test_a_query_not_joined_into_markup_is_never_renamed(tmp_path: Path, query: str, xml: str):
    code = JOBS.format(query=query) + INVOICE.format(params="")
    source = _open(_addin(tmp_path / "src" / "Source.xlam", {"Jobs": code}))
    target = _open(_addin(tmp_path / "work" / "Target.xlam", {"Mine": "Public Sub X()\nEnd Sub\n"}))
    assert _matches(_query_line(code), xml) == 1
    plan = ps.plan_everything(source, target, suffix="_T", check_references=False)
    assert plan.ok, plan.describe()
    body = _body(plan.draft, "Jobs")
    assert "Public Sub ProcessInvoice_T()" in body
    assert _query_line(body) == f"CountInvoiceJobs_T = externalDoc.SelectNodes({query}).Length"
    assert _matches(_query_line(body), xml) == 1


MIXED_RIBBON = f"""<customUI xmlns="{NS}">
  <ribbon><tabs><tab id="tabJobs" label="Jobs"><group id="grpJobs" label="Jobs">
    <dynamicMenu id="dynJobs" label="Jobs" getContent="GetJobsMenu"/>
  </group></tab></tabs></ribbon>
</customUI>
"""
MENU_STYLES = {
    # The attribute is a string by itself, joined between the tags.
    "joined": '''
Public Sub GetJobsMenu(control As IRibbonControl, ByRef content)
    content = "<menu xmlns=""{ns}"">" & _
        "<button id=""jobPick"" label=""Process""" & " onAction=""ProcessInvoice""" & "/></menu>"
End Sub
'''.replace("{ns}", NS),
    # Appended to a variable that holds the markup.
    "appended": '''
Public Sub GetJobsMenu(control As IRibbonControl, ByRef content)
    Dim xml As String
    xml = "<menu xmlns=""{ns}"">"
    xml = xml & "<button id=""jobPick"" label=""Process"""
    xml = xml & " onAction=""ProcessInvoice"""
    content = xml & "/></menu>"
End Sub
'''.replace("{ns}", NS),
}


@pytest.mark.parametrize("style", sorted(MENU_STYLES))
@pytest.mark.parametrize("suffix", [".xlam", ".ppam"])
def test_a_query_and_a_menu_in_one_module_each_keep_doing_what_they_did(tmp_path: Path, suffix: str, style: str):
    """The module reads external XML and builds ribbon XML: the query keeps ProcessInvoice,
    the menu's button runs the copied macro under its new name."""
    code = JOBS.format(query=REPORTED_QUERY) + MENU_STYLES[style] + INVOICE.format(params="Optional ByVal control As Object")
    powerpoint = suffix == ".ppam"
    source = _open(_addin(tmp_path / "src" / f"Source{suffix}", {"Jobs": code}, ribbon=MIXED_RIBBON, powerpoint=powerpoint))
    target = _open(_addin(tmp_path / "work" / f"Target{suffix}", {"Mine": "Public Sub X()\nEnd Sub\n"}, powerpoint=powerpoint))
    plan = ps.plan_everything(source, target, suffix="_T", check_references=False)
    reopened = _apply_save_reopen(target, plan)
    body = _body(reopened, "Jobs")
    assert "Public Sub ProcessInvoice_T(Optional ByVal control As Object)" in body
    assert "Sub ProcessInvoice(" not in body
    assert _query_line(body) == f"CountInvoiceJobs_T = externalDoc.SelectNodes({REPORTED_QUERY}).Length"
    assert _matches(_query_line(body), JOB_XML) == 1
    assert '" onAction=""ProcessInvoice_T"""' in body
    assert 'onAction=""ProcessInvoice""' not in body
    assert "Public Sub GetJobsMenu_T(control As IRibbonControl, ByRef content)" in body
    assert 'getContent="GetJobsMenu_T"' in reopened.xml_part_by_path(PART).text
    assert rs.new_issues(reopened) == []


# -- XML data, and menus built from arrays -------------------------------------------------------

DATA_JOBS = """Option Explicit

Public Function CountInvoiceJobs() As Long
    Dim doc As Object
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
{load}
    CountInvoiceJobs = doc.SelectNodes("//job[@onAction='ProcessInvoice']").Length
End Function
"""
DATA_LOADS = {
    "literal": '    doc.LoadXML "<batch><job onAction=""ProcessInvoice""/></batch>"',
    "built": (
        '    Dim xml As String\n'
        '    xml = "<batch>"\n'
        '    xml = xml & "<job"\n'
        '    xml = xml & " onAction=""ProcessInvoice"""\n'
        '    doc.LoadXML xml & "/></batch>"'
    ),
    "array": '    doc.LoadXML Join(Array("<batch><job", " onAction=""ProcessInvoice""", "/></batch>"), "")',
}


@pytest.mark.parametrize("ribbon", [False, True], ids=["no-ribbon", "dynamic-menu"])
@pytest.mark.parametrize("load", sorted(DATA_LOADS))
@pytest.mark.parametrize("suffix", [".xlam", ".ppam"])
def test_xml_data_naming_a_macro_keeps_its_value(tmp_path: Path, suffix: str, load: str, ribbon: bool):
    """v0.15.5 read <job onAction="ProcessInvoice"> loaded with LoadXML as ribbon XML and renamed
    the value, while the query kept the old name: it matched one job before and none after.
    Only ribbon elements in a menu a getContent callback builds name callbacks."""
    code = DATA_JOBS.format(load=DATA_LOADS[load]) + INVOICE.format(params="")
    if ribbon:
        code += '''
Public Sub GetJobsMenu(control As IRibbonControl, ByRef content)
    content = "<menu xmlns=""{ns}""><button id=""jobPick"" label=""Pick"" onAction=""OnPick""/></menu>"
End Sub

Public Sub OnPick(control As IRibbonControl)
End Sub
'''.replace("{ns}", NS)
    powerpoint = suffix == ".ppam"
    source = _open(
        _addin(
            tmp_path / "src" / f"Source{suffix}",
            {"Jobs": code},
            ribbon=MIXED_RIBBON if ribbon else None,
            powerpoint=powerpoint,
        )
    )
    target = _open(_addin(tmp_path / "work" / f"Target{suffix}", {"Mine": "Public Sub X()\nEnd Sub\n"}, powerpoint=powerpoint))
    plan = ps.plan_everything(source, target, suffix="_T", check_references=False)
    reopened = _apply_save_reopen(target, plan)
    body = _body(reopened, "Jobs")
    assert "Public Sub ProcessInvoice_T()" in body
    assert DATA_LOADS[load].strip() in body
    assert "ProcessInvoice_T\"" not in body
    assert "SelectNodes(\"//job[@onAction='ProcessInvoice']\")" in body
    assert any("ProcessInvoice" in n for n in plan.warnings), plan.warnings
    if ribbon:
        assert 'onAction=""OnPick_T""' in body
        assert rs.new_issues(reopened) == []


ARRAY_MENUS = {
    "join-array": '''
Public Sub GetMenuContent(control As IRibbonControl, ByRef content)
    content = Join(Array("<menu xmlns=""{ns}"">", "<button id=""dynPick"" label=""Pick""", _
        " onAction=""OnMenuPick""", "/></menu>"), "")
End Sub
''',
    "array-variable": '''
Public Sub GetMenuContent(control As IRibbonControl, ByRef content)
    Dim parts(3) As String
    parts(0) = "<menu xmlns=""{ns}"">"
    parts(1) = "<button id=""dynPick"" label=""Pick"""
    parts(2) = " onAction=""OnMenuPick"""
    parts(3) = "/></menu>"
    content = Join(parts, "")
End Sub
''',
}


@pytest.mark.parametrize("style", sorted(ARRAY_MENUS))
@pytest.mark.parametrize("suffix", [".xlam", ".ppam"])
def test_a_menu_joined_from_an_array_keeps_its_callback(tmp_path: Path, suffix: str, style: str):
    """v0.15.5 lost the callback of ' onAction="OnMenuPick"' when it was an element of
    Join(Array(...), ""): the menu still asked for OnMenuPick, the copy had only OnMenuPick_T."""
    dynamic = f"""<customUI xmlns="{NS}">
  <ribbon><tabs><tab id="tabDyn" label="Dyn"><group id="grpDyn" label="Dyn">
    <dynamicMenu id="dynMenu" label="Menu" getContent="GetMenuContent"/>
  </group></tab></tabs></ribbon>
</customUI>
"""
    code = (
        "Option Explicit\n"
        + ARRAY_MENUS[style].replace("{ns}", NS)
        + "\nPublic Sub OnMenuPick(control As IRibbonControl)\nEnd Sub\n"
    )
    powerpoint = suffix == ".ppam"
    source = _open(_addin(tmp_path / "src" / f"Source{suffix}", {"Rib": code}, ribbon=dynamic, powerpoint=powerpoint))
    target = _open(_addin(tmp_path / "work" / f"Target{suffix}", {"Mine": "Public Sub X()\nEnd Sub\n"}, powerpoint=powerpoint))
    plan = ps.plan_everything(source, target, suffix="_T", check_references=False)
    reopened = _apply_save_reopen(target, plan)
    body = _body(reopened, "Rib")
    assert "Public Sub OnMenuPick_T(control As IRibbonControl)" in body
    assert '" onAction=""OnMenuPick_T"""' in body
    assert 'onAction=""OnMenuPick""' not in body
    assert not any("OnMenuPick" in n for n in plan.warnings), plan.warnings
    assert rs.new_issues(reopened) == []
