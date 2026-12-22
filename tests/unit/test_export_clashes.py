"""Exports into an add-in that clashes with the source: what the live edge gate found.

Each case here failed in real Office before it was fixed
(tests/integration/test_live_export_edges.py drives them in Excel and PowerPoint).
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from helpers import make_service
from pyopenvba import ExcelFile, VBAModuleKind

from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services.document_service import DocumentService

PART = "customUI/customUI14.xml"
NS = "http://schemas.microsoft.com/office/2009/07/customui"


def _crlf(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\n", "\r\n")


def _open(path: Path, standard: dict[str, str], classes: dict[str, str] | None = None, ribbon: str = ""):
    path.parent.mkdir(parents=True, exist_ok=True)
    with ExcelFile.create_new(path) as host:
        for name, code in standard.items():
            host.vba_project().add_module(name, _crlf(code))
        for name, code in (classes or {}).items():
            host.vba_project().add_module(name, _crlf(code), kind=VBAModuleKind.other)
        host.save()
    if ribbon:
        with zipfile.ZipFile(path, "a") as package:
            package.writestr(PART, ribbon.encode("utf-8"))
    return DocumentService().open(path)


def _export(source, target, *items: ps.ExportItem) -> ps.PortPlan:
    plan = ps.plan_export(source, target, list(items), suffix="_T", check_references=False)
    assert plan.ok, plan.describe()
    return plan


def _saved(target, plan: ps.PortPlan):
    """``plan`` applied to ``target``, saved, and the file opened again."""
    ps.apply_port(target, plan)
    assert make_service().save_addin(target).kind == "success"
    return DocumentService().open(target.baseline.path)


def _body(draft, name: str) -> str:
    module = draft.find_current(name)
    assert module is not None, [m.current_name for m in draft.modules]
    return module.body


STATE = """Option Explicit

Public gCount As Long

Public Function Bump() As Long
    gCount = gCount + 1
    Bump = gCount
End Function

Public Function Counter() As Long
    Static n As Long
    n = n + 1
    Counter = n
End Function

Public Function Twice(ByVal n As Long) As Long
    Twice = 2 * n
End Function
"""


def test_identical_state_in_the_target_is_never_shared(tmp_path: Path):
    """The target has the same variable, a procedure using it, one with a Static local and a
    pure function, all word for word. Only the pure function is reused: sharing the others
    would make the copy read and write the target's counters."""
    source = _open(tmp_path / "Source.xlam", {"Util": STATE, "Report": (
        "Public Function SelfTest() As String\n"
        "    gCount = 0\n"
        "    SelfTest = Bump() & Counter() & Twice(2)\n"
        "End Function\n"
    )})
    target = _open(tmp_path / "Target.xlam", {"Mine": STATE})
    plan = _export(source, target, ps.ExportItem.of_macro("Report", "SelfTest"))
    renames = {(what, old): new for what, old, new in plan.renames}
    assert renames[("variable", "gCount")] == "gCount_T"
    copied = "\n".join(m.body for m in plan.draft.modules if m.id in plan.new_module_ids)
    assert "Public gCount_T As Long" in copied
    assert "Public Function Bump_T() As Long" in copied and "gCount_T = gCount_T + 1" in copied
    assert "Static n As Long" in copied and "Public Function Counter_T()" in copied
    assert "Function Twice" not in copied  # pure: the target's own copy is used
    assert "Bump_T() & Counter_T() & Twice(2)" in copied


INTERFACE = "Option Explicit\n\nPublic Function Area() As Double\nEnd Function\n"
SQUARE = """Option Explicit
Implements IShape

Private Function IShape_Area() As Double
    IShape_Area = 9
End Function
"""


def test_a_renamed_interface_has_no_underscore_and_its_implementers_follow(tmp_path: Path):
    """VBA reads Interface_Member up to the first underscore: IShape_T_Area would not compile."""
    source = _open(
        tmp_path / "Source.xlam",
        {"Report": "Public Function Area9() As Double\n    Dim s As IShape\n    Set s = New CSquare\n"
                   "    Area9 = s.Area\nEnd Function\n"},
        {"IShape": INTERFACE, "CSquare": SQUARE},
    )
    target = _open(tmp_path / "Target.xlam", {"Mine": "Public Sub X()\nEnd Sub\n"},
                   {"IShape": "Option Explicit\n\nPublic Function Perimeter() As Double\nEnd Function\n"})
    plan = _export(source, target, ps.ExportItem.of_macro("Report", "Area9"))
    assert ("module", "IShape", "IShapeT") in plan.renames
    square = _body(plan.draft, "CSquare")
    assert "Implements IShapeT\n" in square
    assert "Private Function IShapeT_Area() As Double\n    IShapeT_Area = 9" in square
    assert "Dim s As IShapeT" in _body(plan.draft, "Report")


DECLARES = """Option Explicit

#If VBA7 Then
Public Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Public Declare PtrSafe Function Beep Lib "kernel32" Alias "Beep" (ByVal f As Long, ByVal d As Long) As Long
#Else
Public Declare Function GetTickCount Lib "kernel32" () As Long
Public Declare Function Beep Lib "kernel32" Alias "Beep" (ByVal f As Long, ByVal d As Long) As Long
#End If

Public Function Ticks() As Boolean
    Ticks = GetTickCount() <> 0 And Beep(0, 0) >= 0
End Function
"""


def test_a_renamed_declare_keeps_calling_its_dll_entry_point(tmp_path: Path):
    """Without an Alias the renamed Declare looks for GetTickCount_T in kernel32 (error 453)."""
    source = _open(tmp_path / "Source.xlam", {"Api": DECLARES})
    target = _open(tmp_path / "Target.xlam", {"Mine": (
        'Public Declare PtrSafe Function GetTickCount Lib "kernel32.dll" () As Long\n'
        'Public Declare PtrSafe Function Beep Lib "kernel32.dll" (ByVal f As Long, ByVal d As Long) As Long\n'
    )})
    plan = _export(source, target, ps.ExportItem.of_macro("Api", "Ticks"))
    body = "\n".join(m.body for m in plan.draft.modules if m.id in plan.new_module_ids)
    assert body.count('Function GetTickCount_T Lib "kernel32" Alias "GetTickCount" () As Long') == 2
    assert body.count('Function Beep_T Lib "kernel32" Alias "Beep" (ByVal') == 2  # its own Alias kept
    assert 'Alias "Beep" Alias' not in body
    assert "GetTickCount_T() <> 0 And Beep_T(0, 0)" in body


DYNAMIC = f"""<customUI xmlns="{NS}">
  <ribbon><tabs><tab id="tabDyn" label="Dyn"><group id="grpDyn" label="Dyn">
    <dynamicMenu id="dynMenu" label="Menu" getContent="GetMenuContent"/>
  </group></tab></tabs></ribbon>
</customUI>
"""
DYNAMIC_CODE = """Option Explicit

Public Sub GetMenuContent(control As IRibbonControl, ByRef content)
    content = "<menu xmlns=""{ns}"">" & _
        "<button id=""dynPick"" label=""Pick"" onAction=""OnMenuPick""/></menu>"
End Sub

Public Sub OnMenuPick(control As IRibbonControl)
End Sub
""".replace("{ns}", NS)


def test_callbacks_named_in_xml_a_callback_builds_come_along(tmp_path: Path):
    """A dynamicMenu's getContent returns XML whose buttons run another macro: that macro is
    copied and renamed with the rest, and the XML follows."""
    source = _open(tmp_path / "Source.xlam", {"Rib": DYNAMIC_CODE}, ribbon=DYNAMIC)
    target = _open(tmp_path / "Target.xlam", {"Mine": "Public Sub X()\nEnd Sub\n"})
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    plan = _export(source, target, ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]))
    body = _body(plan.draft, "Rib")
    assert "Public Sub OnMenuPick_T(control As IRibbonControl)" in body
    assert 'onAction=""OnMenuPick_T""/></menu>"' in body


ON_LOAD = f"""<customUI xmlns="{NS}" onLoad="OnRibbonLoad">
  <ribbon><tabs><tab id="tab{{0}}" label="{{0}}"><group id="grp{{0}}" label="{{0}}">
    <button id="btn{{0}}" label="{{0}}" onAction="On{{0}}"/>
  </group></tab></tabs></ribbon>
</customUI>
"""
ON_LOAD_CODE = """Option Explicit

Public gRibbon As IRibbonUI

Public Sub OnRibbonLoad(ribbon As IRibbonUI)
    Set gRibbon = ribbon
End Sub

Public Sub On{0}(control As IRibbonControl)
    If Not gRibbon Is Nothing Then gRibbon.Invalidate
End Sub
"""


def test_a_target_onload_named_like_a_source_callback_gets_its_own_name(tmp_path: Path):
    """Excel finds ribbon callbacks by name in every open workbook: with the source opened
    first, the target ribbon's onLoad="OnRibbonLoad" runs the source's, and the hooks that set
    the copied ribbon variables never run. Exporting gives the target's ribbon an onLoad of its
    own name, which calls the old one."""
    source = _open(tmp_path / "Source.xlam", {"Rib": ON_LOAD_CODE.format("Edge")}, ribbon=ON_LOAD.format("Edge"))
    target = _open(tmp_path / "Target.xlam", {"Rib": ON_LOAD_CODE.format("Mine")}, ribbon=ON_LOAD.format("Mine"))
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    plan = _export(source, target, ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]))
    assert ("ribbon onLoad", "OnRibbonLoad", "OnRibbonLoad_T") in plan.renames
    ribbon = plan.draft.xml_part_by_path(PART).text
    assert 'onLoad="OnRibbonLoad_T"' in ribbon
    own = _body(plan.draft, "Rib")
    assert "Public Sub OnRibbonLoad(ribbon As IRibbonUI)\n    Set gRibbon = ribbon\n    RibbonLoaded" in own
    assert "Public Sub OnRibbonLoad_T(ribbon As IRibbonUI)\n    OnRibbonLoad ribbon\nEnd Sub" in own
    assert rs.new_issues(plan.draft) == []


def test_a_shared_callback_name_the_export_cannot_fix_is_reported(tmp_path: Path):
    source = _open(tmp_path / "Source.xlam", {"Rib": ON_LOAD_CODE.format("Mine")}, ribbon=ON_LOAD.format("Mine"))
    target = _open(tmp_path / "Target.xlam", {"Rib": ON_LOAD_CODE.format("Mine")}, ribbon=ON_LOAD.format("Mine"))
    plan = _export(source, target, ps.ExportItem.of_macro("Rib", "OnRibbonLoad"))
    # The onLoad the export hooks into gets its own name; the button's callback is reported.
    assert [old for what, old, _new in plan.renames if what == "ribbon onLoad"] == ["OnRibbonLoad"]
    assert any("both call OnMine." in w for w in plan.warnings), plan.warnings


def test_a_second_copy_of_a_tab_gets_a_label_of_its_own(tmp_path: Path):
    source = _open(tmp_path / "Source.xlam", {"Rib": DYNAMIC_CODE}, ribbon=DYNAMIC)
    target = _open(tmp_path / "Target.xlam", {"Mine": "Public Sub X()\nEnd Sub\n"})
    labels = []
    for _round in range(3):
        tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
        plan = ps.plan_export(
            source, target, [ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0])],
            suffix=ps.default_suffix(target), check_references=False, update=False,
        )
        assert plan.ok, plan.describe()
        ps.apply_port(target, plan)
        ribbon = target.xml_part_by_path(PART).text
        labels = [rs.unescape(e.attr("label") or "") for e in rs.element_tree(ribbon) if e.name == "tab"]
    assert labels == ["Dyn (Target)", "Dyn (Target 2)", "Dyn (Target 3)"]


def test_a_renamed_target_onload_keeps_its_callers_compiling(tmp_path: Path):
    """Other target code calls the onLoad by name: the ribbon gets a new onLoad that calls the
    old one, so TgtRibbon.OnRibbonLoad and plain OnRibbonLoad still exist."""
    source = _open(tmp_path / "Source.xlam", {"Rib": ON_LOAD_CODE.format("Edge")}, ribbon=ON_LOAD.format("Edge"))
    target = _open(
        tmp_path / "Target.xlam",
        {
            "TgtRibbon": ON_LOAD_CODE.format("Mine"),
            "Again": (
                "Public Sub Reload(r As IRibbonUI)\n"
                "    TgtRibbon.OnRibbonLoad r\n"
                "    OnRibbonLoad r\n"
                "    Application.Run \"OnRibbonLoad\", r\n"
                "End Sub\n"
            ),
        },
        ribbon=ON_LOAD.format("Mine"),
    )
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    plan = _export(source, target, ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]))
    own = _body(plan.draft, "TgtRibbon")
    assert "Public Sub OnRibbonLoad(ribbon As IRibbonUI)\n    Set gRibbon = ribbon\n    RibbonLoaded" in own
    assert "Public Sub OnRibbonLoad_T(ribbon As IRibbonUI)\n    OnRibbonLoad ribbon\nEnd Sub" in own
    assert _body(plan.draft, "Again") == _body(target, "Again")  # untouched, and still compiles
    assert 'onLoad="OnRibbonLoad_T"' in plan.draft.xml_part_by_path(PART).text
    assert rs.new_issues(plan.draft) == []
    reopened = _saved(target, plan)
    assert "Public Sub OnRibbonLoad_T(ribbon As IRibbonUI)" in _body(reopened, "TgtRibbon")
    assert "TgtRibbon.OnRibbonLoad r" in _body(reopened, "Again")


RATE_CONST = "Option Explicit\n\nPublic Const BaseRate As Double = {0}\n"
PRICE = "Option Explicit\n\nPublic Function Quote() As Double\n    Quote = BaseRate\nEnd Function\n"


def test_identical_code_is_not_reused_when_what_it_uses_differs(tmp_path: Path):
    """CPrice.Quote and QuoteNow read BaseRate, word for word the same in both add-ins, but
    BaseRate is 5 in the source and 9 here: reusing the target's copies would make the
    exported macro return 9. They are copied and read the copied BaseRate_T."""
    source = _open(
        tmp_path / "Source.xlam",
        {
            "Rates": RATE_CONST.format(5),
            "Util": "Public Function QuoteNow() As Double\n    QuoteNow = BaseRate\nEnd Function\n",
            "Report": (
                "Public Function SelfTest() As Double\n"
                "    Dim p As New CPrice\n"
                "    SelfTest = p.Quote + QuoteNow()\n"
                "End Function\n"
            ),
        },
        {"CPrice": PRICE},
    )
    target = _open(
        tmp_path / "Target.xlam",
        {
            "Rates": RATE_CONST.format(9),
            "Util": "Public Function QuoteNow() As Double\n    QuoteNow = BaseRate\nEnd Function\n",
        },
        {"CPrice": PRICE},
    )
    plan = _export(source, target, ps.ExportItem.of_macro("Report", "SelfTest"))
    renames = {(what, old): new for what, old, new in plan.renames}
    assert renames[("constant", "BaseRate")] == "BaseRate_T"
    copied = {m.current_name: m.body for m in plan.draft.modules if m.id in plan.new_module_ids}
    price = renames[("module", "CPrice")]
    assert "Quote = BaseRate_T" in copied[price]
    assert "QuoteNow_T = BaseRate_T" in "\n".join(copied.values())
    report = copied["Report"]
    assert f"Dim p As New {price}" in report and "QuoteNow_T()" in report
    assert not any("Reuses identical" in s for s in plan.summary), plan.summary
    reopened = _saved(target, plan)
    assert "Quote = BaseRate_T" in _body(reopened, price)


def test_identical_code_using_identical_code_is_still_reused(tmp_path: Path):
    source = _open(
        tmp_path / "Source.xlam",
        {
            "Rates": RATE_CONST.format(5),
            "Util": "Public Function QuoteNow() As Double\n    QuoteNow = BaseRate\nEnd Function\n",
            "Report": (
                "Public Function SelfTest() As Double\n"
                "    Dim p As New CPrice\n"
                "    SelfTest = p.Quote + QuoteNow()\n"
                "End Function\n"
            ),
        },
        {"CPrice": PRICE},
    )
    target = _open(
        tmp_path / "Target.xlam",
        {
            "Mine": RATE_CONST.format(5),
            "Util": "Public Function QuoteNow() As Double\n    QuoteNow = BaseRate\nEnd Function\n",
        },
        {"CPrice": PRICE},
    )
    plan = _export(source, target, ps.ExportItem.of_macro("Report", "SelfTest"))
    copied = "\n".join(m.body for m in plan.draft.modules if m.id in plan.new_module_ids)
    assert "BaseRate" not in copied and "Function QuoteNow" not in copied
    assert "Dim p As New CPrice" in copied and "p.Quote + QuoteNow()" in copied


FRAGMENT_CODE = "\n".join([
    "Option Explicit",
    "",
    'Private Const PICK2 As String = "OnMenuPick2"',
    "",
    "Public Sub GetMenuContent(control As IRibbonControl, ByRef content)",
    f'    content = "<menu xmlns=""{NS}"">" & _',
    '        "<button id=""dynPick"" label=""Pick"" onAction=""" & "OnMenuPick" & """/>" & _',
    '        "<button id=""dynPick2"" label=""Pick 2"" onAction=""" & PICK2 & """/>" & _',
    '        "<button id=""dynPick3"" label=""Pick 3"" onAction=" & Chr$(34) & "OnMenuPick3" & Chr(34) & "/>" & _',
    '        "</menu>"',
    "End Sub",
    "",
    "Public Sub OnMenuPick(control As IRibbonControl)",
    "End Sub",
    "",
    "Public Sub OnMenuPick2(control As IRibbonControl)",
    "End Sub",
    "",
    "Public Sub OnMenuPick3(control As IRibbonControl)",
    "End Sub",
    "",
])


def test_a_callback_name_joined_into_built_xml_follows_its_rename(tmp_path: Path):
    """The callback name is a string of its own joined into the XML (or a constant, or put
    between Chr(34)s), but the menu still runs it: it is renamed with its procedure."""
    source = _open(tmp_path / "Source.xlam", {"Rib": FRAGMENT_CODE}, ribbon=DYNAMIC)
    target = _open(tmp_path / "Target.xlam", {"Mine": "Public Sub X()\nEnd Sub\n"})
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    plan = _export(source, target, ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]))
    body = _body(plan.draft, "Rib")
    for n in ("", "2", "3"):
        assert f"Public Sub OnMenuPick{n}_T(control As IRibbonControl)" in body
    assert 'onAction=""" & "OnMenuPick_T" & """/>"' in body
    assert 'Private Const PICK2 As String = "OnMenuPick2_T"' in body
    assert 'onAction=" & Chr$(34) & "OnMenuPick3_T" & Chr(34)' in body
    assert not any("old name of a renamed macro" in w for w in plan.warnings), plan.warnings
    assert 'onAction=""" & "OnMenuPick_T" & """/>"' in _body(_saved(target, plan), "Rib")


ATTRIBUTE_CODE = '''Option Explicit

Public Sub GetMenuContent(control As IRibbonControl, ByRef content)
    content = "<menu xmlns=""{ns}"">" & _
        "<button id=""dynPick"" label=""Pick""" & " onAction=""OnMenuPick""" & "/></menu>"
End Sub

Public Sub OnMenuPick(control As IRibbonControl)
End Sub
'''.replace("{ns}", NS)


def test_a_whole_callback_attribute_in_a_string_of_its_own_follows_its_rename(tmp_path: Path):
    """The built menu XML has ' onAction="OnMenuPick"' as a string by itself (no "<" in it):
    it still names the callback, so it is renamed with its procedure."""
    source = _open(tmp_path / "Source.xlam", {"Rib": ATTRIBUTE_CODE}, ribbon=DYNAMIC)
    target = _open(tmp_path / "Target.xlam", {"Mine": "Public Sub X()\nEnd Sub\n"})
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    plan = _export(source, target, ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]))
    body = _body(plan.draft, "Rib")
    assert "Public Sub OnMenuPick_T(control As IRibbonControl)" in body
    assert '" onAction=""OnMenuPick_T"""' in body
    assert 'onAction=""OnMenuPick""' not in body
    assert '" onAction=""OnMenuPick_T"""' in _body(_saved(target, plan), "Rib")


@pytest.mark.parametrize(
    "declaration",
    [
        "Public Sub OnRibbonLoad(ByVal ribbon _\n        As IRibbonUI)",
        "Public Sub OnRibbonLoad( _\n        ByVal ribbon As IRibbonUI _\n    )",
    ],
)
def test_a_target_onload_declared_over_several_lines_keeps_its_parameter(tmp_path: Path, declaration: str):
    """The wrapper the ribbon now calls declares the same parameter the old onLoad has, so
    passing it on compiles under Option Explicit."""
    code = ON_LOAD_CODE.format("Mine").replace("Public Sub OnRibbonLoad(ribbon As IRibbonUI)", declaration)
    source = _open(tmp_path / "Source.xlam", {"Rib": ON_LOAD_CODE.format("Edge")}, ribbon=ON_LOAD.format("Edge"))
    target = _open(tmp_path / "Target.xlam", {"Rib": code}, ribbon=ON_LOAD.format("Mine"))
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    plan = _export(source, target, ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]))
    own = _body(plan.draft, "Rib")
    assert f"{declaration}\n    Set gRibbon = ribbon\n    RibbonLoaded" in own
    assert "Public Sub OnRibbonLoad_T(ByVal ribbon As IRibbonUI)\n    OnRibbonLoad ribbon\nEnd Sub" in own
    assert 'onLoad="OnRibbonLoad_T"' in plan.draft.xml_part_by_path(PART).text
    assert "Public Sub OnRibbonLoad_T(ByVal ribbon As IRibbonUI)" in _body(_saved(target, plan), "Rib")


def test_a_one_line_target_onload_runs_its_code_once(tmp_path: Path):
    """Sub OnRibbonLoad(ribbon As IRibbonUI): Call RecordLoad(ribbon): End Sub. The wrapper
    only calls it: its code is not copied into the wrapper as well, which ran it twice."""
    code = ON_LOAD_CODE.format("Mine").replace(
        "Public Sub OnRibbonLoad(ribbon As IRibbonUI)\n    Set gRibbon = ribbon\nEnd Sub",
        "Public Sub RecordLoad(r As IRibbonUI)\n    Set gRibbon = r\nEnd Sub\n\n"
        "Public Sub OnRibbonLoad(ribbon As IRibbonUI): Call RecordLoad(ribbon): End Sub",
    )
    source = _open(tmp_path / "Source.xlam", {"Rib": ON_LOAD_CODE.format("Edge")}, ribbon=ON_LOAD.format("Edge"))
    target = _open(tmp_path / "Target.xlam", {"Rib": code}, ribbon=ON_LOAD.format("Mine"))
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    plan = _export(source, target, ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]))
    own = _body(plan.draft, "Rib")
    assert own.count("RecordLoad(ribbon)") == 1, own
    assert "Public Sub OnRibbonLoad(ribbon As IRibbonUI)\n    Call RecordLoad(ribbon)\n    RibbonLoaded" in own
    assert "Public Sub OnRibbonLoad_T(ribbon As IRibbonUI)\n    OnRibbonLoad ribbon\nEnd Sub" in own
    assert _body(_saved(target, plan), "Rib").count("RecordLoad(ribbon)") == 1
