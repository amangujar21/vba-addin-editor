"""Live gate for the hardest exports: Office-authored add-ins full of clashes.

Office itself authors both add-ins (``VBComponents.Import`` of .bas/.cls files,
so classes carry real attributes: a predeclared factory class, a default
member, a ``NewEnum`` enumerator). The target is built to clash with
everything the source exports:

- the same module names (``Util``, ``Rib``) and class names (``IShape``,
  ``CBag``, ``CTicker``), with different members;
- the same public Const, global variables, ``Public Type``, a public Enum
  member (``shRed``), a ``Public Declare`` of the same API, functions of the
  same name (``Fact``, ``Total``, ``Bump``), its own ``Auto_Open``;
- its own ribbon with an ``onLoad`` of the same name that sets an
  ``IRibbonUI`` variable of the same name;
- (Excel) its own ``Workbook_Open``, a sheet named like the source's, a
  sheet code name and a defined name like the source's.

The source's code uses an interface (``Implements`` with a renamed interface
class), custom events (``WithEvents``/``RaiseEvent``), a predeclared class's
factory, a default member and ``For Each`` over a class, ``CallByName``,
recursion through a renamed function, a local variable named like a renamed
function, ``Static`` locals, line continuations, doubled quotes and non-ASCII
text, conditional compilation, an API declared under a clashing name, member
calls named like a renamed function (``bag.Total``), and (Excel)
``Application.Run "Name"``, sheets by name with an apostrophe and non-ASCII
characters, a sheet by number, a defined name, a sheet code name, a formula
calling a renamed worksheet function. Its ribbon has a getLabel button that
invalidates itself, a toggle with getPressed, and a dynamicMenu whose
getContent builds XML naming another macro.

The export is planned and applied through the editor's copy workflow *twice*
into the same target (the second copy must not clash with the first), saved,
and then real Office loads the add-ins and is asked:

- every copy's self-test returns exactly what the source's does;
- the target's own code still compiles and returns its own values;
- startup code runs once per copy, besides the target's own;
- ribbon buttons of every copy and of the target run their own macros, and
  every copy's ribbon variable is set by the target's onLoad.

PowerPoint gets the same Excel-authored source exported into a
PowerPoint-authored ``.ppam`` (a cross-host export). Needs
``VBAAE_LIVE_OFFICE=1``, and "Trust access to the VBA project object model" in
Excel and PowerPoint (Office authors the files through it).
"""

from __future__ import annotations

import subprocess
import time
import tkinter as tk
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import pytest
from test_live_reload_office import CLICKER, OFFICE, _pid, _procs, _run_until, _switch_to

from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.ui import main_window as mw

pytestmark = [
    pytest.mark.live,
    pytest.mark.skipif(not OFFICE, reason="set VBAAE_LIVE_OFFICE=1 to drive real Office"),
]

CLS_HEAD = """VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "{name}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = {predeclared}
Attribute VB_Exposed = False
"""

# -- the source -----------------------------------------------------------------------------------

SRC_UTIL = """Attribute VB_Name = "Util"
Option Explicit

#If VBA7 Then
Public Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
#Else
Public Declare Function GetTickCount Lib "kernel32" () As Long
#End If

Public Const APP_VERSION As String = "source-1.0"
Public gCount As Long
Public gStarted As String

Public Enum Shade
    shRed = 1
    shGreen = 2
    shBlue = 4
End Enum

Public Type TPoint
    X As Double
    Y As Double
End Type

Public Function MakePoint(ByVal X As Double, ByVal Y As Double) As TPoint
    Dim p As TPoint
    p.X = X: p.Y = Y
    MakePoint = p
End Function

Public Function Bump(Optional ByVal by As Long = 1) As Long
    gCount = gCount + by
    Bump = gCount
End Function

Public Function Quote(ByVal s As String) As String
    Quote = \"\"\"\" & s & \"\"\"\"
End Function

Public Function Fact(ByVal n As Long) As Long
    If n <= 1 Then Fact = 1 Else Fact = n * Fact(n - 1)
End Function

Public Function Total(ByVal b As CBag) As Double
    Total = b.Total * 10
End Function

Public Function Counter() As Long
    Static n As Long
    n = n + 1
    Counter = n
End Function

Public Sub Auto_Open()
    gStarted = gStarted & "A"
End Sub
"""

SRC_REPORT = """Attribute VB_Name = "Report"
Option Explicit

Public Function SelfTest() As String
    Dim s As String
    gCount = 0
    s = "v=" & Util.APP_VERSION
    s = s & "|b=" & Bump(2) & "," & Util.Bump()
    Dim p As TPoint
    p = MakePoint(3, 4)
    s = s & "|p=" & (p.X * p.Y)
    s = s & "|e=" & (shRed Or shBlue) & "," & Shade.shGreen
    Dim sh As IShape, sq As New CSquare, ci As New CCircle
    sq.Init 3
    ci.Init 1
    Set sh = sq
    s = s & "|sq=" & sh.Name & ":" & sh.Area
    Set sh = ci
    s = s & "|ci=" & sh.Name & ":" & CLng(sh.Area * 100)
    s = s & "|cbn=" & CallByName(sq, "Describe", VbMethod)
    Dim bag As CBag, v As Variant, sum As Double
    Set bag = CBag.Create(1, 2, 3)
    For Each v In bag
        sum = sum + v
    Next
    s = s & "|bag=" & bag(2) & "," & sum & "," & bag.Total & "," & Total(bag)
    Dim t As New CTicker, l As New CListener
    l.Listen t
    t.Tick 5
    t.Tick 2
    s = s & "|ev=" & l.Heard
    s = s & "|q=" & Quote("Grüße €")
    s = s & "|f=" & Fact(5) & "," & Shadow()
    s = s & "|c=" & Counter() & Counter()
    s = s & "|lc=" & Add3( _
        1, _
        2, _
        3)
    s = s & "|lit=Total,Fact"
    s = s & "|tick=" & (GetTickCount() <> 0)
    Rem Bump is not called here
    SelfTest = s ' Total(bag) is not called here either
End Function

Private Function Shadow() As Long
    Dim Fact As Long
    Fact = 7
    Shadow = Fact
End Function

Private Function Add3(ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long
    Add3 = a + b + c
End Function

Public Function Started() As String
    Started = gStarted
End Function
"""

SELF_TEST = (
    "v=source-1.0|b=2,3|p=12|e=5,2|sq=square:9|ci=circle:314|cbn=sq3|bag=2,6,6,60|ev=7"
    '|q="Grüße €"|f=120,7|c=12|lc=6|lit=Total,Fact|tick=True'
)

SRC_RIB = """Attribute VB_Name = "Rib"
Option Explicit

Public gRibbon As IRibbonUI
Public gPressed As Boolean
Public gClicks As Long

Public Sub OnRibbonLoad(ribbon As IRibbonUI)
    Set gRibbon = ribbon
End Sub

Public Sub OnHello(control As IRibbonControl)
    gClicks = gClicks + 1
    If Not gRibbon Is Nothing Then gRibbon.InvalidateControl "btnEdgeHello"
End Sub

Public Sub GetHelloLabel(control As IRibbonControl, ByRef label)
    label = "Edge Hello"
End Sub

Public Sub OnToggle(control As IRibbonControl, pressed As Boolean)
    gPressed = pressed
    gClicks = gClicks + 100
End Sub

Public Sub GetTogglePressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = gPressed
End Sub

Public Sub GetMenuContent(control As IRibbonControl, ByRef content)
    content = MenuXml()
End Sub

Public Function MenuXml() As String
    MenuXml = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">" & _
        "<button id=""dynPick"" label=""Edge Pick"" onAction=""OnMenuPick""/></menu>"
End Function

Public Sub OnMenuPick(control As IRibbonControl)
    gClicks = gClicks + 10000
End Sub

Public Function RibbonState() As String
    RibbonState = (Not gRibbon Is Nothing) & "," & gClicks & "," & gPressed
End Function
"""

SRC_CLASSES = {
    "IShape": ("False", """Option Explicit

Public Function Area() As Double
End Function

Public Property Get Name() As String
End Property
"""),
    "CSquare": ("False", """Option Explicit
Implements IShape

Private mSide As Double

Public Sub Init(ByVal side As Double)
    mSide = side
End Sub

Public Function Describe() As String
    Describe = "sq" & mSide
End Function

Private Function IShape_Area() As Double
    IShape_Area = mSide * mSide
End Function

Private Property Get IShape_Name() As String
    IShape_Name = "square"
End Property
"""),
    "CCircle": ("False", """Option Explicit
Implements IShape

Private mRadius As Double

Public Sub Init(ByVal radius As Double)
    mRadius = radius
End Sub

Private Function IShape_Area() As Double
    IShape_Area = 3.14159265358979 * mRadius * mRadius
End Function

Private Property Get IShape_Name() As String
    IShape_Name = "circle"
End Property
"""),
    "CBag": ("True", """Option Explicit

Private mItems As Collection

Private Sub Class_Initialize()
    Set mItems = New Collection
End Sub

Public Function Create(ParamArray values() As Variant) As CBag
    Dim b As New CBag, v As Variant
    For Each v In values
        b.Add v
    Next
    Set Create = b
End Function

Public Sub Add(ByVal v As Variant)
    mItems.Add v
End Sub

Public Property Get Item(ByVal i As Long) As Variant
Attribute Item.VB_UserMemId = 0
    Item = mItems(i)
End Property

Public Property Get Count() As Long
    Count = mItems.Count
End Property

Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mItems.[_NewEnum]
End Function

Public Function Total() As Double
    Dim v As Variant
    For Each v In mItems
        Total = Total + v
    Next
End Function
"""),
    "CTicker": ("False", """Option Explicit

Public Event Ticked(ByVal n As Long)

Public Sub Tick(ByVal n As Long)
    RaiseEvent Ticked(n)
End Sub
"""),
    "CListener": ("False", """Option Explicit

Private WithEvents mTicker As CTicker
Private mHeard As Long

Public Sub Listen(ByVal t As CTicker)
    Set mTicker = t
End Sub

Private Sub mTicker_Ticked(ByVal n As Long)
    mHeard = mHeard + n
End Sub

Public Property Get Heard() As Long
    Heard = mHeard
End Property
"""),
}

SRC_XL = """Attribute VB_Name = "XlEdge"
Option Explicit

Public Function Twice(ByVal n As Long) As Long
    Twice = 2 * n
End Function

Public Function RunByName() As Long
    RunByName = Application.Run("Twice", 21)
End Function

Public Function SheetTest() As String
    Dim s As String
    s = ThisWorkbook.Worksheets("Bob's Data").Range("B1").Value
    s = s & "|" & ThisWorkbook.Worksheets("Données").Range("A1").Value
    s = s & "|" & ThisWorkbook.Names("Rate").RefersToRange.Value
    s = s & "|" & shData.Range("B2").Value
    s = s & "|" & ThisWorkbook.Worksheets("Données").Range("B1").Value
    s = s & "|" & ThisWorkbook.Worksheets(2).Range("B2").Value
    SheetTest = s
End Function
"""
SHEET_TEST = "21|Grüße|21|7|42|7"
SRC_BOOK = """Private Sub Workbook_Open()
    gStarted = gStarted & "W"
End Sub
"""

SRC_RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="OnRibbonLoad">
  <ribbon><tabs>
    <tab id="tabEdge" label="VBAAE Edge">
      <group id="grpEdge" label="Edge">
        <button id="btnEdgeHello" getLabel="GetHelloLabel" imageMso="HappyFace" size="large" onAction="OnHello"/>
        <toggleButton id="tglEdge" label="Edge Toggle" imageMso="Bold" size="large" getPressed="GetTogglePressed" onAction="OnToggle"/>
        <dynamicMenu id="dynEdge" label="Edge Menu" imageMso="FileOpen" size="large" getContent="GetMenuContent"/>
      </group>
    </tab>
  </tabs></ribbon>
</customUI>
"""

# -- the target: clashes with all of it -------------------------------------------------------------

TGT_UTIL = """Attribute VB_Name = "Util"
Option Explicit

#If VBA7 Then
Public Declare PtrSafe Function GetTickCount Lib "kernel32.dll" () As Long
#Else
Public Declare Function GetTickCount Lib "kernel32.dll" () As Long
#End If

Public Const APP_VERSION As String = "target-9"
Public gCount As Long
Public gStarted As String

Public Enum TargetShade
    shRed = 100
    shTeal = 200
End Enum

Public Type TPoint
    Lat As Double
    Lon As Double
End Type

Public Function Fact(ByVal n As Long) As Long
    Fact = -n
End Function

Public Function Total(ByVal x As Double) As Double
    Total = -x
End Function

Public Function Bump(Optional ByVal by As Long = 1) As Long
    gCount = gCount - by
    Bump = gCount
End Function

Public Sub Auto_Open()
    gStarted = gStarted & "T"
End Sub

Public Function TargetSelfTest() As String
    Dim p As TPoint
    p.Lat = 1.5
    gCount = 0
    TargetSelfTest = APP_VERSION & "|" & shRed & "|" & Fact(3) & "|" & Total(2) & "|" & Bump(5) _
        & "|" & (p.Lat * 2) & "|" & (GetTickCount() <> 0) & "|" & gStarted
End Function
"""

TGT_RIB = """Attribute VB_Name = "Rib"
Option Explicit

Public gRibbon As IRibbonUI
Public gTargetClicks As Long

Public Sub OnRibbonLoad(ribbon As IRibbonUI)
    Set gRibbon = ribbon
End Sub

Public Sub OnTargetButton(control As IRibbonControl)
    gTargetClicks = gTargetClicks + 1
End Sub

Public Function TargetRibbon() As String
    TargetRibbon = (Not gRibbon Is Nothing) & "," & gTargetClicks
End Function
"""

TGT_CLASSES_MODULE = """Attribute VB_Name = "TargetUses"
Option Explicit

Public Function TargetClasses() As String
    Dim b As New CBag, t As New CTicker, s As IShape
    TargetClasses = b.Kind & "|" & t.Kind & "|" & (s Is Nothing)
End Function
"""

TGT_CLASSES = {
    "IShape": ("False", "Option Explicit\n\nPublic Function Perimeter() As Double\nEnd Function\n"),
    "CBag": ("False", 'Option Explicit\n\nPublic Function Kind() As String\n    Kind = "target bag"\nEnd Function\n'),
    "CTicker": ("False", 'Option Explicit\n\nPublic Function Kind() As String\n    Kind = "target ticker"\nEnd Function\n'),
}

TGT_XL = """Attribute VB_Name = "TargetSheets"
Option Explicit

Public Function TargetSheetTest() As String
    TargetSheetTest = ThisWorkbook.Worksheets("Bob's Data").Range("A1").Value & "|" & _
        ThisWorkbook.Names("Rate").RefersToRange.Value & "|" & shData.Range("A1").Value
End Function
"""
TGT_BOOK = """Private Sub Workbook_Open()
    gStarted = gStarted & "X"
End Sub
"""

TGT_RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="OnRibbonLoad">
  <ribbon><tabs>
    <tab id="tabTarget" label="VBAAE Target">
      <group id="grpTarget" label="Target">
        <button id="btnTarget" label="Target Button" imageMso="Help" size="large" onAction="OnTargetButton"/>
      </group>
    </tab>
  </tabs></ribbon>
</customUI>
"""

UI_REL = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
PART = "customUI/customUI14.xml"


# -- authoring in Office ------------------------------------------------------------------------------


def _write_sources(folder: Path, standard: dict[str, str], classes: dict[str, tuple[str, str]]) -> list[Path]:
    """.bas/.cls files as the VBE exports them (ANSI, CRLF)."""
    folder.mkdir(parents=True, exist_ok=True)
    files = []
    for name, code in standard.items():
        path = folder / f"{name}.bas"
        path.write_bytes(code.replace("\n", "\r\n").encode("cp1252"))
        files.append(path)
    for name, (predeclared, code) in classes.items():
        path = folder / f"{name}.cls"
        text = CLS_HEAD.format(name=name, predeclared=predeclared) + code
        path.write_bytes(text.replace("\n", "\r\n").encode("cp1252"))
        files.append(path)
    return files


def _add_ribbon(path: Path, xml: str) -> None:
    """customUI14.xml and its package relationship, as the Custom UI Editor adds them."""
    with zipfile.ZipFile(path) as package:
        members = [(info, package.read(info.filename)) for info in package.infolist()]
    out = path.with_suffix(".tmp")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as package:
        for info, data in members:
            if info.filename == "_rels/.rels":
                text = data.decode("utf-8")
                rel = f'<Relationship Id="rIdVbaaeUi" Type="{UI_REL}" Target="{PART}"/>'
                data = text.replace("</Relationships>", rel + "</Relationships>").encode("utf-8")
            package.writestr(info, data)
        package.writestr(PART, xml.encode("utf-8"))
    out.replace(path)


def _excel_sheets(book, *, target: bool) -> None:
    """Source: Sheet1, "Bob's Data" (code name shData), "Données" with a formula, a name Rate.
    Target: its own "Bob's Data" (also shData) and its own name Rate."""
    first = book.Worksheets(1)
    bob = book.Worksheets.Add(After=first)
    bob.Name = "Bob's Data"
    book.VBProject.VBComponents(bob.CodeName).Name = "shData"
    if target:
        bob.Range("A1").Value = "target bob"
        first.Range("A1").Value = 99
        book.Names.Add(Name="Rate", RefersTo="=Sheet1!$A$1")
        return
    bob.Range("A1").Value = "Rate"
    bob.Range("B1").Value = 21
    bob.Range("B2").Value = 7
    other = book.Worksheets.Add(After=bob)
    other.Name = "Données"
    other.Range("A1").Value = "Grüße"
    book.Names.Add(Name="Rate", RefersTo="='Bob''s Data'!$B$1")


def _excel_book(app, files: list[Path], book_code: str, path: Path, *, target: bool) -> None:
    book = app.Workbooks.Add()
    project = book.VBProject
    for file in files:
        project.VBComponents.Import(str(file))
    project.VBComponents("ThisWorkbook").CodeModule.AddFromString(book_code)
    _excel_sheets(book, target=target)
    if not target:
        # Typed after XlEdge exists, so Excel takes Twice for the add-in's own function.
        book.Worksheets("Données").Range("B1").Formula = "=Twice('Bob''s Data'!B1)"
    book.SaveAs(str(path), FileFormat=55)
    book.Close(False)


def _author_excel(scratch: Path) -> tuple[Path, Path]:
    import pythoncom
    import win32com.client as com

    source, target = scratch / "EdgeSource.xlam", scratch / "EdgeTarget.xlam"
    src_files = _write_sources(
        scratch / "src", {"Util": SRC_UTIL, "Report": SRC_REPORT, "Rib": SRC_RIB, "XlEdge": SRC_XL}, SRC_CLASSES
    )
    tgt_files = _write_sources(
        scratch / "tgt",
        {"Util": TGT_UTIL, "Rib": TGT_RIB, "TargetUses": TGT_CLASSES_MODULE, "TargetSheets": TGT_XL},
        TGT_CLASSES,
    )
    live_pids, stop_new = _procs()
    before = live_pids("EXCEL.EXE")
    pythoncom.CoInitialize()
    app = com.DispatchEx("Excel.Application")
    try:
        app.Visible = False
        app.DisplayAlerts = False
        app.AutomationSecurity = 1
        _excel_book(app, src_files, SRC_BOOK, source, target=False)
        _excel_book(app, tgt_files, TGT_BOOK, target, target=True)
    finally:
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("EXCEL.EXE", before)
    _add_ribbon(source, SRC_RIBBON)
    _add_ribbon(target, TGT_RIBBON)
    return source, target


def _author_powerpoint_target(scratch: Path) -> Path:
    import pythoncom
    import win32com.client as com

    target = scratch / "EdgeTarget.ppam"
    files = _write_sources(
        scratch / "ppt", {"Util": TGT_UTIL, "Rib": TGT_RIB, "TargetUses": TGT_CLASSES_MODULE}, TGT_CLASSES
    )
    pythoncom.CoInitialize()
    app = com.DispatchEx("PowerPoint.Application")
    try:
        app.AutomationSecurity = 1
        deck = app.Presentations.Add(WithWindow=0)
        for file in files:
            deck.VBProject.VBComponents.Import(str(file))
        deck.SaveCopyAs(str(target), 30)  # ppSaveAsOpenXMLAddin
        deck.Saved = -1
        deck.Close()
    finally:
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
    _add_ribbon(target, TGT_RIBBON)
    return target


# -- the editor workflow -----------------------------------------------------------------------------------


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


@dataclass
class Copy:
    """One export's renames, as the plan reports them."""

    plan: ps.PortPlan
    macros: dict[str, str] = field(default_factory=dict)
    modules: dict[str, str] = field(default_factory=dict)

    def macro(self, name: str) -> str:
        return self.macros.get(name, name)

    def module(self, name: str) -> str:
        return self.modules.get(name, name)


def _items(source, target, *, excel: bool) -> list[ps.ExportItem]:
    tab = next(c for c in ps.portable_controls(source) if c.element == "tab")
    items = [
        ps.ExportItem.of_control(tab, ps.port_targets(target, tab)[0]),
        ps.ExportItem.of_macro("Report", "SelfTest"),
        ps.ExportItem.of_macro("Report", "Started"),
        ps.ExportItem.of_macro("Rib", "RibbonState"),
        ps.ExportItem.of_macro("Rib", "MenuXml"),
        ps.ExportItem.of_startup(),
    ]
    if excel:
        items += [ps.ExportItem.of_macro("XlEdge", "SheetTest"), ps.ExportItem.of_macro("XlEdge", "RunByName")]
    return items


def _export(window: mw.MainWindow, source_tab, target_tab, monkeypatch, *, excel: bool) -> Copy:
    seen: list[ps.PortPlan] = []

    def ask(src, tgt, *, preselect=(), title="", everything=False):
        plan = ps.plan_export(src, tgt, _items(src, tgt, excel=excel), suffix=ps.default_suffix(tgt), update=False)
        seen.append(plan)
        return plan

    monkeypatch.setattr(window, "ask_export", ask)
    assert window.select_tab(source_tab.key)
    assert window.export_to(target_tab.key)
    plan = seen[-1]
    print(plan.describe())
    assert plan.ok, plan.describe()
    copy = Copy(plan)
    for what, old, new in plan.renames:
        if what == "module":
            copy.modules.setdefault(old, new)
        elif what not in ("sheet", "sheet code name", "name", "control id"):
            copy.macros.setdefault(old, new)
    return copy


def _save(window: mw.MainWindow, root, shown: list[str]) -> None:
    window.save()
    root.update()
    result = window._last_result
    assert result is not None and result.kind == "success", (result, shown)
    assert not window.draft.is_dirty()


def _workflow(root, ui, monkeypatch, source: Path, target: Path) -> list[Copy]:
    excel = target.suffix == ".xlam"
    window = mw.MainWindow(root)
    assert window.load_path(target) and window.load_path(source)
    source_tab, target_tab = window.tab_for_path(source), window.tab_for_path(target)
    copies = [_export(window, source_tab, target_tab, monkeypatch, excel=excel) for _ in range(2)]
    assert rs.check_ribbon(target_tab.draft) == []
    source_draft, draft = source_tab.draft, target_tab.draft
    items = ps.earlier_copies(source_draft, draft, suffix=ps.default_suffix(draft))
    again = ps.plan_export(source_draft, draft, items, suffix=ps.default_suffix(draft))
    assert again.ok and items and set(again.outcomes.values()) == {ps.SAME}, again.describe()
    assert [m.body for m in again.draft.modules] == [m.body for m in draft.modules]
    code = "\n".join(m.body for m in target_tab.draft.modules if not m.is_deleted)
    for copy in copies:  # the dynamic menu's item runs the copy's own macro
        assert copy.macro("OnMenuPick") != "OnMenuPick", copy.plan.renames
        assert f"Public Sub {copy.macro('OnMenuPick')}(control As IRibbonControl)" in code
    assert window.select_tab(target_tab.key)
    _save(window, root, ui)
    for copy in copies:
        print("renames:", copy.plan.renames)
    return copies


# -- in Office ------------------------------------------------------------------------------------------------


class DialogGuard:
    """Dismisses message boxes Office shows (a VBA compile error stops ``Run`` until someone
    presses OK) and keeps their text, so a test fails with it instead of hanging."""

    def __init__(self, pid: int) -> None:
        import threading

        self.pid, self.seen = pid, []
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._watch, daemon=True)

    def start(self) -> None:
        self._thread.start()

    def stop(self) -> None:
        self._stop.set()
        self._thread.join(5)

    def run(self, app):
        """``app.Run``, failing with what Office showed when the macro fails."""
        import pywintypes

        def run(macro, *args):
            try:
                return app.Run(macro, *args)
            except pywintypes.com_error as exc:
                raise AssertionError(f"{macro}: {exc}; Office said: {self.seen}") from None

        return run

    def _watch(self) -> None:
        import win32con
        import win32gui
        import win32process

        def visit(hwnd, _):
            if win32gui.GetClassName(hwnd) != "#32770" or not win32gui.IsWindowVisible(hwnd):
                return True
            if win32process.GetWindowThreadProcessId(hwnd)[1] != self.pid:
                return True
            texts: list[str] = []
            win32gui.EnumChildWindows(hwnd, lambda c, _: texts.append(win32gui.GetWindowText(c)) or True, None)
            self.seen.append(win32gui.GetWindowText(hwnd) + ": " + " | ".join(t for t in texts if t))
            buttons: dict[str, int] = {}

            def button(child, _):
                if win32gui.GetClassName(child) == "Button":
                    buttons[win32gui.GetWindowText(child).replace("&", "")] = child
                return True

            win32gui.EnumChildWindows(hwnd, button, None)
            press = next((buttons[t] for t in ("End", "OK") if t in buttons), None)  # End: a run-time error
            if press is not None:
                win32gui.PostMessage(press, win32con.BM_CLICK, 0, 0)
            else:
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            return True

        while not self._stop.wait(1.0):
            try:
                win32gui.EnumWindows(visit, None)
            except Exception:  # noqa: BLE001, S110 - a window went away while listed
                pass


def _click(pid: int, tab: str, label: str) -> str:
    args = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(CLICKER),
            "-ProcessId", str(pid), "-Tab", tab, "-Button", label, "-Click"]
    run = subprocess.run(args, capture_output=True, text=True, timeout=90, check=False)
    return (run.stdout + run.stderr).strip()


def _tab_labels(target: Path) -> list[str]:
    with zipfile.ZipFile(target) as package:
        text = package.read(PART).decode("utf-8")
    return [rs.unescape(e.attr("label") or "") for e in rs.element_tree(text) if e.name == "tab"]


def _assert_copies(run, tgt: str, copies: list[Copy], started: str) -> None:
    for copy in copies:
        assert run(f"{tgt}!{copy.macro('SelfTest')}") == SELF_TEST, copy.plan.renames
        assert run(f"{tgt}!{copy.macro('Started')}") == started, copy.plan.renames
        xml = run(f"{tgt}!{copy.macro('MenuXml')}")
        assert f'onAction="{copy.macro("OnMenuPick")}"' in xml, (xml, copy.plan.renames)


def _assert_ribbons(run, tgt: str, copies: list[Copy], target: Path, pid: int, hwnd: int) -> None:
    labels = _tab_labels(target)
    assert labels[0] == "VBAAE Target" and len(labels) == 1 + len(copies), labels
    _switch_to(hwnd)  # Office builds an add-in's ribbon (and runs its onLoad) for an active window
    assert _run_until(lambda: run(f"{tgt}!TargetRibbon"), "True,0") == "True,0"
    # The target's onLoad also set every copy's own ribbon variable.
    for copy in copies:
        assert _run_until(lambda c=copy: run(f"{tgt}!{c.macro('RibbonState')}"), "True,0,False") == "True,0,False"
    assert "CLICKED" in (out := _click(pid, "VBAAE Target", "Target Button")), out
    assert _run_until(lambda: run(f"{tgt}!TargetRibbon"), "True,1") == "True,1"
    for copy, label in zip(copies, labels[1:], strict=True):
        state = copy.macro("RibbonState")
        assert "CLICKED" in (out := _click(pid, label, "Edge Hello")), out
        assert _run_until(lambda s=state: run(f"{tgt}!{s}"), "True,1,False") == "True,1,False"
        assert "CLICKED" in (out := _click(pid, label, "Edge Toggle")), out
        assert _run_until(lambda s=state: run(f"{tgt}!{s}"), "True,101,True") == "True,101,True"
    assert run(f"{tgt}!TargetRibbon") == "True,1"


def test_excel_export_hard_edges(root, ui, monkeypatch, tmp_path: Path):
    source, target = _author_excel(tmp_path)
    copies = _workflow(root, ui, monkeypatch, source, target)
    import pythoncom
    import win32com.client as com

    live_pids, stop_new = _procs()
    before = live_pids("EXCEL.EXE")
    pythoncom.CoInitialize()
    app = com.DispatchEx("Excel.Application")
    try:
        app.Visible = True
        app.Workbooks.Add()
        books = [app.Workbooks.Open(str(path)) for path in (source, target)]
        for book in books:
            book.RunAutoMacros(1)  # xlAutoOpen: COM's Open does not run Auto_Open
        src, tgt = f"'{source.name}'", f"'{target.name}'"
        guard = DialogGuard(_pid(int(app.Hwnd)))
        guard.start()
        run = guard.run(app)
        # The source, as it was.
        assert run(f"{src}!Report.SelfTest") == SELF_TEST
        assert run(f"{src}!XlEdge.SheetTest") == SHEET_TEST
        assert run(f"{src}!XlEdge.RunByName") == 42
        assert run(f"{src}!Report.Started") == "WA"
        # The target's own code: its names, sheets and startup are untouched by the copies.
        assert run(f"{tgt}!Util.TargetSelfTest") == "target-9|100|-3|-2|-5|3|True|XT"
        assert run(f"{tgt}!TargetClasses") == "target bag|target ticker|True"
        assert run(f"{tgt}!TargetSheetTest") == "target bob|99|target bob"
        # Every copy does what the source does, startup included (Workbook_Open + Auto_Open).
        _assert_copies(run, tgt, copies, "WA")
        for copy in copies:
            assert run(f"{tgt}!{copy.macro('SheetTest')}") == SHEET_TEST, copy.plan.renames
            assert run(f"{tgt}!{copy.macro('RunByName')}") == 42, copy.plan.renames
        _assert_ribbons(run, tgt, copies, target, _pid(int(app.Hwnd)), int(app.Hwnd))
        guard.stop()
        assert not guard.seen, guard.seen
    finally:
        app.DisplayAlerts = False
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("EXCEL.EXE", before)


def test_powerpoint_export_hard_edges(root, ui, monkeypatch, tmp_path: Path):
    live_pids, stop_new = _procs()
    before = live_pids("POWERPNT.EXE")
    if before:
        pytest.skip("PowerPoint runs one instance: close it before this test")
    source, _ = _author_excel(tmp_path / "xl")
    target = _author_powerpoint_target(tmp_path)
    stop_new("POWERPNT.EXE", before)
    copies = _workflow(root, ui, monkeypatch, source, target)
    for copy in copies:
        assert any("only runs in Excel" in w for w in copy.plan.warnings), copy.plan.warnings
    import pythoncom
    import win32com.client as com
    import win32gui

    pythoncom.CoInitialize()
    app = com.DispatchEx("PowerPoint.Application")
    try:
        app.Visible = -1
        app.AutomationSecurity = 1
        app.Presentations.Add(WithWindow=-1)
        app.AddIns.Add(str(target)).Loaded = -1  # runs Auto_Open
        time.sleep(1)
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        assert hwnd, "PowerPoint's window was not found"
        tgt = target.name
        guard = DialogGuard(_pid(hwnd))
        guard.start()
        run = guard.run(app)
        assert run(f"{tgt}!TargetSelfTest") == "target-9|100|-3|-2|-5|3|True|T"
        assert run(f"{tgt}!TargetClasses") == "target bag|target ticker|True"
        _assert_copies(run, tgt, copies, "A")
        _assert_ribbons(run, tgt, copies, target, _pid(hwnd), hwnd)
        guard.stop()
        assert not guard.seen, guard.seen
    finally:
        for addin in list(app.AddIns):
            if Path(str(addin.FullName)) == target:
                addin.Loaded = 0
                app.AddIns.Remove(addin.Name)
        for presentation in list(app.Presentations):
            presentation.Saved = -1
            presentation.Close()
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("POWERPNT.EXE", before)
