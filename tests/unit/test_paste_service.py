"""Paste Macro: reading a pasted module, finding its earlier version, merging and checking it."""

from __future__ import annotations

from pathlib import Path

import pytest
from conftest import build_xlam, build_xlam_with_ribbon
from helpers import adapter, make_service

from vba_addin_editor.services import paste_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.search_service import parse_procedures

# What the vba-macro-to-notion skill writes: one block, private helpers, a callback above the main sub.
MACRO = '''Option Explicit

Private Const SHEET_NAME As String = "Summary"

' Ribbon button callback - set onAction="BuildSummary_RibbonCallback" in the ribbon XML
Public Sub BuildSummary_RibbonCallback(control As IRibbonControl)
    BuildSummary
End Sub

Public Sub BuildSummary()
    Dim src As Worksheet, lastRow As Long, r As Long
    Dim total As Currency
    Set src = ActiveWorkbook.Worksheets("Ledger")
    lastRow = LastRowOf(src)
    For r = 2 To lastRow
        If src.Cells(r, 4).Value > 0 Then total = total + src.Cells(r, 4).Value
    Next r
    GetSheet(SHEET_NAME).Range("B2").Value = total
    MsgBox "Total: " & Format$(total, "#,##0.00"), vbInformation
End Sub

Private Function LastRowOf(ws As Worksheet) As Long
    LastRowOf = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
End Function

Private Function GetSheet(sheetName As String) As Worksheet
    On Error Resume Next
    Set GetSheet = ActiveWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If GetSheet Is Nothing Then
        Set GetSheet = ActiveWorkbook.Worksheets.Add
        GetSheet.Name = sheetName
    End If
End Function
'''

FORM_CODE = '''Option Explicit
Private WithEvents cmdOk As MSForms.CommandButton
Public Confirmed As Boolean

Private Sub UserForm_Initialize()
    Set cmdOk = Me.Controls.Add("Forms.CommandButton.1", "cmdOk")
    cmdOk.Caption = "OK"
End Sub

Private Sub cmdOk_Click()
    Confirmed = True
    Me.Hide
End Sub
'''


def draft_of(path: Path):
    return DocumentService(adapter()).open(path)


@pytest.fixture()
def draft(tmp_path: Path):
    return draft_of(build_xlam_with_ribbon(tmp_path / "Tools.xlam"))


@pytest.fixture()
def plain(tmp_path: Path):
    return draft_of(build_xlam(tmp_path / "Plain.xlam"))


def choose(plan: ps.Plan, keep: bool = True) -> list[ps.Choice]:
    return [ps.Choice(p, p.target_id, p.name, keep) for p in plan.pieces]


def paste(draft, text: str, button: ps.ButtonChoice | None = None, keep: bool = True) -> ps.Applied:
    return ps.apply_paste(draft, choose(ps.plan_paste(draft, text), keep), button)


def test_a_new_macro_becomes_a_module_with_a_button(draft):
    plan = ps.plan_paste(draft, MACRO.replace("\n", "\r\n"))
    (piece,) = plan.pieces
    assert (piece.kind, piece.name, piece.main) == (ps.STANDARD, "modBuildSummary", "BuildSummary")
    assert piece.callback == "BuildSummary_RibbonCallback" and piece.target_id is None
    assert ps.existing_button(draft, piece) is None and ps.can_have_button(piece)
    places, best = ps.places(draft)
    assert places[best].display == "Tools › Main"
    button = ps.ButtonChoice("Monthly summary", places[best], image_mso="ChartInsert", tip="Totals the ledger")
    before = [i.key for i in rs.check_ribbon(draft)]
    assert ps.problems(draft, choose(plan), button) == []
    assert draft.find_current("modBuildSummary") is None  # a check changes nothing

    done = ps.apply_paste(draft, choose(plan), button)
    module = draft.find_current("modBuildSummary")
    assert done.module_ids == [module.id] and module.body == MACRO
    xml = draft.xml_part_by_path(done.part_path).text
    element = xml[done.offset : done.offset + done.length]
    assert 'onAction="BuildSummary_RibbonCallback"' in element and 'imageMso="ChartInsert"' in element
    assert 'label="Monthly summary"' in element and 'size="large"' in element
    assert [i.key for i in rs.check_ribbon(draft)] == before
    assert ps.existing_button(draft, piece) == "Monthly summary"


def test_pasting_again_updates_the_module_wherever_it_is(draft):
    first = paste(draft, MACRO)
    draft.module_by_id(first.module_ids[0]).current_name = "Renamed"
    plan = ps.plan_paste(draft, MACRO.replace("> 0", ">= 0"))
    assert plan.pieces[0].target_id == first.module_ids[0]
    count = len(draft.modules)
    ps.apply_paste(draft, choose(plan))
    assert len(draft.modules) == count
    assert ">= 0" in draft.find_current("Renamed").body


def test_the_same_code_changes_nothing_even_after_the_vba_editor_recased_it(draft):
    module = draft.module_by_id(paste(draft, MACRO).module_ids[0])
    module.body = recased = MACRO.replace("lastRow", "LastRow").replace("r = 2", "r  =  2")
    paste(draft, MACRO)
    assert module.body == recased
    assert ps.diff(recased, MACRO) == ""
    changed = ps.diff(recased, MACRO.replace("> 0", "> 5"))
    assert [x for x in changed.split("\n") if x[:1] in "+-" and x[1:3] not in ("++", "--")] == [
        "-        If src.Cells(r, 4).Value > 0 Then total = total + src.Cells(r, 4).Value",
        "+        If src.Cells(r, 4).Value > 5 Then total = total + src.Cells(r, 4).Value",
    ]


OTHER = '''
Private gCount As Long

' Counts things.
Public Sub CountRows()
    gCount = gCount + 1
    Report
End Sub

Private Sub Report()
    MsgBox gCount
End Sub
'''


def test_another_macro_in_the_same_module_is_kept(draft):
    module = draft.module_by_id(paste(draft, MACRO).module_ids[0])
    module.body = MACRO + OTHER
    new = MACRO.replace("Private Function LastRowOf", "Private Function FinalRow").replace("LastRowOf", "FinalRow")
    assert ps.only_in_target(module, new) == ["LastRowOf", "CountRows", "Report"]
    assert ps.keep_by_default(draft, module, new)
    paste(draft, new)
    body = module.body
    assert "Private gCount As Long" in body and body.index("gCount As Long") < body.index("Public Sub")
    assert "' Counts things.\nPublic Sub CountRows()" in body and body.count("Option Explicit") == 1
    assert "Function FinalRow" in body and body.endswith("End Sub\n")
    assert ps.block_problems(body) == [] and ps._cut_off(body) is None


def test_a_helper_the_new_version_dropped_goes_away(draft):
    module = draft.module_by_id(paste(draft, MACRO + "\nPrivate Sub Unused()\nEnd Sub\n").module_ids[0])
    assert ps.only_in_target(module, MACRO) == ["Unused"]
    assert not ps.keep_by_default(draft, module, MACRO)
    paste(draft, MACRO, keep=False)
    assert "Unused" not in module.body


def test_what_other_modules_lose_is_said(draft):
    paste(draft, MACRO.replace("Private Function LastRowOf", "Public Function LastRowOf"))
    draft.find_current("Module1").body += "\nSub Other()\n    MsgBox LastRowOf(ActiveSheet)\nEnd Sub\n"
    (problem,) = ps.problems(draft, choose(ps.plan_paste(draft, MACRO)))
    assert problem == "LastRowOf is now Private, but Module1 uses it."


@pytest.mark.parametrize(
    ("text", "words"),
    [
        ("", "no text"),
        ("Please fix the macro for me", "no VBA code"),
        ('<customUI><button id="a"/></customUI>', "no VBA code"),
        (MACRO[: MACRO.index("    For r")], "stops in the middle of BuildSummary"),
        (MACRO[MACRO.index("    Set src") :], "start of the code is missing"),
        (MACRO.replace("End Sub\n\nPublic", "\nPublic"), "BuildSummary_RibbonCallback has no End Sub"),
        ("Private Sub Workbook_Open()\n    MsgBox 1\nEnd Sub\n", "ThisWorkbook"),
    ],
)
def test_text_that_cannot_be_pasted_is_refused(draft, text, words):
    with pytest.raises(ps.PasteError, match=words):
        ps.plan_paste(draft, text)


def test_a_copied_page_with_a_form_makes_both(draft):
    macro = MACRO.replace('    MsgBox "Total', '    frmAsk.Show\n    MsgBox "Total')
    page = (
        f"# BuildSummary Macro\n\nTotals the ledger.\n\n```visual basic\n{macro}```\n\n"
        f"## frmAsk (UserForm)\n\nInsert > UserForm, then paste.\n\n```visual basic\n{FORM_CODE}```\n"
    )
    plan = ps.plan_paste(draft, page)
    assert [(p.kind, p.name) for p in plan.pieces] == [(ps.STANDARD, "modBuildSummary"), (ps.FORM, "frmAsk")]
    assert ps.problems(draft, choose(plan)) == []
    ps.apply_paste(draft, choose(plan))
    form = draft.find_current("frmAsk")
    assert draft.is_form(form) and form.body == FORM_CODE
    result = make_service().save_addin(draft)
    assert result.kind == "success", result
    saved = draft_of(draft.baseline.path)
    assert saved.is_form(saved.find_current("frmAsk")) and "frmAsk.Show" in saved.find_current("modBuildSummary").body


def test_a_form_pasted_on_its_own_takes_the_name_the_macro_uses(draft):
    plan = ps.plan_paste(draft, MACRO.replace("    LastRowOf", "    frmAsk.Show\n    LastRowOf"))
    (problem,) = ps.problems(draft, choose(plan))
    assert problem == "frmAsk is not in this add-in yet. Paste the UserForm's code next."
    ps.apply_paste(draft, choose(plan))
    (form,) = ps.plan_paste(draft, FORM_CODE).pieces
    assert (form.kind, form.name, form.target_id) == (ps.FORM, "frmAsk", None)
    made = paste(draft, FORM_CODE).module_ids[0]
    # Its new version goes into the same form, whose layout is left alone.
    layout = draft.module_by_id(made).form_storage
    text = FORM_CODE.replace('"OK"', '"Go"')
    assert ps.plan_paste(draft, "' UserForm: frmAsk\n" + text).pieces[0].target_id == made
    paste(draft, "' UserForm: frmAsk\n" + text)
    assert '"Go"' in draft.module_by_id(made).body and draft.module_by_id(made).form_storage is layout


def test_code_without_a_callback_gets_one_with_its_button(draft):
    code = "Sub Tidy()\n    Helper\nEnd Sub\nSub Helper()\nEnd Sub\n"
    plan = ps.plan_paste(draft, code)
    assert plan.pieces[0].main == "Tidy" and plan.pieces[0].callback == ""
    places, best = ps.places(draft)
    done = ps.apply_paste(draft, choose(plan), ps.ButtonChoice("Tidy", places[best]))
    module = draft.module_by_id(done.module_ids[0])
    assert "Public Sub Tidy_RibbonCallback(control As IRibbonControl)\n    Tidy\nEnd Sub" in module.body
    # The callback was made here, so the next version from outside does not have it: it stays.
    again = ps.plan_paste(draft, code.replace("    Helper", "    Helper\n    Beep"))
    assert again.pieces[0].target_id == module.id and ps.existing_button(draft, again.pieces[0]) == "Tidy"
    assert ps.keep_by_default(draft, module, again.pieces[0].code)
    ps.apply_paste(draft, choose(again))
    assert "Beep" in module.body and module.body.count("Tidy_RibbonCallback") == 1


HINTS = "' Button: Month end\n' Group: {group}\n' Icon: ChartInsert\n' Size: small\n' Tip: Totals\n' Module: modMonth\n"


@pytest.mark.parametrize(
    ("group", "display", "new_group", "new_tab"),
    [
        ("Tools > Menus", "Tools › Menus", False, False),
        ("menus", "Tools › Menus", False, False),
        ("Tools > Reports", "New group on Tools", True, False),
        ("Finance > Reports", "New tab", True, True),
    ],
)
def test_comments_at_the_top_say_where_the_button_goes(draft, group, display, new_group, new_tab):
    (piece,) = ps.plan_paste(draft, HINTS.format(group=group) + MACRO).pieces
    hints = piece.hints
    assert (hints.button, hints.icon, hints.size, hints.tip) == ("Month end", "ChartInsert", "normal", "Totals")
    assert piece.name == "modMonth"
    places, best = ps.places(draft, hints)
    place = places[best]
    assert (place.display, place.new_group, place.new_tab) == (display, new_group, new_tab)
    choice = ps.ButtonChoice(hints.button, place, hints.group, hints.tab, hints.icon, hints.size)
    done = ps.apply_paste(draft, [ps.Choice(piece, None, piece.name)], choice)
    xml = draft.xml_part_by_path(done.part_path).text
    home = rs.innermost_container(rs.find_containers(xml, done.part_path), done.part_path, done.offset)
    wanted = [hints.tab or "Tools", hints.group]
    assert [x.casefold() for x in home.display.split(" › ")] == [x.casefold() for x in wanted]
    assert make_service().save_addin(draft).kind == "success"


def test_a_file_without_a_ribbon_gets_one(plain):
    plan = ps.plan_paste(plain, MACRO)
    places, best = ps.places(plain)
    assert [(p.new_tab, p.container) for p in places] == [(True, None)] and best == 0
    done = ps.apply_paste(plain, choose(plan), ps.ButtonChoice("Sum", places[0], "Build", "Reports"))
    (box,) = rs.find_containers(plain.xml_part_by_path(done.part_path).text, done.part_path)
    assert box.display == "Reports › Build"
    assert make_service().save_addin(plain).kind == "success"


@pytest.mark.parametrize(
    ("old", "new", "words"),
    [
        ("    Next r\n", "", "For on line 15 has no Next"),
        ("    Next r\n", "    Next r\n    End If\n", "line 18 has End If without If"),
        ("    lastRow = LastRowOf(src)", "    lastRow = LastRowIn(src)", "LastRowIn is used here but not found"),
        ("    lastRow = LastRowOf(src)", "    Prepare src, 1", "Prepare is used here but not found"),
        ("Total: ", "Total ✓: ", "✓ (line 19)"),
        ("Private Function LastRowOf", "Private Sub GetSheet()\nEnd Sub\nPrivate Function LastRowOf", "declared 2 times"),
        ("BuildSummary_RibbonCallback(", "Hello(", "Hello is also in"),
    ],
)
def test_mistakes_in_the_code_are_named(draft, old, new, words):
    if "Hello" in new:
        draft.find_current("Module1").body = "Public Sub Hello(control As IRibbonControl)\nEnd Sub\n"
    (piece,) = ps.plan_paste(draft, MACRO.replace(old, new, 1)).pieces
    found = ps.problems(draft, [ps.Choice(piece, None, piece.name)])
    assert any(words in line for line in found), found


# Valid code that a careless check would complain about.
TRICKY = '''Option Explicit
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As LongPtr)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
#End If
Private Type TRow
    Name As String
    Value As Double
End Type
Private mCache As Object

Public Sub Tricky()
    Dim arr() As Variant, i As Long, j As Long, d As Object, rows() As TRow
    ReDim arr(1 To 3): ReDim rows(1 To 2)
    Set d = CreateObject("Scripting.Dictionary")
    If i = 0 Then i = 1 Else i = 2
    If i = 1 Then For j = 1 To 2: arr(j) = j: Next j
    If i = 1 Then
        d("a") = 1: d.Add "b", 2
    ElseIf i = 2 Then
        Sleep 10
    Else: DoEvents
    End If
    For i = 1 To 2: For j = 1 To 2
        rows(i).Value = arr(j)
    Next j, i
    Do While i < 5: i = i + 1: Loop
    Do
        i = i - 1
        If i < 0 Then Exit Do
    Loop Until i = 0
    While i < 3
        i = i + 1
    Wend
    With ActiveSheet
        .Range("A1").Value = Application.WorksheetFunction.Sum(1, 2)
        With .Cells(1, 1)
            .Value = UCase$("x") & Chr$(10) & "It's _
        End With
    End With
    Select Case i
        Case 1: MsgBox "one"
        Case Else
            Debug.Print Join(Array("a", "b"), ","), _
                Now
    End Select
    Rem 5" pipe
    On Error GoTo Failed
    Open "c:\\x.txt" For Input As #1: Close #1
    Call Shell("cmd", vbHide)
    Exit Sub
Failed:
    Err.Raise vbObjectError + 1, , "x"
    Resume Next
End Sub
'''.replace("It's _\n", "It's\"\n")


def test_valid_code_is_not_complained_about(draft):
    plan = ps.plan_paste(draft, TRICKY)
    assert plan.pieces[0].kind == ps.STANDARD
    assert ps.problems(draft, choose(plan)) == []


def test_small_forms_and_classes_are_recognised(draft):
    form = "Private Sub cmdCancel_Click()\n    Unload Me\nEnd Sub\n"
    assert ps.plan_paste(draft, form).pieces[0].kind == ps.FORM
    handler = "Public WithEvents btn As Object\n\nPrivate Sub btn_Click()\n    MsgBox btn.Caption\nEnd Sub\n"
    made = paste(draft, handler).module_ids[0]
    assert ps.plan_paste(draft, handler).pieces[0].target_id == made
    plain = "Public Sub Go()\n    MsgBox Me.Name\nEnd Sub\n"
    assert ps.plan_paste(draft, plain).pieces[0].kind == ps.CLASS


def test_a_leftover_attribute_line_is_not_a_difference(draft):
    module = draft.module_by_id(paste(draft, MACRO).module_ids[0])
    module.body = 'Attribute VB_Name = "modOld"\n' + MACRO
    paste(draft, MACRO)
    assert module.body.startswith("Attribute")


def test_web_pages_leave_odd_spaces_behind(draft):
    text = "\ufeff" + 'Sub A()\n\u00a0\u00a0\u00a0\u00a0MsgBox "a\u00a0b"\u200b\nEnd Sub'
    assert ps.plan_paste(draft, text).pieces[0].code == 'Sub A()\n    MsgBox "a\u00a0b"\nEnd Sub\n'


def test_a_class_and_an_exported_file(draft):
    text = (
        "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n"
        'Attribute VB_Name = "clsLedger"\nAttribute VB_Exposed = False\n'
        "Option Explicit\nPrivate mTotal As Double\n\nPublic Property Get Total() As Double\n    Total = mTotal\n"
        "End Property\nPublic Property Let Total(v As Double)\n    mTotal = v\nEnd Property\n"
    )
    plan = ps.plan_paste(draft, text)
    (piece,) = plan.pieces
    assert (piece.kind, piece.name) == (ps.CLASS, "clsLedger") and not ps.can_have_button(piece)
    assert ps.problems(draft, choose(plan)) == []
    made = paste(draft, text).module_ids[0]
    assert ps.plan_paste(draft, text).pieces[0].target_id == made
    assert make_service().save_addin(draft).kind == "success"


RUNS = """Option Explicit
Public Sub Run_RibbonCallback(control As IRibbonControl)
    RunIt
End Sub
Public Sub RunIt()
    Dim ledger As clsLedger
    Set ledger = New clsLedger
    %s
End Sub
"""
CLASSES = {
    "property": (
        "ledger.Add 5: MsgBox ledger.Total",
        ("Private mTotal As Double\n\nPublic Property Get Total() As Double\n    Total = mTotal\nEnd Property\n\n"
        "Public Sub Add(ByVal amount As Double)\n    mTotal = mTotal + amount\nEnd Sub\n"),
    ),
    "methods": (
        "With ledger\n        .Clear\n        MsgBox .Count\n    End With",
        (
            "Private mItems As Collection\n\nPublic Sub Clear()\n    Set mItems = New Collection\nEnd Sub\n\n"
            "Public Function Count() As Long\n    Count = mItems.Count\nEnd Function\n"
        ),
    ),
    "fields": ("ledger.Amount = 5", "Option Explicit\nPublic Name As String\nPublic Amount As Double\n"),
}


@pytest.mark.parametrize("style", CLASSES)
def test_a_class_is_known_by_how_the_macro_uses_it(draft, style):
    use, code = CLASSES[style]
    macro = RUNS % use
    page = f"```vba\n{macro}```\n\n```vba\n{code}```\n"
    plan = ps.plan_paste(draft, page)
    assert [(p.kind, p.name) for p in plan.pieces] == [(ps.STANDARD, "modRunIt"), (ps.CLASS, "clsLedger")]
    assert ps.problems(draft, choose(plan)) == []

    # One after the other: the first paste says what is missing, the second fills it in.
    first = ps.plan_paste(draft, macro)
    assert any("clsLedger is not in this add-in yet" in p for p in ps.problems(draft, choose(first)))
    paste(draft, macro)
    (second,) = ps.plan_paste(draft, code).pieces
    assert (second.kind, second.name) == (ps.CLASS, "clsLedger")
    made = paste(draft, code).module_ids[0]
    assert ps.plan_paste(draft, page).pieces[1].target_id == made
    assert make_service().save_addin(draft).kind == "success"


@pytest.mark.parametrize(
    "page",
    [
        "' Class: clsBox\nPublic Width As Double\n",
        "## clsBox (Class module)\n```vba\nPublic Width As Double\n```\n",
        "**Class module: `clsBox`**\n```vba\nPublic Width As Double\n```\n",
        "### clsBox\n```vba\nPublic Width As Double\n```\n",
    ],
)
def test_a_class_named_in_a_comment_or_heading(draft, page):
    (piece,) = ps.plan_paste(draft, page).pieces
    assert (piece.kind, piece.name) == (ps.CLASS, "clsBox")


def test_a_page_as_the_notion_skill_writes_it(draft):
    page = (
        "Totals the ledger.\n\n```visual basic\n' Button: Run it\n' Group: Reports > Build\n' Tip: Totals\n"
        + RUNS % "ledger.Amount = 5\n    frmAsk.Show"
        + "```\n\n## clsLedger (Class module)\n\n```visual basic\n' Class: clsLedger\nOption Explicit\nPublic Amount As Double\n"
        "```\n\n## frmAsk (UserForm)\n\n```visual basic\n' UserForm: frmAsk\nOption Explicit\n"
        "Private WithEvents btnOk As MSForms.CommandButton\n\nPrivate Sub btnOk_Click()\n    Me.Hide\nEnd Sub\n```\n"
    )
    plan = ps.plan_paste(draft, page)
    assert [(p.kind, p.name) for p in plan.pieces] == [
        (ps.STANDARD, "modRunIt"), (ps.CLASS, "clsLedger"), (ps.FORM, "frmAsk"),
    ]
    assert plan.pieces[0].hints.button == "Run it" and ps.problems(draft, choose(plan)) == []
    # Each block copied alone is known too, by its first line.
    blocks = [b.split("\n", 1)[1] for b in page.split("```")[1::2]]
    assert [ps.plan_paste(draft, b).pieces[0].name for b in blocks] == ["modRunIt", "clsLedger", "frmAsk"]
    paste(draft, page)
    assert make_service().save_addin(draft).kind == "success"


def test_a_helper_module_is_not_taken_for_a_class(draft):
    helper = "Private mLast As Long\n\nPublic Function Total(n As Long) As Long\n    mLast = n\n    Total = n\nEnd Function\n"
    page = f"```vba\n{RUNS % 'ledger.Total 1: MsgBox Total(2)'}```\n```vba\n{helper}```\n"
    assert [p.kind for p in ps.plan_paste(draft, page).pieces] == [ps.STANDARD, ps.STANDARD]
    (alone,) = ps.plan_paste(draft, helper).pieces
    assert alone.kind == ps.STANDARD and alone.unsure
    assert not ps.plan_paste(draft, MACRO).pieces[0].unsure


def test_library_classes_are_not_missed(draft):
    code = RUNS.replace("clsLedger", "Collection") % "ledger.Add New Scripting.Dictionary: ledger.Add New RegExp"
    assert ps.problems(draft, choose(ps.plan_paste(draft, code))) == []


def test_a_predeclared_class_stays_one(draft):
    text = (
        "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n"
        'Attribute VB_Name = "clsApp"\nAttribute VB_PredeclaredId = True\n'
        "Option Explicit\n\nPublic Function Title() As String\n    Title = \"x\"\nEnd Function\n"
    )
    paste(draft, text)
    assert make_service().save_addin(draft).kind == "success"
    again = DocumentService(adapter()).open(draft.baseline.path).find_current("clsApp")
    saved = DocumentService(adapter()).open(draft.baseline.path).baseline.modules
    header = next(m.hidden_header for m in saved if m.original_name == "clsApp")
    assert "VB_PredeclaredId = True" in header and again.body.startswith("Option Explicit")


def test_edits_made_here_since_the_last_paste_are_noticed(draft):
    path = draft.baseline.path
    module = draft.module_by_id(paste(draft, MACRO).module_ids[0])
    assert not ps.changed_since_paste(path, module)  # never pasted before: nothing to compare with
    ps.remember(path, [(module.current_name, [module.body])])
    module.body = module.body.replace("lastRow", "LASTROW")
    assert not ps.changed_since_paste(path, module)
    module.body = module.body.replace("> 0", "> 1")
    assert ps.changed_since_paste(path, module)


@pytest.mark.parametrize("line", ['x = "abc', "Rem 5\" pipe", "x = 1: Rem it\"s"])
def test_a_stray_quote_does_not_hide_the_next_procedures(line):
    body = f'Sub A()\n    {line}\nEnd Sub\nSub B()\n    y = "d"\nEnd Sub\nSub C()\nEnd Sub\n'
    assert [(p.name, p.line) for p in parse_procedures(body, "m")] == [("A", 1), ("B", 4), ("C", 7)]


def _add_with_button(draft, code, menu=None, icon=None):
    plan = ps.plan_paste(draft, code)
    hints = plan.pieces[0].hints
    places, best = ps.places(draft, hints)
    button = ps.ButtonChoice(
        "Go", places[best], hints.group, hints.tab, image_mso="AutoSum", icon=icon,
        menu=ps.menus_to_make(hints, places[best]) if menu is None else menu,
    )
    assert ps.problems(draft, choose(plan), button) == []
    ps.apply_paste(draft, choose(plan), button)
    return places[best]


def _home(draft):
    """Where the button of MACRO is: the container shown to the user."""
    text = rs.ribbon_parts(draft)[0].text
    at = text.index('onAction="BuildSummary_RibbonCallback"')
    return [c.display for c in rs.find_containers(text) if c.open_start < at < c.close_start][-1]


@pytest.mark.parametrize(
    ("hint", "home", "made"),
    [
        ("' Group: Tools > Menus > More", "Tools › Menus › More", 0),
        ("' Group: Tools > Menus > more > Deep", "Tools › Menus › More › Deep", 1),
        ("' Group: Tools > Main\n' Menu: Exports > Month end", "Tools › Main › Exports › Month end", 2),
        ("' Menu: More", "Tools › Menus › More", 0),
        ("' Group: Tools > Fresh > Exports", "Tools › Fresh › Exports", 1),
        ("' Group: Finance > Build > Exports > Month end", "Finance › Build › Exports › Month end", 2),
    ],
)
def test_a_button_goes_into_any_menu_or_a_new_one(draft, hint, home, made):
    before = rs.ribbon_parts(draft)[0].text.count("<menu ")
    _add_with_button(draft, f"{hint}\n{MACRO}")
    assert _home(draft) == home
    assert rs.ribbon_parts(draft)[0].text.count("<menu ") == before + made
    assert make_service().save_addin(draft).kind == "success"


def test_a_typed_menu_that_exists_is_used(draft):
    before = rs.ribbon_parts(draft)[0].text.count("<menu ")
    _add_with_button(draft, "' Group: Tools > Menus\n" + MACRO, menu=" MORE > Deep ")
    assert _home(draft) == "Tools › Menus › More › Deep"
    assert rs.ribbon_parts(draft)[0].text.count("<menu ") == before + 1


def test_a_menu_in_a_file_without_a_ribbon(tmp_path):
    plain = DocumentService(adapter()).open(build_xlam(tmp_path / "Plain.xlam"))
    _add_with_button(plain, "' Group: Reports > Build > Exports\n" + MACRO)
    assert _home(plain) == "Reports › Build › Exports"


def test_an_own_picture_on_a_button_in_a_submenu(draft):
    from PIL import Image

    from vba_addin_editor.services import icon_service

    icon = icon_service.make_icon(Image.new("RGB", (400, 300), (200, 30, 30)))
    _add_with_button(draft, "' Group: Tools > Main > Exports > Month end\n" + MACRO, icon=icon)
    text = rs.ribbon_parts(draft)[0].text
    button = text[text.index("<button", text.index('label="Month end"')) :].split("/>")[0]
    assert 'image="' in button and "imageMso" not in button and "size=" not in button
    assert len(draft.added_member_paths()) >= 1
    assert make_service().save_addin(draft).kind == "success"
