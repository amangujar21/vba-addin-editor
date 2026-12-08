"""Deleting a ribbon control together with the code behind it (removal_service)."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from conftest import build_port_source, build_xlam_with_ribbon
from helpers import make_service
from sheet_builders import build_sheet_source

from vba_addin_editor.domain.document import ModuleDisplayKind, ModuleDraft, new_module_id
from vba_addin_editor.services import removal_service as rm
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services.document_service import DocumentService

PART = "customUI/customUI14.xml"
NS = "http://schemas.microsoft.com/office/2009/07/customui"


def _add_module(draft, name: str, body: str, *, kind: str = "standard") -> ModuleDraft:
    standard = kind == "standard"
    mod = ModuleDraft(
        id=new_module_id(),
        origin_name=None,
        current_name=name,
        body=body,
        kind=ModuleDisplayKind.STANDARD if standard else ModuleDisplayKind.CLASS,
        pyopenvba_kind="standard" if standard else "other",
        is_new=True,
        is_deleted=False,
        destructive_ops_safe=True,
        can_delete=True,
        can_rename=True,
        project_item_kind=kind,
    )
    draft.modules.append(mod)
    return mod


def _ribbon(*buttons: str, on_load: str = "") -> str:
    load = f' onLoad="{on_load}"' if on_load else ""
    rows = "\n".join(f"          {b}" for b in buttons)
    return (
        f'<customUI xmlns="{NS}"{load}>\n  <ribbon>\n    <tabs>\n      <tab id="tabT" label="Tools">\n'
        f'        <group id="grpG" label="Main">\n{rows}\n        </group>\n'
        "      </tab>\n    </tabs>\n  </ribbon>\n</customUI>\n"
    )


def _start(draft, control_id: str, part: str = PART) -> int:
    text = draft.xml_part_by_path(part).text
    return next(e.start for e in rs.element_tree(text) if e.attr("id") == control_id)


def _plan(draft, control_id: str) -> rm.RemovalPlan:
    return rm.plan_removal(draft, PART, [_start(draft, control_id)])


@pytest.fixture()
def source(tmp_path: Path):
    return DocumentService().open(build_port_source(tmp_path / "Source.xlam"))


@pytest.fixture()
def blank(tmp_path: Path):
    """An add-in with a ribbon part whose XML each test writes, and modules it adds."""
    return DocumentService().open(build_xlam_with_ribbon(tmp_path / "Blank.xlam"))


def _use(blank, xml: str, **modules: str):
    blank.xml_part_by_path(PART).text = xml
    for name, body in modules.items():
        _add_module(blank, name, body)
    return blank


# -- what the macro reaches and what else uses it ---------------------------------------------


def test_a_shared_callback_keeps_everything(source):
    # btnReport's RunReport is also the menu item's callback: nothing of it may go.
    plan = _plan(source, "btnReport")
    assert [c.name for c in plan.candidates] == ["RibbonCode", "Helpers", "Counter"]
    assert plan.default_ticks() == set()
    helpers = plan.candidate("Helpers")
    assert helpers is not None and helpers.shared
    assert any("In menu" in u.who and u.chain == ("RibbonCode.RunReport", "Helpers.BuildReport") for u in helpers.users)
    assert plan.candidate("Counter").users[0].chain[-1] == "Counter"
    assert plan.images == ["rIdImg1"]
    warnings = plan.warnings({"helpers"})
    assert any("In menu" in line for line in warnings["helpers"])


def test_a_whole_group_takes_its_modules_and_leaves_the_onload(source):
    plan = _plan(source, "grpReports")
    ribbon_code = plan.candidate("RibbonCode")
    assert ribbon_code is not None and ribbon_code.shared  # the ribbon's onLoad lives there
    assert [u.who for u in ribbon_code.users] == ["the ribbon's onLoad (OnLoadRibbon)"]
    assert {o.label for o in ribbon_code.orphans} == {
        "RibbonCode.RunReport", "RibbonCode.AfterReport", "RibbonCode.Unrelated"
    }
    ticks = plan.default_ticks()
    assert ticks == {
        "helpers", "counter", "p:ribboncode.runreport", "p:ribboncode.afterreport", "p:ribboncode.unrelated"
    }
    assert plan.candidate("Helpers").unrelated == ("NotNeeded",)
    assert plan.warnings(ticks) == {}

    deleted = rm.apply_removal(source, plan, ticks)
    assert deleted == ["Helpers", "Counter"]
    text = source.xml_part_by_path(PART).text
    assert "grpReports" not in text and "tabSrc" in text
    gone = {m.current_name for m in source.modules if m.is_deleted}
    assert gone == {"Helpers", "Counter"} and source.find_current("Helpers") is None
    body = source.find_current("RibbonCode").body
    assert "OnLoadRibbon" in body and "RunReport" not in body and "AfterReport" not in body
    assert "Sub Unrelated" not in body and not body.startswith("\n") and "\n\n\n" not in body
    assert source.removed_member_paths() == ["customUI/images/report.png"]


def test_removing_a_group_saves_and_reopens(source, tmp_path):
    plan = _plan(source, "grpReports")
    rm.apply_removal(source, plan, plan.default_ticks())
    result = make_service().save_addin(source)
    assert result.kind == "success", result
    reopened = DocumentService().open(source.baseline.path)
    names = {m.current_name for m in reopened.modules}
    assert "Helpers" not in names and "Counter" not in names and "RibbonCode" in names
    with zipfile.ZipFile(source.baseline.path) as package:
        assert "customUI/images/report.png" not in package.namelist()
        assert "grpReports" not in package.read(PART).decode()


def test_only_the_callback_goes_when_its_module_is_shared(source):
    plan = _plan(source, "btnOther")
    assert plan.default_ticks() == {"p:ribboncode.unrelated"}
    assert plan.images == []
    rm.apply_removal(source, plan, plan.default_ticks())
    assert not any(m.is_deleted for m in source.modules)
    assert "Sub Unrelated" not in source.find_current("RibbonCode").body
    assert "btnOther" not in source.xml_part_by_path(PART).text


def test_a_module_shared_through_a_chain_is_found(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>', '<button id="btnB" label="B" onAction="RunB"/>'),
        ModA="Public Sub RunA(control As IRibbonControl)\n    Shared.Work\nEnd Sub\n",
        ModB="Public Sub RunB(control As IRibbonControl)\n    Middle\nEnd Sub\n",
        Mid="Public Sub Middle()\n    Work\nEnd Sub\n",
        Shared="Public Sub Work()\n    MsgBox 1\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    assert [c.name for c in plan.candidates] == ["ModA", "Shared"]
    assert plan.default_ticks() == {"moda"}
    (use,) = plan.candidate("Shared").users
    assert use.kind == "ribbon" and use.who == "Tools › Main › B (onAction=RunB)"
    assert use.chain == ("ModB.RunB", "Mid.Middle", "Shared.Work")
    assert "Mid.Middle" in use.describe()


def test_code_that_stays_and_calls_a_module_keeps_it(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA="Public Sub RunA(control As IRibbonControl)\n    Helper\nEnd Sub\n",
        Lib="Public Sub Helper()\nEnd Sub\n",
        Other="Public Sub ByHand()\n    Lib.Helper\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    assert not plan.candidate("Lib").shared  # nothing *runs* ByHand from the ribbon ...
    assert plan.default_ticks() == {"moda"}  # ... but deleting Lib would break it
    assert plan.kept_references({"moda", "lib"}) == {"lib": ["Other.ByHand"]}
    assert plan.warnings({"moda", "lib"}) == {"lib": ["still referred to by Other.ByHand, which stays"]}
    assert "Other.ByHand" in plan.why_kept(plan.candidate("Lib"), {"moda"})


def test_startup_code_and_macro_strings_count(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA=(
            "Public Sub RunA(control As IRibbonControl)\n"
            '    Application.Run "Later"\n'
            '    Application.OnTime Now, "Timer.Tick"\n'
            "End Sub\n"
        ),
        Deferred="Public Sub Later()\nEnd Sub\n",
        Timer="Public Sub Tick()\nEnd Sub\n",
        Boot="Public Sub Auto_Open()\n    Timer.Tick\nEnd Sub\n",
        Chatty='Public Sub Talk()\n    MsgBox "Later"\nEnd Sub\n',
    )
    plan = _plan(blank, "btnA")
    assert [c.name for c in plan.candidates] == ["ModA", "Deferred", "Timer"]
    timer = plan.candidate("Timer")
    assert timer.reached == ("ModA.RunA", "Timer.Tick")
    assert [(u.kind, u.chain) for u in timer.users] == [("startup", ("Boot.Auto_Open", "Timer.Tick"))]
    # "Later" in a MsgBox only looks like a macro name: it does not keep Deferred from
    # going, and is not code that would stop compiling.
    assert plan.default_ticks() == {"moda", "deferred"}


def test_class_modules_and_locked_modules(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA="Public Sub RunA(control As IRibbonControl)\n    Dim t As New Tally\n    t.Add\n    OrdinaryClass.X\nEnd Sub\n",
    )
    _add_module(blank, "Tally", "Public Sub Add()\nEnd Sub\n", kind="class")
    plan = _plan(blank, "btnA")
    tally = plan.candidate("Tally")
    assert tally is not None and tally.kind_label == "class module" and tally.deletable
    assert "moda" in plan.default_ticks() and "tally" in plan.default_ticks()
    locked = blank.find_current("ModA")
    locked.can_delete, locked.is_new, locked.restriction_reason = False, False, "unknown"
    plan = _plan(blank, "btnA")
    mod_a = plan.candidate("ModA")
    assert not mod_a.deletable and "could not be verified" in mod_a.blocked
    assert [o.label for o in mod_a.orphans] == ["ModA.RunA"]
    assert "moda" not in plan.default_ticks() and "p:moda.runa" in plan.default_ticks()
    with pytest.raises(rm.RemovalError):
        rm.apply_removal(blank, plan, {"moda"})


def test_worksheets_are_listed_and_formulas_keep_their_functions(tmp_path):
    path = build_sheet_source(tmp_path / "Sheets.xlam")
    with zipfile.ZipFile(path, "a") as package:
        package.writestr(PART, _ribbon('<button id="btnRates" label="Rates" onAction="RatesClick"/>'))
    draft = DocumentService().open(path)
    _add_module(
        draft, "RatesButton",
        "Public Sub RatesClick(control As IRibbonControl)\n    ShowRates\n    MsgBox AddTax(1)\nEnd Sub\n",
    )
    plan = _plan(draft, "btnRates")
    assert {s.name for s in plan.sheets} == {"Rates", "Data"}
    pricing = plan.candidate("Pricing")
    assert any(u.kind == "formula" and "sheet Data" in u.who for u in pricing.users)
    assert {o.label for o in pricing.orphans} == {"Pricing.ShowRates"}
    assert plan.default_ticks() == {"ratesbutton", "p:pricing.showrates"}
    text = plan.describe(plan.default_ticks())
    assert "Worksheets the code uses (not deleted):" in text and "Rates" in text


def test_the_other_ribbon_part_keeps_its_code(source):
    from vba_addin_editor.domain.document import XmlPartDraft

    xml = source.xml_part_by_path(PART).text
    source.xml_parts.append(
        XmlPartDraft(
            path="customUI/customUI.xml", text=xml, original_text=xml, encoding="utf-8", bom=b"",
            newline="\n", is_relationships_part=False, is_content_types_part=False,
        )
    )
    plan = _plan(source, "btnOther")
    users = plan.candidate("RibbonCode").users
    assert any(u.who == "customUI.xml: Source › Reports › Other (onAction=Unrelated)" for u in users)
    assert plan.default_ticks() == set()  # the 2007 ribbon still runs Unrelated


def test_nothing_to_delete_outside_the_skeleton(source):
    text = source.xml_part_by_path(PART).text
    tabs = next(e for e in rs.element_tree(text) if rs.local_name(e.name) == "tabs")
    with pytest.raises(rm.RemovalError, match="skeleton"):
        rm.plan_removal(source, PART, [tabs.start])
    with pytest.raises(rm.RemovalError):
        rm.plan_removal(source, PART, [])


def test_a_stale_plan_changes_nothing(source):
    plan = _plan(source, "grpReports")
    part = source.xml_part_by_path(PART)
    part.text = part.text.replace('label="Reports"', 'label="Reports!"')
    before = part.text
    with pytest.raises(rm.RemovalError):
        rm.apply_removal(source, plan, plan.default_ticks())
    assert part.text == before and not any(m.is_deleted for m in source.modules)


@pytest.mark.parametrize(
    ("body", "span", "expected"),
    [
        ("Sub A()\nEnd Sub\n\nSub B()\nEnd Sub\n", (0, 16), "Sub B()\nEnd Sub\n"),
        ("Sub A()\nEnd Sub\n\nSub B()\nEnd Sub\n", (17, 33), "Sub A()\nEnd Sub\n"),
        ("Sub A()\nEnd Sub\n\nSub B()\nEnd Sub\n\nSub C()\nEnd Sub\n", (17, 33), "Sub A()\nEnd Sub\n\nSub C()\nEnd Sub\n"),
        ("Option Explicit\nSub B()\nEnd Sub\n", (16, 32), "Option Explicit\n"),
    ],
)
def test_cut_spans_leaves_tidy_code(body, span, expected):
    assert rm.cut_spans(body, [span]) == expected


# -- review of 0.16.0: nothing unseen goes, nothing unrelated is picked ----------------------


def _two_buttons(blank, run_a: str, run_b: str = "    MsgBox 1\n", **modules: str):
    return _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>', '<button id="btnB" label="B" onAction="RunB"/>'),
        ModA=f"Public Sub RunA(control As IRibbonControl)\n{run_a}End Sub\n",
        ModB=f"Public Sub RunB(control As IRibbonControl)\n{run_b}End Sub\n",
        **modules,
    )


def test_a_procedure_in_an_if_block_shows_the_block(blank):
    _two_buttons(
        blank,
        "    Exports.ExportOne\n",
        "    Exports.Keep\n",
        Exports=(
            "Public Sub Keep()\nEnd Sub\n\n"
            "#If VBA7 Then\nPublic Sub ExportOne()\nEnd Sub\n\nPublic Sub ExportTwo()\nEnd Sub\n#End If\n"
        ),
    )
    plan = _plan(blank, "btnA")
    exports = plan.candidate("Exports")
    assert exports.shared and exports.used == ("ExportOne",)
    assert set(exports.unrelated) == {"Keep", "ExportTwo"}
    (orphan,) = exports.orphans
    assert orphan.label == "Exports.ExportOne" and orphan.together == ("ExportTwo",)
    assert "ExportTwo" in orphan.display
    assert orphan.key not in plan.default_ticks()  # never without the user's own tick
    assert plan.doubts({orphan.key}) == {orphan.key: ["ExportTwo in the same #If block goes with it"]}
    rm.apply_removal(blank, plan, {"moda", orphan.key})
    body = blank.find_current("Exports").body
    assert "Sub Keep" in body and "ExportOne" not in body and "ExportTwo" not in body


def test_locals_and_parameters_hide_project_names(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA=(
            "Public Sub RunA(control As IRibbonControl)\n"
            "    Dim Totals As Long: Static Count As Long\n"
            "    Totals = 5: Count = Count + 1\n"
            "    Inner Totals\n"
            "End Sub\n\n"
            "Private Sub Inner(ByVal Scale As Long)\n    Debug.Print Scale\nEnd Sub\n"
        ),
        MathTools="Public Function Totals() As Long\nEnd Function\n",
        Counters="Public Count As Long\n",
        Geometry="Public Function Scale() As Long\nEnd Function\n",
    )
    plan = _plan(blank, "btnA")
    assert [c.name for c in plan.candidates] == ["ModA"]
    # Qualified, the module's own name is still meant.
    mod_a = blank.find_current("ModA")
    mod_a.body = mod_a.body.replace("    Inner Totals\n", "    Inner MathTools.Totals\n")
    assert [c.name for c in _plan(blank, "btnA").candidates] == ["ModA", "MathTools"]


def test_only_the_macro_argument_of_run_names_a_macro(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA=(
            "Public Sub RunA(control As IRibbonControl)\n"
            '    Application.Run "ProcessTag", "Tally"\n'
            '    x = Application.Run("Tags.Lookup", "Recount")\n'
            '    Application.Run "\'Other.xlam\'!Utilities.Tidy"\n'
            '    Application.OnTime Now + TimeValue("00:00:01"), "Later"\n'
            "End Sub\n"
        ),
        Tags="Public Sub ProcessTag(name As String)\nEnd Sub\n\nPublic Function Lookup(n)\nEnd Function\n",
        Counts="Public Sub Tally()\nEnd Sub\n\nPublic Sub Recount()\nEnd Sub\n",
        Utilities="Public Sub Tidy()\nEnd Sub\n",
        Deferred="Public Sub Later()\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    assert [c.name for c in plan.candidates] == ["ModA", "Tags", "Deferred"]
    # This workbook's own name is this workbook.
    mod_a = blank.find_current("ModA")
    mod_a.body = mod_a.body.replace("Other.xlam", "Blank.xlam")
    assert "Utilities" in [c.name for c in _plan(blank, "btnA").candidates]


def test_a_form_loaded_by_name_keeps_it(blank):
    _two_buttons(blank, "    EntryForm.Show\n", '    UserForms.Add("EntryForm").Show\n')
    _add_module(blank, "EntryForm", "Option Explicit\n", kind="userform")
    plan = _plan(blank, "btnA")
    form = plan.candidate("EntryForm")
    assert form is not None and form.kind == "form"
    assert [u.chain for u in form.users] == [("ModB.RunB", "EntryForm")]
    assert plan.default_ticks() == {"moda"}
    assert plan.kept_references({"moda", "entryform"}) == {"entryform": ["ModB.RunB"]}


def test_an_ambiguous_callback_ticks_nothing_it_alone_reaches(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="ShowReport"/>'),
        Reports="Public Sub ShowReport(control As IRibbonControl)\n    Lib.Build\nEnd Sub\n",
        Lib="Public Sub Build()\nEnd Sub\n",
        Admin="Private Sub ShowReport()\nEnd Sub\n\nPublic Sub Purge()\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    assert {c.name for c in plan.candidates} == {"Reports", "Lib", "Admin"}
    assert all(c.uncertain for c in plan.candidates)
    assert plan.default_ticks() == set()
    doubts = plan.doubts({"admin"})
    assert "Reports.ShowReport or Admin.ShowReport" in doubts["admin"][0]
    assert "Check these are the controls' code" in plan.describe({"admin"})


def test_property_accessors_are_one_row(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>', on_load="OnLoadRibbon"),
        Settings=(
            "Public Sub OnLoadRibbon(ribbon As IRibbonUI)\nEnd Sub\n\n"
            "Public Sub RunA(control As IRibbonControl)\n    Limit = Limit + 1\nEnd Sub\n\n"
            "Public Property Get Limit() As Long\nEnd Property\n\n"
            "Public Property Let Limit(ByVal value As Long)\nEnd Property\n"
        ),
    )
    plan = _plan(blank, "btnA")
    orphans = plan.candidate("Settings").orphans
    assert [o.label for o in orphans] == ["Settings.RunA", "Settings.Limit"]
    assert len(orphans[1].indexes) == 2 and len({o.key for o in orphans}) == 2
    rm.apply_removal(blank, plan, plan.default_ticks())
    body = blank.find_current("Settings").body
    assert "OnLoadRibbon" in body and "Limit" not in body and "RunA" not in body


def test_a_plan_made_on_other_text_changes_nothing(source):
    plan = _plan(source, "btnOther")
    part = source.xml_part_by_path(PART)
    part.text = part.text.replace('id="btnOther"', 'id="btnOTHER"')  # same length
    before = part.text
    with pytest.raises(rm.RemovalError):
        rm.apply_removal(source, plan, plan.default_ticks())
    assert part.text == before

    plan = _plan(source, "btnOTHER")
    module = source.find_current("RibbonCode")
    module.body += "\n' a note\n"
    before = part.text
    with pytest.raises(rm.RemovalError):
        rm.apply_removal(source, plan, plan.default_ticks())
    assert part.text == before and "Sub Unrelated" in module.body


def test_a_local_named_like_its_class_still_uses_the_class(blank):
    # Dim Report As New Report: the variable hides the class's name, but not after As/New.
    _two_buttons(
        blank,
        "    Dim r As New Report\n    r.Run\n",
        "    Dim Report As New Report\n    Report.Run\n",
    )
    _add_module(blank, "Report", "Public Sub Run()\nEnd Sub\n", kind="class")
    plan = _plan(blank, "btnA")
    report = plan.candidate("Report")
    assert report is not None and [u.chain for u in report.users] == [("ModB.RunB", "Report")]
    assert plan.default_ticks() == {"moda"}
    assert plan.kept_references({"moda", "report"}) == {"report": ["ModB.RunB"]}
    # Set x = New Report and a typed parameter count too.
    mod_b = blank.find_current("ModB")
    mod_b.body = (
        "Public Sub RunB(control As IRibbonControl)\n    Dim Report As Object\n"
        "    Set Report = New Report\nEnd Sub\n\n"
        "Private Sub Show(Report As Report)\nEnd Sub\n"
    )
    plan = _plan(blank, "btnA")
    assert plan.candidate("Report").shared and plan.default_ticks() == {"moda"}


def test_a_form_name_built_from_strings_keeps_it(blank):
    _two_buttons(blank, "    EntryForm.Show\n", '    UserForms.Add("Entry" & "Form").Show\n')
    _add_module(blank, "EntryForm", "Option Explicit\n", kind="userform")
    _add_module(blank, "OtherForm", "Option Explicit\n", kind="userform")
    plan = _plan(blank, "btnA")
    form = plan.candidate("EntryForm")
    assert [u.chain for u in form.users] == [("ModB.RunB", "EntryForm")]
    assert plan.default_ticks() == {"moda"}
    assert plan.kept_references({"moda", "entryform"}) == {"entryform": ["ModB.RunB"]}


def test_a_form_name_only_known_when_it_runs_keeps_every_form(blank):
    _two_buttons(blank, "    EntryForm.Show\n", '    Dim n As String\n    n = "Entry"\n    UserForms.Add(n & "Form").Show\n')
    _add_module(blank, "EntryForm", "Option Explicit\n", kind="userform")
    plan = _plan(blank, "btnA")
    form = plan.candidate("EntryForm")
    assert form.shared and plan.default_ticks() == {"moda"}
    assert "ModB.RunB" in form.users[0].describe()


def test_a_macro_name_built_from_strings_is_the_macro_run(blank):
    _two_buttons(
        blank,
        "    Utilities.Tally\n",
        '    Application.Run "Util" & "ities.Tally"\n',
        Utilities="Public Sub Tally()\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    assert plan.candidate("Utilities").shared and plan.default_ticks() == {"moda"}
    # The button's own Run of a built name is followed too.
    _two_buttons_b = blank.find_current("ModB")
    _two_buttons_b.body = "Public Sub RunB(control As IRibbonControl)\n    MsgBox 1\nEnd Sub\n"
    mod_a = blank.find_current("ModA")
    mod_a.body = 'Public Sub RunA(control As IRibbonControl)\n    Application.Run "Utilities" & ".Tally"\nEnd Sub\n'
    assert [c.name for c in _plan(blank, "btnA").candidates] == ["ModA", "Utilities"]


def test_a_workbook_macro_name_passed_as_data_is_not_run(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA=(
            "Public Sub RunA(control As IRibbonControl)\n"
            '    Application.Run "LogLabel", "\'Blank.xlam\'!Utilities.Tally"\n'
            "End Sub\n\n"
            "Public Sub LogLabel(s As String)\n    Debug.Print s\nEnd Sub\n"
        ),
        Utilities="Public Sub Tally()\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    assert [c.name for c in plan.candidates] == ["ModA"]
    # As the macro argument it is this workbook's macro.
    mod_a = blank.find_current("ModA")
    mod_a.body = mod_a.body.replace('"LogLabel", ', "")
    assert "Utilities" in [c.name for c in _plan(blank, "btnA").candidates]


def test_a_workbook_macro_name_passed_as_data_still_counts_for_other_buttons(blank):
    _two_buttons(
        blank,
        "    Utilities.Tally\n",
        '    Debug.Print "\'Blank.xlam\'!Utilities.Tally"\n',
        Utilities="Public Sub Tally()\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    # It only looks like a macro name: other code's use of it warns but does not block.
    assert plan.candidate("Utilities").shared


def test_a_module_variable_named_like_its_class_still_uses_the_class(blank):
    _two_buttons(blank, "    Dim r As New Report\n    r.Run\n", "    Report.Run\n")
    mod_b = blank.find_current("ModB")
    mod_b.body = "Private Report As New Report\n\n" + mod_b.body
    _add_module(blank, "Report", "Public Sub Run()\nEnd Sub\n", kind="class")
    plan = _plan(blank, "btnA")
    assert plan.candidate("Report").shared and plan.default_ticks() == {"moda"}
    assert plan.kept_references({"moda", "report"}) == {"report": ["ModB.Report"]}


def test_a_macro_name_ending_a_built_string_counts_for_other_buttons(blank):
    _two_buttons(
        blank,
        "    Utilities.Tally\n",
        "    With CommandBars(\"Cell\").Controls.Add\n"
        "        .OnAction = \"'\" & ThisWorkbook.Name & \"'!Utilities.Tally\"\n"
        "    End With\n",
        Utilities="Public Sub Tally()\nEnd Sub\n",
    )
    plan = _plan(blank, "btnA")
    assert plan.candidate("Utilities").shared and plan.default_ticks() == {"moda"}


def test_an_onaction_naming_this_workbook_runs_its_macro(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA=(
            "Public Sub RunA(control As IRibbonControl)\n"
            "    With CommandBars(\"Cell\").Controls.Add\n"
            "        .OnAction = \"'Blank.xlam'!Utilities.Tally\"\n"
            "    End With\n"
            "End Sub\n"
        ),
        Utilities="Public Sub Tally()\nEnd Sub\n",
    )
    assert [c.name for c in _plan(blank, "btnA").candidates] == ["ModA", "Utilities"]


def test_a_named_macro_argument_runs_only_for_a_runner(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA=(
            "Public Sub RunA(control As IRibbonControl)\n"
            '    LogLabel Macro:="\'Blank.xlam\'!Utilities.Tally"\n'
            '    LogLabel Procedure:="Deferred.Later"\n'
            "End Sub\n\n"
            "Public Sub LogLabel(Optional Macro As String, Optional Procedure As String)\n"
            "    Debug.Print Macro, Procedure\nEnd Sub\n"
        ),
        Utilities="Public Sub Tally()\nEnd Sub\n",
        Deferred="Public Sub Later()\nEnd Sub\n",
    )
    assert [c.name for c in _plan(blank, "btnA").candidates] == ["ModA"]
    # Given to Run, OnTime or MacroOptions by name, it is the macro run.
    mod_a = blank.find_current("ModA")
    mod_a.body = (
        "Public Sub RunA(control As IRibbonControl)\n"
        '    x = Application.Run(Macro:="\'Blank.xlam\'!Utilities.Tally")\n'
        '    Application.OnTime Now + TimeValue("00:00:01"), Procedure:="Deferred.Later"\n'
        "End Sub\n"
    )
    assert [c.name for c in _plan(blank, "btnA").candidates] == ["ModA", "Utilities", "Deferred"]


def test_a_variable_named_like_a_module_hides_its_members(blank):
    _use(
        blank,
        _ribbon('<button id="btnA" label="A" onAction="RunA"/>'),
        ModA=(
            "Private Totals As New Collection\n\n"
            "Public Sub RunA(control As IRibbonControl)\n"
            "    Dim Utilities As New Collection\n"
            "    Utilities.Add 42\n"
            "    Totals.Add 1\n"
            "End Sub\n"
        ),
        Utilities="Public Sub Add(n)\nEnd Sub\n",
        Totals="Public Sub Add(n)\nEnd Sub\n",
    )
    assert [c.name for c in _plan(blank, "btnA").candidates] == ["ModA"]
    # The module itself, qualified by its name, is still meant.
    mod_a = blank.find_current("ModA")
    mod_a.body = mod_a.body.replace("    Dim Utilities As New Collection\n", "")
    assert [c.name for c in _plan(blank, "btnA").candidates] == ["ModA", "Utilities"]
