"""Exporting again brings the earlier copy up to date where it is; sheets and their parts come along."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from sheet_builders import PNG, TEMPLATE_CODE, build_template_source
from test_export_everything import NS, PART, _addin, _apply_save_reopen, _body, _open

from vba_addin_editor.services import export_links as links
from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc

SRC_RIBBON = f"""<customUI xmlns="{NS}" onLoad="StartRibbon">
  <ribbon>
    <tabs>
      <tab id="tabSrc" label="Source">
        <group id="grpCalc" label="Calculations">
          <button id="btnTrend" label="Trending" size="large" onAction="TrendCallback" imageMso="ChartInsert" />
          <button id="btnSum" label="Sum" onAction="SumCallback" imageMso="AutoSum" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""
CALC = """Option Explicit
Private gRibbon As IRibbonUI

Public Sub StartRibbon(ribbon As IRibbonUI)
    Set gRibbon = ribbon
End Sub

Public Sub TrendCallback(control As IRibbonControl)
    MsgBox Rate(1) & "v1"
End Sub

Public Sub SumCallback(control As IRibbonControl)
    MsgBox Rate(2)
End Sub

Public Function Rate(ByVal n As Long) As Double
    Rate = n * 2
End Function
"""
TGT_RIBBON = f"""<customUI xmlns="{NS}">
  <ribbon>
    <tabs>
      <tab id="tabMine" label="Mine">
        <group id="grpMine" label="Own">
          <button id="btnMine" label="Mine" onAction="MyOwn" imageMso="Help" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""


def _source(folder: Path, code: str = CALC, ribbon: str = SRC_RIBBON, **more):
    folder.mkdir(parents=True, exist_ok=True)
    return _open(_addin(folder / "Source.xlam", {"Calc": code, **more}, ribbon=ribbon))


def _target(folder: Path):
    return _open(_addin(folder / "Target.xlam", {"Own": "Public Sub MyOwn(c As IRibbonControl)\nEnd Sub\n"}, ribbon=TGT_RIBBON))


def _control(source, control_id: str) -> ps.ExportItem:
    return ps.ExportItem.of_control(next(c for c in ps.portable_controls(source) if c.control_id == control_id))


def _plan(source, target, *items, **options) -> ps.PortPlan:
    options.setdefault("check_references", False)
    plan = ps.plan_export(source, target, list(items), suffix=ps.default_suffix(target), **options)
    assert plan.ok, plan.describe()
    return plan


def _buttons(draft) -> list[tuple[str, str]]:
    return [
        (e.attr("id"), e.attr("label")) for e in rs.element_tree(draft.xml_part_by_path(PART).text)
        if rs.local_name(e.name) == "button"
    ]


def _nothing_changed(plan: ps.PortPlan, target) -> None:
    assert [m.body for m in plan.draft.modules] == [m.body for m in target.modules]
    assert [(p.path, p.text) for p in plan.draft.xml_parts] == [(p.path, p.text) for p in target.xml_parts]
    assert not plan.draft.binary_parts and not plan.draft.removed_parts
    assert set(plan.outcomes.values()) == {ps.SAME}


def test_a_changed_macro_updates_the_copy_in_place(tmp_path: Path):
    source = _source(tmp_path / "a")
    target = _target(tmp_path / "t")
    first = _plan(source, target, _control(source, "btnTrend"))
    assert first.outcomes == {next(iter(first.outcomes)): ps.NEW}
    here = _apply_save_reopen(target, first)
    _nothing_changed(_plan(source, here, _control(source, "btnTrend")), here)

    newer = _source(tmp_path / "b", CALC.replace('"v1"', '"v2"'), SRC_RIBBON.replace('"ChartInsert"', '"ChartTrendline"'))
    again = _plan(newer, here, _control(newer, "btnTrend"))
    assert list(again.outcomes.values()) == [ps.UPDATE]
    assert again.renames == [] and again.summary == [] and again.warnings == []
    assert any("TrendCallback_Target" in line for line in again.updates)
    after = _apply_save_reopen(here, again)
    assert [m.current_name for m in after.modules] == [m.current_name for m in here.modules]
    assert '"v2"' in _body(after, "Calc") and '"v1"' not in _body(after, "Calc")
    ribbon = after.xml_part_by_path(PART).text
    assert ribbon.count('label="Trending"') == 1 and 'imageMso="ChartTrendline"' in ribbon
    assert rs.new_issues(after) == []


def test_what_was_done_to_the_copy_here_is_kept(tmp_path: Path):
    """The button's place, a macro added to the copied module, and another button in its group."""
    source, target = _source(tmp_path / "a"), _target(tmp_path / "t")
    ps.apply_port(target, _plan(source, target, _control(source, "btnTrend")))
    module = target.find_current("Calc")
    module.body += "\nPublic Sub OnlyHere()\n    MsgBox Rate_Target(3)\nEnd Sub\n"
    part = target.xml_part_by_path(PART)
    button = next(line for line in part.text.split("\n") if 'label="Trending"' in line)
    part.text = part.text.replace(button + "\n", "").replace(
        '<button id="btnMine"', button.strip() + '\n          <button id="btnMine"'
    )
    newer = _source(tmp_path / "b", CALC.replace('"v1"', '"v2"'))
    plan = _plan(newer, target, _control(newer, "btnTrend"))
    assert "Sub OnlyHere()" in _body(plan.draft, "Calc") and '"v2"' in _body(plan.draft, "Calc")
    ids = [i for i, _label in _buttons(plan.draft)]
    assert ids == ["btnTrend", "btnMine"]  # still first in the group it was moved to
    assert "Own" in next(iter(plan.places.values()))


def test_adding_another_copy_is_still_possible(tmp_path: Path):
    source, target = _source(tmp_path / "a"), _target(tmp_path / "t")
    ps.apply_port(target, _plan(source, target, _control(source, "btnTrend")))
    plan = _plan(source, target, _control(source, "btnTrend"), update=False)
    assert [label for _i, label in _buttons(plan.draft)].count("Trending") == 2
    assert sum("TrendCallback" in m.body for m in plan.draft.modules) == 2


def test_choosing_another_place_moves_the_copy(tmp_path: Path):
    source, target = _source(tmp_path / "a"), _target(tmp_path / "t")
    ps.apply_port(target, _plan(source, target, _control(source, "btnTrend")))
    item = _control(source, "btnTrend")
    own = next(t for t in ps.port_targets(target, item.control) if t.container.control_id == "grpMine")
    plan = _plan(source, target, ps.ExportItem.of_control(item.control, own))
    text = plan.draft.xml_part_by_path(PART).text
    assert text.count('label="Trending"') == 1
    assert "grpBtnTrend" not in text  # the group the first export made for it was left empty
    assert text.index("btnMine") < text.index("btnTrend")


def test_a_second_button_joins_the_copied_module(tmp_path: Path):
    """The code both share, and the ribbon's start-up, are there once."""
    source, target = _source(tmp_path / "a"), _target(tmp_path / "t")
    here = _apply_save_reopen(target, _plan(source, target, _control(source, "btnTrend")))
    plan = _plan(source, here, _control(source, "btnSum"))
    assert list(plan.outcomes.values()) == [ps.NEW]
    code = [m.body for m in plan.draft.modules if "Calc)" in m.body or "module Calc" in m.body]
    assert len(code) == 1 and code[0].count("Function Rate_Target(") == 1
    assert "SumCallback_Target" in code[0] and "TrendCallback_Target" in code[0]


def test_a_changed_signature_reaches_every_copy_that_calls_it(tmp_path: Path):
    extra = "Public Sub Report()\n    MsgBox Rate(5)\nEnd Sub\n"
    source, target = _source(tmp_path / "a", Reports=extra), _target(tmp_path / "t")
    ps.apply_port(target, _plan(source, target, ps.ExportItem.of_macro("Reports", "Report"), _control(source, "btnTrend")))
    target.find_current("Own").body += "\nPublic Sub Mine2()\n    MsgBox Rate_Target(9)\nEnd Sub\n"
    code = CALC.replace("Rate(ByVal n As Long)", "Rate(ByVal n As Long, ByVal k As Long)")
    code = code.replace("Rate(1)", "Rate(1, 1)").replace("Rate(2)", "Rate(2, 1)")
    newer = _source(tmp_path / "b", code, Reports=extra.replace("Rate(5)", "Rate(5, 1)"))
    plan = _plan(newer, target, _control(newer, "btnTrend"))
    assert "Rate_Target(5, 1)" in _body(plan.draft, "Reports")
    assert any("Own uses Rate_Target" in w for w in plan.warnings)


def test_the_ribbon_start_up_is_not_called_twice(tmp_path: Path):
    code = CALC.replace('MsgBox Rate(1) & "v1"', 'gRibbon.Invalidate')
    source, target = _source(tmp_path / "a", code), _target(tmp_path / "t")
    here = _apply_save_reopen(target, _plan(source, target, _control(source, "btnTrend")))
    assert 'onLoad="' in here.xml_part_by_path(PART).text
    _nothing_changed(_plan(source, here, _control(source, "btnTrend")), here)


def test_calls_another_export_added_stay(tmp_path: Path):
    """Two add-ins with an Auto_Open each go into one: updating the first keeps the second's call."""
    auto = "Public Sub Auto_Open()\n    Debug.Print \"{0}\"\nEnd Sub\n"
    source, target = _source(tmp_path / "a", Boot=auto.format("one")), _target(tmp_path / "t")
    ps.apply_port(target, _plan(source, target, ps.ExportItem.of_startup()))
    other = _open(_addin(tmp_path / "o" / "Other.xlam", {"Begin": auto.format("other")}))
    ps.apply_port(target, _plan(other, target, ps.ExportItem.of_startup()))
    assert "    Auto_Open_Target\n" in _body(target, "Boot")
    newer = _source(tmp_path / "b", Boot=auto.format("two"))
    plan = _plan(newer, target, ps.ExportItem.of_startup())
    body = _body(plan.draft, "Boot")
    assert '"two"' in body and body.count("Auto_Open_Target") == 1
    again = _plan(other, plan.draft, ps.ExportItem.of_startup())
    assert _body(again.draft, "Boot") == body


def test_workbook_events_are_updated_not_doubled(tmp_path: Path):
    book = "Private Sub Workbook_Open()\n    Debug.Print \"{0}\"\nEnd Sub\n"

    def made(folder: str, text: str):
        return _open(_addin(tmp_path / folder / "Source.xlam", {"M": "Public Sub A()\nEnd Sub\n"}, book=book.format(text)))

    target = _target(tmp_path / "t")
    here = _apply_save_reopen(target, _plan(made("a", "one"), target, ps.ExportItem.of_startup()))
    _nothing_changed(_plan(made("a2", "one"), here, ps.ExportItem.of_startup()), here)
    plan = _plan(made("b", "two"), here, ps.ExportItem.of_startup())
    assert len(plan.draft.modules) == len(here.modules)
    assert _body(plan.draft, "ThisWorkbook") == _body(here, "ThisWorkbook")
    assert any('"two"' in m.body for m in plan.draft.modules)


@pytest.mark.parametrize("marked", [True, False])
def test_a_class_is_updated_also_without_its_mark(tmp_path: Path, marked: bool):
    use = {"Uses": "Public Sub Go()\n    Dim c As New Counter\n    c.Add\nEnd Sub\n"}
    klass = "Private n As Long\nPublic Sub Add()\n    n = n + {0}\nEnd Sub\n"
    source = _open(_addin(tmp_path / "a" / "Source.xlam", use, classes={"Counter": klass.format(1)}))
    target = _target(tmp_path / "t")
    ps.apply_port(target, _plan(source, target, ps.ExportItem.of_macro("Uses", "Go")))
    counter = target.find_current("Counter")
    assert links.origin_of(counter.body) == links.Origin("Source.xlam", links.CLASS, "Counter")
    if not marked:  # as versions before 0.20 copied it
        counter.body = links.without_marker(counter.body)
    newer = _open(_addin(tmp_path / "b" / "Source.xlam", use, classes={"Counter": klass.format(5)}))
    plan = _plan(newer, target, ps.ExportItem.of_macro("Uses", "Go"))
    assert "n = n + 5" in _body(plan.draft, "Counter") and len(plan.draft.modules) == len(target.modules)


def test_a_class_of_the_targets_own_is_never_taken_for_a_copy(tmp_path: Path):
    use = {"Uses": "Public Sub Go()\n    Dim c As New Counter\n    c.Add\nEnd Sub\n"}
    klass = "Private n As Long\nPublic Sub Add()\n    n = n + {0}\nEnd Sub\n"
    source = _open(_addin(tmp_path / "a" / "Source.xlam", use, classes={"Counter": klass.format(1)}))
    mine = {"Mine": "Public Sub Own()\n    Dim c As New Counter\n    c.Add\nEnd Sub\n"}
    target = _open(_addin(tmp_path / "t" / "Target.xlam", mine, classes={"Counter": klass.format(7)}))
    for _round in range(2):
        ps.apply_port(target, _plan(source, target, ps.ExportItem.of_macro("Uses", "Go")))
    assert _body(target, "Counter") == klass.format(7)
    assert len([m for m in target.modules if m.current_name.startswith("Counter")]) == 2


# -- worksheets ---------------------------------------------------------------------------------


def _sheets(draft) -> list[str]:
    return [s.name for s in sc.book_of(draft).sheets]


def _part(draft, name: str) -> str:
    book = sc.book_of(draft)
    return book.part_text(book.sheet_named(name).part)


def test_a_template_named_in_an_index_cell_comes_along(tmp_path: Path):
    source, target = _open(build_template_source(tmp_path / "a" / "Source.xlam")), _target(tmp_path / "t")
    plan = _plan(source, target, _control(source, "btnApply"))
    assert plan.sheets == {"TPL_INDEX": ps.NEW, "TPL_A": ps.NEW} and plan.warnings == []
    here = _apply_save_reopen(target, plan)
    assert _sheets(here) == ["Sheet1", "TPL_INDEX", "TPL_A"]  # not "Unrelated"
    with zipfile.ZipFile(here.baseline.path) as package:
        members = {n: package.read(n) for n in package.namelist()}
    sheet = members["xl/worksheets/sheet3.xml"].decode()
    for element in ("<drawing ", "<legacyDrawing ", "<tablePart "):
        assert element in sheet
    assert PNG in members.values()
    assert b"TPL_A!$B$2" in members["xl/charts/chart1.xml"]
    assert b"Without tax" in members["xl/comments1.xml"]
    assert b"Note" in members["xl/drawings/vmlDrawing1.vml"] and b'"Button"' not in members["xl/drawings/vmlDrawing1.vml"]
    types = members["[Content_Types].xml"].decode()
    for name in members:
        if name.startswith("xl/") and name.endswith(".xml") and "/_rels/" not in name:
            assert f'PartName="/{name}"' in types, name
    assert 'Extension="vml"' in types and 'Extension="png"' in types


def test_only_a_changed_sheet_is_written_again(tmp_path: Path):
    source, target = _open(build_template_source(tmp_path / "a" / "Source.xlam")), _target(tmp_path / "t")
    here = _apply_save_reopen(target, _plan(source, target, _control(source, "btnApply")))
    _nothing_changed(_plan(source, here, _control(source, "btnApply")), here)

    newer = _open(build_template_source(tmp_path / "b" / "Source.xlam", price="99"))
    plan = _plan(newer, here, _control(newer, "btnApply"))
    assert plan.sheets == {"TPL_INDEX": ps.SAME, "TPL_A": ps.UPDATE}
    assert list(plan.outcomes.values()) == [ps.UPDATE]
    after = _apply_save_reopen(here, plan)
    assert _sheets(after) == ["Sheet1", "TPL_INDEX", "TPL_A"]
    assert "<v>99</v>" in _part(after, "TPL_A")
    before = {n: z for n, z in _names(here).items()}
    assert _names(after) == before  # the picture, chart, note and table use the parts there were
    assert sc.book_of(after).sheet_named("TPL_A").state == "veryHidden"
    _nothing_changed(_plan(newer, after, _control(newer, "btnApply")), after)


def _names(draft) -> dict[str, int]:
    with zipfile.ZipFile(draft.baseline.path) as package:
        return dict.fromkeys(sorted(package.namelist()), 0)


def test_a_renamed_template_is_still_found(tmp_path: Path):
    """The target has a TPL_A and a tblPrices of its own: the copies' names follow into the index
    cell, the chart and the code."""
    source = _open(build_template_source(tmp_path / "a" / "Source.xlam"))
    target = _open(build_template_source(tmp_path / "t" / "Target.xlam", title="Mine", code="Public Sub X()\nEnd Sub\n"))
    plan = _plan(source, target, _control(source, "btnApply"))
    assert _sheets(plan.draft) == ["TPL_INDEX", "TPL_A", "Unrelated", "TPL_INDEX (Source)", "TPL_A (Source)"]
    assert "TPL_A (Source)" in _part(plan.draft, "TPL_INDEX (Source)")
    assert "'TPL_A (Source)'!$B$2" in plan.draft.xml_part_by_path("xl/charts/chart2.xml").text
    assert 'displayName="tblPrices_Target"' in plan.draft.xml_part_by_path("xl/tables/table2.xml").text
    code = _body(plan.draft, "Templates1") if plan.draft.find_current("Templates1") else next(
        m.body for m in plan.draft.modules if "ApplyTemplate_Target" in m.body
    )
    assert '"TPL_INDEX (Source)"' in code and 'ListObjects("tblPrices_Target")' in code
    here = _apply_save_reopen(target, plan)
    _nothing_changed(_plan(source, here, _control(source, "btnApply")), here)


def test_a_sheet_can_be_left_behind(tmp_path: Path):
    source, target = _open(build_template_source(tmp_path / "a" / "Source.xlam")), _target(tmp_path / "t")
    plan = _plan(source, target, _control(source, "btnApply"), skip_sheets=frozenset({"tpl_a"}))
    assert _sheets(plan.draft) == ["Sheet1", "TPL_INDEX"]


@pytest.mark.parametrize(
    "lookup",
    [
        'Workbooks("Source.xlam").Worksheets("TPL_A").Copy',
        "Workbooks(ThisWorkbook.Name).Worksheets(\"TPL_A\").Copy",
        'Dim n As String\n    n = "A"\n    ThisWorkbook.Worksheets("TPL_" & n).Copy',
        'Dim n As String\n    n = "TPL_A"\n    ThisWorkbook.Worksheets(n).Copy',
        'With Application.ThisWorkbook\n        .Worksheets("TPL_A").Copy\n    End With',
        'Dim s As Worksheet\n    For Each s In ThisWorkbook.Worksheets\n        If s.Name = "TPL_A" Then s.Copy\n    Next',
    ],
)
def test_ways_to_name_a_sheet_of_the_add_in(tmp_path: Path, lookup: str):
    code = TEMPLATE_CODE[: TEMPLATE_CODE.index("    Dim wb")] + f"    {lookup}\nEnd Sub\n"
    source = _open(build_template_source(tmp_path / "a" / "Source.xlam", code=code))
    plan = _plan(source, _target(tmp_path / "t"), _control(source, "btnApply"))
    assert "TPL_A" in _sheets(plan.draft), plan.describe()


@pytest.mark.parametrize(
    "lookup",
    [
        'ActiveWorkbook.Worksheets("TPL_A").Copy',
        'Worksheets("TPL_A").Copy',
        'Dim b As Workbook\n    Set b = ThisWorkbook\n    Set b = ActiveWorkbook\n    b.Worksheets("TPL_A").Copy',
        'ActiveSheet.Name = "TPL_A"\n    Debug.Print ThisWorkbook.Worksheets.Count',
    ],
)
def test_sheets_of_other_workbooks_are_left_alone(tmp_path: Path, lookup: str):
    code = TEMPLATE_CODE[: TEMPLATE_CODE.index("    Dim wb")] + f"    {lookup}\nEnd Sub\n"
    source = _open(build_template_source(tmp_path / "a" / "Source.xlam", code=code))
    plan = _plan(source, _target(tmp_path / "t"), _control(source, "btnApply"))
    assert _sheets(plan.draft) == ["Sheet1"]


def test_everything_copied_earlier_is_listed(tmp_path: Path):
    source, target = _open(build_template_source(tmp_path / "a" / "Source.xlam")), _target(tmp_path / "t")
    assert ps.earlier_copies(source, target, suffix="_Target") == []
    ps.apply_port(target, _plan(source, target, _control(source, "btnApply")))
    keys = {item.key for item in ps.earlier_copies(source, target, suffix="_Target")}
    assert {"m:Templates.ApplyTemplate", "w:TPL_INDEX", "w:TPL_A"} <= keys
    assert any(key.startswith("c:") for key in keys)


def test_with_two_copies_one_is_updated_as_a_whole(tmp_path: Path):
    """The parts of the two are never mixed: a macro of one must not end up calling the other's."""
    modules = {
        "Calc": CALC.replace("Rate(1)", "Rate(1) + Level").replace("Rate(2)", 'Rate(2) & "Calc"'),
        "Store": 'Public Level As Long\nPublic Sub Raise()\n    Dim b As New CBag\n    b.Add "Calc", Rate(3)\nEnd Sub\n',
    }
    bag = {"CBag": "Private m As Long\nPublic Sub Add(ByVal k As String, ByVal v As Double)\n    Level = Level + v\nEnd Sub\n"}
    (tmp_path / "a").mkdir()
    (tmp_path / "b").mkdir()

    def source(folder: str, calc: str):
        return _open(_addin(tmp_path / folder / "Source.xlam", {**modules, "Calc": calc}, classes=bag, ribbon=SRC_RIBBON))

    old = source("a", modules["Calc"])
    target = _target(tmp_path / "t")
    items = [_control(old, "btnTrend"), _control(old, "btnSum"), ps.ExportItem.of_macro("Store", "Raise")]
    for _ in range(2):
        target = _apply_save_reopen(target, _plan(old, target, *items, update=False))
    before = {m.current_name: m.body for m in target.modules}
    assert len([n for n in before if n.startswith("Store")]) == 2 == len([n for n in before if n.startswith("CBag")])
    earlier = ps.earlier_copies(old, target, suffix=ps.default_suffix(target))
    _nothing_changed(_plan(old, target, *earlier), target)

    new = source("b", modules["Calc"].replace('"v1"', '"v2"'))
    plan = _plan(new, target, *earlier)
    after = {m.current_name: m.body for m in _apply_save_reopen(target, plan).modules}
    changed = [n for n in after if after[n] != before.get(n)]
    assert after.keys() == before.keys() and len(changed) == 1 and '"v2"' in after[changed[0]], changed


@pytest.mark.parametrize("head", ['Attribute VB_Name = "Calc"\nOption Explicit', 'Option Explicit\n\nAttribute VB_Name = "Calc"'])
def test_a_leftover_module_name_line_stays_behind(tmp_path: Path, head: str):
    """Code pasted from a .bas file can hold one; in the copy it would name the wrong module."""
    source = _source(tmp_path / "a")
    module = source.find_current("Calc")
    module.body = module.body.replace("Option Explicit", head, 1)
    items, _notes = ps.everything(source, target := _target(tmp_path / "t"))
    here = _apply_save_reopen(target, _plan(source, target, *items))
    assert "Attribute VB_Name" not in _body(here, "Calc") and "Option Explicit" in _body(here, "Calc")
    items, _notes = ps.everything(source, here)  # as the dialog asks again
    _nothing_changed(_plan(source, here, *items), here)
