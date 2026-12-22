"""Copying between open add-ins: the copy dialog, Export to / Import from, drag onto a tab."""

from __future__ import annotations

import time
import tkinter as tk
from pathlib import Path

import pytest
from conftest import build_port_source as build_source
from conftest import build_xlam, build_xlam_with_ribbon
from helpers import make_service
from pyopenvba import ExcelFile
from sheet_builders import build_sheet_source, build_template_source

from vba_addin_editor.adapters.pyopenvba_adapter import PyOpenVBAAdapter
from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.ui import export_dialog as ed
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.export_dialog import CHECKED, INCLUDED, UNCHECKED, ExportDialog

PART = "customUI/customUI14.xml"

ON_CALLBACK_ERROR = mw.MainWindow._on_callback_error  # before conftest replaces it


@pytest.fixture()
def root(tmp_path: Path, monkeypatch):
    monkeypatch.setenv("VBAAE_SESSION_ROOT", str(tmp_path / "sessions"))
    try:
        tk_root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    tk_root.withdraw()
    try:
        yield tk_root
    finally:
        tk_root.destroy()


@pytest.fixture(autouse=True)
def _notes(monkeypatch):
    """The "please check" note after a copy is collected, not shown."""
    shown: list[str] = []
    monkeypatch.setattr(mw.messagebox, "showinfo", lambda _t, msg, **_k: shown.append(msg))
    return shown


@pytest.fixture()
def window(root, tmp_path: Path):
    """Two tabs: the target (Ribbon.xlam), then the source (Source.xlam), which is showing."""
    win = mw.MainWindow(root)
    win.save_service.process_probe = lambda _p: False
    win.load_path(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam"))
    win.load_path(build_source(tmp_path / "src" / "Source.xlam"))
    root.update()
    return win


def _dialog(win, source, target, preselect=(), **options):
    def plan(items, suffix, label="", **more):
        return ps.plan_export(
            source, target, items, suffix=suffix, group_label=label, check_references=False, **more
        )

    def earlier():
        items = ps.earlier_copies(source, target, suffix="_Ribbon")
        return plan(items, "_Ribbon") if items else None

    return ExportDialog(
        win.root,
        source=source,
        target_name=target.baseline.path.name,
        targets_for=lambda c: ps.port_targets(target, c),
        plan=plan,
        suffix="_Ribbon",
        preselect=preselect,
        earlier=earlier,
        **options,
    )


def _shown(dialog, *, details: bool = False) -> str:
    dialog.details_var.set(details)
    dialog._show_plan()
    return dialog.preview.get("1.0", "end")


def _key(draft, control_id: str) -> str:
    control = next(c for c in ps.portable_controls(draft) if c.control_id == control_id)
    return f"c:{control.key}"


def test_dialog_ticks_several_things_and_plans_them_together(window):
    source_tab, target_tab = window.active_tab, window.tabs[0]
    source, target = source_tab.draft, target_tab.draft
    dialog = _dialog(window, source, target)
    # The ribbon is nested: tab › group › controls.
    tab_row, group_row = _key(source, "tabSrc"), _key(source, "grpReports")
    assert dialog.tree.parent(group_row) == tab_row
    assert dialog.tree.parent(_key(source, "btnReport")) == group_row
    assert "Nothing ticked yet" in _shown(dialog)
    assert str(dialog.import_btn.cget("state")) == "disabled"

    dialog.check(_key(source, "btnReport"))
    dialog.check(_key(source, "btnOther"))
    dialog.check("m:RibbonCode.AfterReport")
    # Loose controls share one new group by default.
    assert len(set(dialog.plan.places.values())) == 1 and len(dialog.plan.places) == 2
    text = _shown(dialog)
    assert text.startswith("New in Ribbon.xlam") and "Module RibbonCode (" in text and "→" not in text
    text = _shown(dialog, details=True)
    assert "RunReport → RunReport_Ribbon" in text and "Unrelated → Unrelated_Ribbon" in text
    dialog.confirm()
    plan = dialog.result
    assert plan is not None and plan.ok
    assert window.apply_export(target_tab, plan)
    assert window.active_tab is target_tab  # the copy is shown where it landed
    ribbon = target_tab.draft.xml_part_by_path(PART).text
    assert 'onAction="RunReport_Ribbon"' in ribbon and 'onAction="Unrelated_Ribbon"' in ribbon
    assert "Public Sub AfterReport_Ribbon()" in target_tab.draft.find_current("RibbonCode").body
    assert source.find_current("RibbonCode").body.count("RunReport_Ribbon") == 0  # source untouched
    # One undo step in the target.
    window.undo()
    assert target_tab.draft.find_current("RibbonCode") is None
    assert 'RunReport_Ribbon' not in target_tab.draft.xml_part_by_path(PART).text


def test_ticking_a_tab_includes_what_is_in_it(window):
    source, target = window.active_tab.draft, window.tabs[0].draft
    dialog = _dialog(window, source, target, preselect=[_key(source, "btnReport")])
    dialog.check(_key(source, "tabSrc"))
    assert dialog.tree.item(_key(source, "btnReport"), "text").startswith(INCLUDED)
    assert dialog.tree.item(_key(source, "tabSrc"), "text").startswith(CHECKED)
    items = dialog.items()
    assert [i.control.control_id for i in items] == ["tabSrc"]
    assert dialog.target_box.get() == "New tab on the ribbon" == dialog.plan.places[_key(source, "tabSrc")]
    assert dialog.plan is not None and dialog.plan.ok, dialog.plan.describe()
    dialog.win.destroy()


def test_no_ribbon_in_target_gets_a_new_tab(window, tmp_path: Path):
    plain = DocumentService().open(build_xlam(tmp_path / "plain" / "Plain.xlam"))
    source = window.active_tab.draft
    dialog = _dialog(window, source, plain, preselect=[_key(source, "btnReport")])
    preview = _shown(dialog)
    assert "A new group on a new tab of this add-in (on a new ribbon)" in preview
    assert "A ribbon for this add-in" in preview
    assert dialog.plan is not None and dialog.plan.ok
    ribbon = dialog.plan.draft.xml_part_by_path(PART).text
    assert '<tab id="tabPlain" label="Plain">' in ribbon and 'onAction="RunReport_Ribbon"' in ribbon
    assert rs.new_issues(dialog.plan.draft) == []
    dialog.check(_key(source, "btnReport"), False)
    dialog.check("m:RibbonCode.AfterReport")
    assert dialog.plan is not None and dialog.plan.ok
    dialog.win.destroy()


def test_export_to_a_tab_from_the_outline_and_designer(window, monkeypatch):
    source_tab, target_tab = window.active_tab, window.tabs[0]
    asked: list[tuple] = []

    def fake_ask(source, target, *, preselect=(), title="", everything=False):
        asked.append((source, target, list(preselect), title))
        items = [ps.ExportItem.of_macro("RibbonCode", "AfterReport")]
        return ps.plan_export(source, target, items, suffix="_R", check_references=False)

    monkeypatch.setattr(window, "ask_export", fake_ask)
    monkeypatch.setattr(mw, "choose", lambda *_a, **_k: 0)  # the first other tab: Ribbon.xlam
    module = source_tab.draft.find_current("RibbonCode")
    body = module.body
    window._open_module_at(module.id, body[: body.index("Public Sub AfterReport")].count("\n") + 2)
    assert window.export_current_macro()
    source, target, preselect, title = asked[-1]
    assert source is source_tab.draft and target is target_tab.draft
    assert preselect == ["m:RibbonCode.AfterReport"] and title == "Copy to Ribbon.xlam"
    assert window.active_tab is target_tab
    assert "AfterReport_R" in target_tab.draft.find_current("RibbonCode").body

    # From the Ribbon view of the source: its selection is what is offered.
    window.select_tab(source_tab.key)
    window._show_view(1)
    element = next(e for e in window.ribbon_designer.elements if e.attr("id") == "btnReport")
    window.ribbon_designer.select_start(element.start)
    window.export_ribbon_selection(target_tab.key)
    assert asked[-1][2] == [f"c:{PART}@{element.start}"]


def test_drop_on_a_tab_copies_there(window, monkeypatch):
    source_tab, target_tab = window.active_tab, window.tabs[0]
    seen = []
    monkeypatch.setattr(window, "export_to", lambda key, preselect=(): seen.append((key, preselect)) or True)
    monkeypatch.setattr(window.tab_strip, "tab_at", lambda _x, _y: target_tab.key)
    assert window.drag_over_tabs(10, 10)
    assert window.tab_strip.chips[target_tab.key].drop
    assert window.drop_on_tab(10, 10, ["m:RibbonCode.AfterReport"])
    assert seen == [(target_tab.key, ["m:RibbonCode.AfterReport"])]
    assert not window.tab_strip.chips[target_tab.key].drop
    # Over its own tab nothing happens.
    monkeypatch.setattr(window.tab_strip, "tab_at", lambda _x, _y: source_tab.key)
    assert not window.drag_over_tabs(10, 10)
    assert not window.drop_on_tab(10, 10, ["m:RibbonCode.AfterReport"])


def test_import_from_an_open_tab_then_save(window, monkeypatch):
    source_tab, target_tab = window.active_tab, window.tabs[0]
    window.select_tab(target_tab.key)
    monkeypatch.setattr(mw, "choose", lambda *_a, **_k: 0)  # Source.xlam, the other open tab

    def fake_ask(source, target, *, preselect=(), title="", everything=False):
        assert source is source_tab.draft and title == "Copy into Ribbon.xlam"
        items = [ps.ExportItem.of_module("Counter"), ps.ExportItem.of_module("Helpers")]
        return ps.plan_export(source, target, items, suffix="_R", check_references=False)

    monkeypatch.setattr(window, "ask_export", fake_ask)
    assert window.import_from()
    draft = target_tab.draft
    assert draft.find_current("Counter") is not None and draft.find_current("Helpers") is not None
    assert "Copied 2 new module(s)" in window.status.cget("text")
    assert rs.new_issues(draft) == []
    assert make_service().save_addin(draft).kind == "success"
    reopened = DocumentService().open(draft.baseline.path)
    assert reopened.find_current("Counter") is not None


def _real_dialog(window, dialogs):
    """ask_export without the modal wait: the real dialog, confirmed as it opens."""

    def ask(source, target, *, preselect=(), title="", everything=False):
        dialog = ExportDialog(
            window.root,
            source=source,
            target_name=target.baseline.path.name,
            targets_for=lambda c: ps.port_targets(target, c),
            plan=lambda items, suffix, label: ps.plan_export(
                source, target, items, suffix=suffix, group_label=label, check_references=False
            ),
            suffix="_Ribbon",
            preselect=preselect,
            everything=everything,
        )
        dialogs.append(dialog)
        dialog.confirm()
        return dialog.result

    return ask


def _menu_entries(menu) -> dict[str, int]:
    return {
        str(menu.entrycget(i, "label")): i
        for i in range((menu.index("end") or 0) + 1)
        if menu.type(i) == "command"
    }


def test_right_click_a_ribbon_button_exports_its_macro(window, monkeypatch):
    source_tab, target_tab = window.active_tab, window.tabs[0]
    dialogs: list[ExportDialog] = []
    monkeypatch.setattr(window, "ask_export", _real_dialog(window, dialogs))
    monkeypatch.setattr(mw, "choose", lambda *_a, **_k: 0)  # the other open tab: Ribbon.xlam
    window._show_view(1)
    designer = window.ribbon_designer
    element = next(e for e in designer.elements if e.attr("id") == "btnReport")
    menu = designer.prepare_context_menu(f"e{element.index}")
    entries = _menu_entries(menu)
    assert menu.entrycget(entries["Export Macro to Another Add-in…"], "state") == "normal"
    assert menu.entrycget(entries["Export Everything to Another Add-in…"], "state") == "normal"
    menu.invoke(entries["Export Macro to Another Add-in…"])

    dialog = dialogs[-1]
    assert dialog.checked == [_key(source_tab.draft, "btnReport")]
    assert window.active_tab is target_tab
    target = target_tab.draft
    assert "Public Sub RunReport_Ribbon(control As IRibbonControl)" in target.find_current("RibbonCode").body
    assert 'onAction="RunReport_Ribbon"' in target.xml_part_by_path(PART).text
    assert rs.new_issues(target) == []
    window.undo()  # one undo step takes it all back
    assert target.find_current("RibbonCode") is None


def test_export_everything_from_the_ribbon_view_then_save(window, monkeypatch):
    source_tab, target_tab = window.active_tab, window.tabs[0]
    dialogs: list[ExportDialog] = []
    monkeypatch.setattr(window, "ask_export", _real_dialog(window, dialogs))
    monkeypatch.setattr(mw, "choose", lambda *_a, **_k: 0)
    window._show_view(1)
    menu = window.ribbon_designer.prepare_context_menu("")
    menu.invoke(_menu_entries(menu)["Export Everything to Another Add-in…"])

    dialog = dialogs[-1]
    source = source_tab.draft
    # Everything is ticked: the tab (its controls come with it), every module and form.
    assert _key(source, "tabSrc") in dialog.checked
    assert {"mod:RibbonCode", "mod:Helpers", "mod:Counter"} <= set(dialog.checked)
    assert _key(source, "btnReport") not in dialog.checked  # inside the tab: comes with it
    target = target_tab.draft
    ribbon = target.xml_part_by_path(PART).text
    assert '<tab id="tabSrc" label="Source (Ribbon)">' in ribbon
    assert "Public Function Utility_Ribbon() As Long" in target.find_current("Helpers").body
    assert make_service().save_addin(target).kind == "success"
    reopened = DocumentService().open(target.baseline.path)
    assert rs.new_issues(reopened) == []
    assert reopened.find_current("Counter") is not None


def test_select_everything_and_startup_row(window, tmp_path: Path):
    source = window.active_tab.draft
    target = window.tabs[0].draft
    dialog = _dialog(window, source, target)
    assert not dialog.tree.exists("s:startup")  # the source has no startup code
    dialog.select_everything()
    assert dialog.plan is not None and dialog.plan.ok, dialog.plan.describe() if dialog.plan else ""
    assert dialog.tree.item(_key(source, "tabSrc"), "text").startswith(CHECKED)
    assert dialog.tree.item(_key(source, "btnReport"), "text").startswith(INCLUDED)
    dialog.win.destroy()


def test_menu_entry_of_a_drop_down_exports_it(window, monkeypatch):
    seen: list[list[str]] = []
    monkeypatch.setattr(window, "export_to", lambda key=None, preselect=(), **_k: seen.append(list(preselect)) or True)
    window._show_view(1)
    designer = window.ribbon_designer
    item = next(e for e in designer.elements if e.attr("id") == "btnMenuItem")
    assert designer.export_control(item)
    assert seen == [[f"c:{PART}@{item.start}"]]
    entries = _menu_entries(designer.dropdown.context_menu)
    assert "Export Macro to Another Add-in…" in entries


def test_startup_row_copies_workbook_events(window, tmp_path: Path):
    from pyopenvba import ExcelFile

    path = tmp_path / "src2" / "Events.xlam"
    path.parent.mkdir(parents=True)
    with ExcelFile.create_new(path) as host:
        host.set_module("ThisWorkbook", 'Private Sub Workbook_Open()\r\n    MsgBox "hello"\r\nEnd Sub\r\n')
        host.save()
    source = DocumentService().open(path)
    target = window.tabs[0].draft
    dialog = _dialog(window, source, target)
    assert dialog.tree.exists("s:startup")
    assert "ThisWorkbook (Workbook_Open)" in dialog.tree.item("s:startup", "text")
    dialog.select_everything()
    assert "s:startup" in dialog.checked
    assert dialog.plan is not None and dialog.plan.ok, dialog.plan.describe() if dialog.plan else ""
    book = dialog.plan.draft.find_current("ThisWorkbook").body
    assert "EventsBook.Workbook_Open" in book
    dialog.win.destroy()


def test_worksheet_rows_in_the_copy_dialog(window, tmp_path: Path):
    source = DocumentService().open(build_sheet_source(tmp_path / "src3" / "Book.xlam"))
    target = window.tabs[0].draft
    dialog = _dialog(window, source, target)
    assert dialog.tree.exists("sec:sheets")
    rows = [dialog.tree.item(k, "text").removeprefix(UNCHECKED).strip() for k in ("w:Data", "w:Rates", "w:Spare")]
    assert rows == ["Data", "Rates", "Spare   (empty)"]
    assert "Print_Area, TaxRate, Unused" in dialog.tree.item("n:names", "text")
    assert "mod:Sheet2" not in dialog.checked and not dialog.tree.exists("mod:Sheet2")  # goes with its sheet
    dialog.select_everything()
    assert {"w:Data", "w:Rates", "n:names", "mod:Pricing"} <= set(dialog.checked)
    assert "w:Spare" not in dialog.checked
    plan = dialog.plan
    assert plan is not None and plan.ok, plan.describe() if plan else ""
    assert any(line.startswith("Worksheet Data") for line in plan.summary)
    assert any(line.startswith("Worksheet Rates") for line in plan.summary)
    assert not any("Spare" in line for line in plan.summary)
    dialog.win.destroy()


def test_copied_sheet_module_goes_with_its_sheet(window, tmp_path: Path, monkeypatch):
    source = DocumentService().open(build_sheet_source(tmp_path / "src3" / "Book.xlam"))
    target_tab = window.tabs[0]
    window.select_tab(target_tab.key)
    draft = target_tab.draft
    before = {m.id for m in draft.modules}
    plan = ps.plan_export(source, draft, [ps.ExportItem.of_sheet("Rates")], suffix="_R", check_references=False)
    assert plan.ok, plan.describe()
    assert window.apply_port_plan(plan)
    assert "1 worksheet(s)" in window.status.cget("text")
    sheet_module = next(m for m in draft.modules if m.id not in before)
    assert sheet_module.project_item_kind == "document" and "Worksheet_Activate" in sheet_module.body
    assert window.tree.item(sheet_module.id, "values")[0] == "A"  # new; rename/delete refused below

    warnings: list[str] = []
    monkeypatch.setattr(mw.messagebox, "showwarning", lambda _t, msg, **_k: warnings.append(msg))
    monkeypatch.setattr(window, "_prompt_name", lambda *_a, **_k: pytest.fail("no rename prompt"))
    window.tree.selection_set(sheet_module.id)
    name = sheet_module.current_name
    window.rename_module()
    window.delete_module()
    assert warnings == [mw.NEW_SHEET_MODULE_MESSAGE] * 2
    assert draft.module_by_id(sheet_module.id) is not None and sheet_module.current_name == name

    window.undo()  # one undo step takes the sheet and its module back
    assert draft.module_by_id(sheet_module.id) is None
    assert not draft.is_dirty()
    window.redo()
    assert make_service().save_addin(draft).kind == "success"
    reopened = DocumentService().open(draft.baseline.path)
    module = reopened.find_current(name)
    assert module is not None and not module.can_delete and not module.can_rename


# -- copying again, what comes along, and any screen --------------------------------------------


def _again(window, tmp_path: Path):
    """The target with btnReport copied, and a source whose macro has changed since."""
    source, target = window.active_tab.draft, window.tabs[0].draft
    ps.apply_port(target, _dialog(window, source, target, [_key(source, "btnReport")]).plan)
    module = source.find_current("RibbonCode")
    return source, target, module


def test_copying_again_offers_an_update(window, tmp_path: Path):
    source, target, module = _again(window, tmp_path)
    key = _key(source, "btnReport")
    dialog = _dialog(window, source, target, [key])
    assert dialog.count_label.cget("text") == "Already up to date: nothing to copy."
    assert str(dialog.import_btn.cget("state")) == "disabled"
    assert dialog.tree.set(key, "state") == "up to date" and not dialog.earlier_bar.winfo_manager()
    dialog.win.destroy()

    module.body = module.body.replace("Public Sub RunReport(control As IRibbonControl)",
                                      "Public Sub RunReport(control As IRibbonControl)\n    Debug.Print 2")
    dialog = _dialog(window, source, target, [key])
    assert dialog.import_btn.cget("text") == "Update" and dialog.tree.set(key, "state") == "changed"
    assert dialog.target_box.get().startswith("Where it is now: ")
    assert _shown(dialog).startswith("Updated in Ribbon.xlam")
    dialog.confirm()
    assert window.apply_export(window.tabs[0], dialog.result)
    assert target.xml_part_by_path(PART).text.count('onAction="RunReport_Ribbon"') == 1
    assert "Debug.Print 2" in target.find_current("RibbonCode").body
    assert window.status.cget("text").startswith("Updated 1 thing")
    window.undo()  # one step
    assert "Debug.Print 2" not in target.find_current("RibbonCode").body
    assert target.find_current("RibbonCode") is not None


def test_one_button_updates_all_that_was_copied_before(window, tmp_path: Path):
    source, target, module = _again(window, tmp_path)
    module.body = module.body.replace("Public Sub RunReport(control As IRibbonControl)",
                                      "Public Sub RunReport(control As IRibbonControl)\n    Debug.Print 2")
    dialog = _dialog(window, source, target)
    label = next(c.label for c in ps.portable_controls(source) if c.control_id == "btnReport")
    assert dialog.earlier_bar.winfo_manager() and label in dialog.earlier_label.cget("text")
    assert not dialog.checked and str(dialog.import_btn.cget("state")) == "disabled"
    dialog.update_btn.invoke()
    assert not dialog.win.winfo_exists() and window.apply_export(window.tabs[0], dialog.result)
    assert "Debug.Print 2" in target.find_current("RibbonCode").body
    assert ps.earlier_copies(source, target, suffix="_Ribbon")
    again = _dialog(window, source, target)
    assert not again.earlier_bar.winfo_manager() and "up to date" in again.hint.cget("text")
    again.win.destroy()


def test_a_second_copy_and_another_place_on_request(window, tmp_path: Path):
    source, target, _module = _again(window, tmp_path)
    key = _key(source, "btnReport")
    dialog = _dialog(window, source, target, [key])
    dialog.again_var.set(True)
    dialog.refresh()
    assert dialog.import_btn.cget("text") == "Copy" and dialog.plan.outcomes == {key: ps.NEW}
    assert not dialog.target_box.get().startswith("Where it is now")
    dialog.again_var.set(False)
    dialog.refresh()
    assert not dialog.busy and str(dialog.import_btn.cget("state")) == "disabled"
    # Another place in the list moves the copy; the first entry puts it back.
    values = dialog.target_box.cget("values")
    now = values[0].removeprefix("Where it is now: ").split(" › ")
    other = next(n for n, v in enumerate(values) if n and not v.startswith("New") and now[-2] not in v)
    dialog.target_box.current(other)
    dialog._place_changed()
    assert dialog.where[key] == other - 1 and dialog.import_btn.cget("text") == "Update", (now, values, _shown(dialog))
    assert dialog.target_box.cget("values")[0].startswith("Where it is now")
    dialog.target_box.current(0)
    dialog._place_changed()
    assert dialog.where[key] == ed.AUTO and str(dialog.import_btn.cget("state")) == "disabled"
    dialog.win.destroy()


def test_worksheets_that_come_along_can_be_unticked(window, tmp_path: Path):
    source = DocumentService().open(build_template_source(tmp_path / "src4" / "Source.xlam"))
    dialog = _dialog(window, source, window.tabs[0].draft, [_key(source, "btnApply")])
    assert dialog.tree.item("w:TPL_A", "text").startswith(INCLUDED)
    assert dialog.tree.set("w:TPL_A", "state") == "comes along" and not dialog.tree.set("w:Unrelated", "state")
    text = _shown(dialog)
    assert "Worksheets TPL_INDEX, TPL_A" in text and "Untick a worksheet" in text
    dialog.toggle("w:TPL_A")
    assert set(dialog.plan.sheets) == {"TPL_INDEX"} and dialog.tree.set("w:TPL_A", "state") == "left out"
    dialog.toggle("w:TPL_A")
    assert set(dialog.plan.sheets) == {"TPL_INDEX", "TPL_A"}
    dialog.win.destroy()


def test_find_shows_the_matching_rows_with_their_place(window):
    source = window.active_tab.draft
    dialog = _dialog(window, source, window.tabs[0].draft)
    label = next(c.label for c in ps.portable_controls(source) if c.control_id == "btnReport")

    def visible(parent: str = "") -> list[str]:
        return [i for child in dialog.tree.get_children(parent) for i in (child, *visible(child))]

    everything = visible()
    dialog.find_var.set(label.upper())
    rows = visible()
    assert _key(source, "btnReport") in rows and _key(source, "tabSrc") in rows
    assert _key(source, "btnOther") not in rows and len(rows) < len(everything)
    dialog.check(_key(source, "btnReport"))  # ticking works on the short list
    dialog.find_var.set("no such thing")
    assert visible() == []
    dialog._escape()  # empties the box first
    assert visible() == everything and dialog.win.winfo_exists()
    assert dialog.checked == [_key(source, "btnReport")]
    dialog._escape()
    assert not dialog.win.winfo_exists()


def test_plans_are_worked_out_beside_the_window(window):
    """With ``hold`` the plan comes from a thread; ticking on meanwhile gives the last state's plan."""
    held: list[int] = []
    source, target = window.active_tab.draft, window.tabs[0].draft
    dialog = _dialog(window, source, target, hold=(lambda: held.append(1), lambda: held.append(-1)))
    dialog.check(_key(source, "btnReport"))
    assert dialog.busy and str(dialog.import_btn.cget("state")) == "disabled"
    dialog.confirm()  # too early: nothing happens
    assert dialog.result is None and dialog.win.winfo_exists()
    dialog.check(_key(source, "btnOther"))
    deadline = time.monotonic() + 20
    while dialog.busy and time.monotonic() < deadline:
        window.root.update()
        time.sleep(0.005)
    assert not dialog.busy and sum(held) == 0 and held
    assert set(dialog.plan.outcomes) == {_key(source, "btnReport"), _key(source, "btnOther")}
    dialog.check(_key(source, "btnOther"), False)
    dialog.win.destroy()  # closed while a plan is worked out: it is let go
    while sum(held) and time.monotonic() < deadline:
        window.root.update()
        time.sleep(0.005)
    assert sum(held) == 0


@pytest.mark.parametrize(
    "width, height, scale",
    [(1366, 768, 1.0), (1366, 768, 1.25), (1366, 768, 1.5), (1024, 600, 1.0), (1280, 720, 1.5), (1920, 1080, 1.5),
     (3840, 2160, 2.0), (800, 600, 1.0)],
)
def test_the_dialog_fits_every_screen(window, monkeypatch, width: int, height: int, scale: float):
    """Nothing it always shows may need more room than the window gets, options open or not."""
    root = window.root
    before = root.tk.call("tk", "scaling")
    monkeypatch.setattr(theme, "_scale", scale)
    monkeypatch.setattr(theme, "work_area", lambda _w: (0, 0, width, height - round(40 * scale)))
    try:
        root.tk.call("tk", "scaling", scale * 96 / 72)
        source = window.active_tab.draft
        dialog = _dialog(window, source, window.tabs[0].draft, [_key(source, "btnReport")])
        wide, high = dialog.win._vbaae_size
        assert wide <= width and high + round(32 * scale) <= height - round(40 * scale)
        assert all(a <= b for a, b in zip(dialog.win.wm_minsize(), (wide, high)))
        dialog.options_var.set(True)
        dialog._show_options()
        dialog.earlier_bar.pack(fill="x", side="top", before=dialog.panes)
        dialog.win.update_idletasks()
        assert dialog.win.winfo_reqwidth() <= wide and dialog.win.winfo_reqheight() <= high
        dialog.win.destroy()
    finally:
        root.tk.call("tk", "scaling", before)


# -- from the copy to the saved file, as the program runs it ------------------------------------


@pytest.mark.real_stager
def test_save_button_works_after_a_copy_that_brings_references(window, tmp_path: Path, monkeypatch):
    """The save's head start failed on added references, and Save did nothing at all."""
    guids = {"Scripting": "{420B2830-E718-11CF-893D-00A0C9054228}", "VBScript_RegExp_55": "{3F4DACA7-160D-11D2-A8E9-00104B365C9F}"}
    with ExcelFile.create_new(tmp_path / "Words.xlam") as host:
        host.vba_project().add_module("WordTools", "Public Sub Count()\r\n    Dim d As New Scripting.Dictionary\r\nEnd Sub\r\n")
        for name, guid in guids.items():
            host.add_reference(name, guid, 1, 0, path=f"C:\\{name}.dll", description=name)
        host.save()
    source = DocumentService().open(tmp_path / "Words.xlam")
    tab = window.tabs[0]
    plan = ps.plan_export(source, tab.draft, [ps.ExportItem.of_module("WordTools")], suffix="_T")
    assert len(plan.draft.added_references) == 2 and window.apply_export(tab, plan)
    assert window.status.cget("text").startswith("Copied")  # nothing after the edit was skipped
    reviews = []
    monkeypatch.setattr(mw, "ask_review", lambda parent, view, **k: reviews.append(view) or mw.SAVE)
    assert str(window.save_btn.cget("state")) == "normal"
    window.save_btn.invoke()
    window.root.update()
    assert len(reviews) == 1 and window._last_result.kind == "success", window._last_result
    assert not window.draft.is_dirty()
    assert set(guids.values()) <= {r.guid.upper() for r in PyOpenVBAAdapter().declared_references(tab.path) if r.guid}


def test_a_failing_head_start_does_not_stop_the_save(window, monkeypatch, _no_hidden_errors):
    def fail(*_a) -> None:
        raise AttributeError("broken")

    window._stager.stage = fail
    target = window.tabs[0]
    window.select_tab(target.key)
    module = target.draft.find_current("RibbonCode") or target.draft.modules[-1]
    module.body += "\n' changed\n"
    window._reload_editors_from_draft()
    monkeypatch.setattr(mw, "ask_review", lambda *a, **k: mw.SAVE)
    window.save_btn.invoke()
    assert window._last_result.kind == "success"
    assert _no_hidden_errors and all("broken" in e for e in _no_hidden_errors)
    _no_hidden_errors.clear()


def test_an_error_in_a_click_is_shown(window, monkeypatch, _no_hidden_errors):
    # The real handler, which conftest replaces for all other tests.
    monkeypatch.setattr(mw.MainWindow, "_on_callback_error", ON_CALLBACK_ERROR)
    shown: list[str] = []
    monkeypatch.setattr(mw.messagebox, "showerror", lambda _t, text, **k: shown.append(text))
    window.root.report_callback_exception = window._on_callback_error

    def fail() -> None:
        raise ValueError("no good")

    for _ in range(2):  # a timer that keeps failing says so once
        window.root.after_idle(fail)
        window.root.update()
    assert len(shown) == 1 and "ValueError: no good" in shown[0] and "still in the editor" in shown[0]

