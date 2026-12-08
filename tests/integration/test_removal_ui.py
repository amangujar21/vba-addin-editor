"""GUI: Ribbon → Delete Control with Its Code… (removal dialog, one undo step)."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path

import pytest
from conftest import build_port_source
from helpers import make_service

from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.history_service import (
    snapshot_modules,
    snapshot_package,
    snapshot_xml,
)
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import removal_dialog as rmd

PART = "customUI/customUI14.xml"


@pytest.fixture()
def window(tmp_path: Path, monkeypatch):
    monkeypatch.setenv("VBAAE_SESSION_ROOT", str(tmp_path / "sessions"))
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    path = build_port_source(tmp_path / "work" / "Source.xlam")
    win = mw.MainWindow(root)
    win.load_path(path)
    root.update()
    try:
        yield win
    finally:
        root.destroy()


def _select(window, ident: str) -> None:
    window._show_view(1)
    window.root.update()
    d = window.ribbon_designer
    assert d.select_start(next(e for e in d.elements if e.attr("id") == ident).start)


def _real_dialog(window, dialogs, setup=lambda dialog: None):
    """ask_removal without the modal wait: the real dialog, set up, then confirmed."""

    def ask(plan):
        dialog = rmd.RemovalDialog(window.root, plan)
        dialogs.append(dialog)
        setup(dialog)
        dialog.confirm()
        return dialog.result

    return ask


def _state(window):
    d = window.draft
    return snapshot_modules(d), snapshot_xml(d), snapshot_package(d)


def test_delete_a_group_with_its_code_is_one_undo_step(window, monkeypatch, tmp_path):
    dialogs: list[rmd.RemovalDialog] = []
    monkeypatch.setattr(window, "ask_removal", _real_dialog(window, dialogs))
    _select(window, "grpReports")
    before = _state(window)
    menu = window.ribbon_designer.prepare_context_menu()
    entries = {str(menu.entrycget(i, "label")): i for i in range((menu.index("end") or 0) + 1) if menu.type(i) == "command"}
    assert menu.entrycget(entries["Delete with Its Code…"], "state") == "normal"
    menu.invoke(entries["Delete with Its Code…"])
    window.root.update()

    (dialog,) = dialogs
    assert dialog.result == {
        "helpers", "counter", "p:ribboncode.runreport", "p:ribboncode.afterreport", "p:ribboncode.unrelated"
    }
    assert "grpReports" not in window.draft.xml_part_by_path(PART).text
    assert window.draft.find_current("Helpers") is None and window.draft.find_current("Counter") is None
    assert "Sub RunReport" not in window.draft.find_current("RibbonCode").body
    status = window.status.cget("text")
    assert "with 2 module(s) (Helpers, Counter) and 3 procedure(s)" in status
    window.undo()
    assert _state(window) == before

    window.redo()
    assert make_service().save_addin(window.draft).kind == "success"
    reopened = DocumentService().open(window.draft.baseline.path)
    assert reopened.find_current("Helpers") is None and reopened.find_current("RibbonCode") is not None


def test_ticking_shared_code_asks_first(window, monkeypatch):
    answers = [False, True]
    asked: list[str] = []

    def ask(_title, message, **_k):
        asked.append(message)
        return answers.pop(0)

    monkeypatch.setattr(rmd.messagebox, "askyesno", ask)
    dialogs: list[rmd.RemovalDialog] = []

    def setup(dialog):
        assert dialog.ticked == set()  # RunReport is also the menu item's callback
        assert "⚠ used elsewhere" in dialog.tree.item("helpers", "text")
        dialog.select("helpers")
        assert any("In menu" in line for line, _tag in dialog.details())
        dialog.check("Helpers")
        assert "⚠ breaks other code" in dialog.tree.item("helpers", "text")
        dialog.confirm()  # "Delete it anyway?" No: the dialog stays
        assert dialog.result is None and dialog.win.winfo_exists()

    monkeypatch.setattr(window, "ask_removal", _real_dialog(window, dialogs, setup))
    _select(window, "btnReport")
    assert window.delete_ribbon_with_code()
    assert len(asked) == 2 and "In menu" in asked[0]
    assert window.draft.find_current("Helpers") is None
    assert window.draft.find_current("RibbonCode") is not None
    assert "btnReport" not in window.draft.xml_part_by_path(PART).text


def test_cancel_changes_nothing(window, monkeypatch):
    monkeypatch.setattr(window, "ask_removal", lambda plan: None)
    _select(window, "btnOther")
    before = _state(window)
    assert not window.delete_ribbon_with_code()
    assert _state(window) == before


def test_the_skeleton_cannot_go(window, monkeypatch):
    shown: list[str] = []
    monkeypatch.setattr(mw.messagebox, "showinfo", lambda _t, message, **_k: shown.append(message))
    monkeypatch.setattr(window, "ask_removal", lambda plan: pytest.fail("no dialog for the skeleton"))
    window._show_view(1)
    window.root.update()
    d = window.ribbon_designer
    tabs = next(e for e in d.elements if rs.local_name(e.name) == "tabs")
    assert not window.delete_ribbon_with_code([tabs])
    assert shown and "skeleton" in shown[0]


def test_header_menu_has_the_command(window):
    labels = {
        str(menu.entrycget(i, "label"))
        for menu in window._menus
        for i in range((menu.index("end") or 0) + 1)
        if menu.type(i) == "command"
    }
    assert {"Delete Control with Its Code…", "Delete with Its Code…"} <= labels


def test_dialog_lists_property_accessors_once(tmp_path: Path, monkeypatch):
    # Property Get and Let of one name, both only the deleted button's: one row, not two
    # rows with the same id (which Tk refuses, so the dialog never opened).
    from vba_addin_editor.services import removal_service as rm

    draft = DocumentService().open(build_port_source(tmp_path / "Source.xlam"))
    module = draft.find_current("RibbonCode")
    module.body = module.body.replace(
        "Sub Unrelated(control As IRibbonControl)\n",
        "Sub Unrelated(control As IRibbonControl)\n    Limit = Limit + 1\n",
    ) + "\nPublic Property Get Limit() As Long\nEnd Property\n\nPublic Property Let Limit(ByVal v As Long)\nEnd Property\n"
    text = draft.xml_part_by_path(PART).text
    start = next(e.start for e in rs.element_tree(text) if e.attr("id") == "btnOther")
    plan = rm.plan_removal(draft, PART, [start])
    assert "p:ribboncode.limit" in plan.default_ticks()
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    try:
        dialog = rmd.RemovalDialog(root, plan)
        assert dialog.tree.exists("p:ribboncode.limit")
        dialog.confirm()
        assert dialog.result == frozenset(plan.default_ticks())
    finally:
        root.destroy()
