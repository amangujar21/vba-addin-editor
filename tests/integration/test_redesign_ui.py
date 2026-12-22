"""GUI: view switch, breadcrumbs, change bars, command palette, review dialog, ribbon panel."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path

import pytest
from conftest import build_xlam_with_ribbon

from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import review_dialog as rd
from vba_addin_editor.ui.code_editor import changed_lines
from vba_addin_editor.ui.command_palette import (
    COMMAND,
    MODULE,
    PROCEDURE,
    PaletteItem,
    filter_items,
)

PART = "customUI/customUI14.xml"


@pytest.fixture()
def window(tmp_path: Path, monkeypatch):
    monkeypatch.setenv("VBAAE_SESSION_ROOT", str(tmp_path / "sessions"))
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    path = build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam")
    win = mw.MainWindow(root)
    win.load_path(path)
    root.update()
    try:
        yield win
    finally:
        root.destroy()


def test_changed_lines_marks_added_and_modified_lines():
    assert changed_lines("a\nb\nc", "a\nb\nc") == {}
    assert changed_lines("a\nb\nc", "a\nB\nc\nd") == {2: "mod", 4: "add"}
    assert changed_lines(None, "x\ny") == {1: "add", 2: "add"}


def test_palette_filters_by_section_and_prefix():
    noop = lambda: None
    items = [
        PaletteItem(COMMAND, "Save File", "File", "Ctrl+S", noop),
        PaletteItem(COMMAND, "Add Ribbon Menu", "Ribbon", "", noop),
        PaletteItem(MODULE, "ReportTools", "Modules", "", noop),
        PaletteItem(PROCEDURE, "ExportReport", "ReportTools · Sub", "", noop),
    ]
    assert [title for title, _ in filter_items(items, "")] == ["Commands"]
    sections = dict(filter_items(items, "report"))
    assert [i.label for i in sections["Modules"]] == ["ReportTools"]
    assert [i.label for i in sections["Procedures"]] == ["ExportReport"]
    assert "Commands" not in sections
    assert [t for t, _ in filter_items(items, "@")] == ["Procedures"]
    assert [i.label for _t, group in filter_items(items, ">ribbon") for i in group] == ["Add Ribbon Menu"]


def test_view_switch_names_the_views_and_moves_between_them(window):
    code, ribbon, _forms, xml = switches = [side.switch for side in window._view_sidebars()]
    assert [name for name, _tip in code.names] == ["Code", "Ribbon", "Forms", "XML"]
    assert [s.current for s in switches] == [0, 1, 2, 3]  # each page's own switch shows that page
    left, right = code._edges[1]
    assert code.index_at((left + right) // 2) == 1
    code.press(1)
    assert str(window.editor_notebook.select()) == str(window.ribbon_tab)
    ribbon.press(3)
    assert str(window.editor_notebook.select()) == str(window.xml_tab)
    xml.press(0)
    assert window.editor_notebook.index("current") == 0


def test_macro_button_shows_or_adds_the_macro_on_the_ribbon(window, monkeypatch):
    module = window.draft.find_current("Module1")
    window._open_module_at(module.id, 1)
    window.editor.set_text("Public Sub Hello()\nEnd Sub\n\nPublic Sub Plain()\nEnd Sub\n\nPrivate Sub Own()\nEnd Sub\n")
    window._refresh_outline()
    calls: list[str] = []
    monkeypatch.setattr(window, "show_buttons_for_macro", lambda: calls.append("show"))
    monkeypatch.setattr(window, "add_ribbon_button", lambda: calls.append("add"))
    for line, text in ((1, "Show on ribbon"), (4, "Add to ribbon")):
        window.editor.goto_position(line, 1)
        window._update_procedure_crumb()
        assert window.macro_btn.winfo_manager() == "pack" and window.macro_btn.cget("text") == text
        window.macro_btn.invoke()
    assert calls == ["show", "add"]
    window.editor.goto_position(7, 1)  # a private Sub cannot be a callback
    window._update_procedure_crumb()
    assert not window.macro_btn.winfo_manager()


def test_module_menu_offers_only_what_the_module_allows(window):
    module = window.draft.find_current("Module1")
    locked = next(m for m in window.draft.modules if not (m.can_delete or m.can_rename))
    for mod, state in ((module, "normal"), (locked, "disabled")):
        menu = window.prepare_module_menu(mod.id)
        assert window.tree.selection() == (mod.id,)
        assert [str(menu.entrycget(label, "state")) for label in ("Rename…", "Delete")] == [state, state]


def test_save_can_skip_the_review_when_a_backup_is_kept(window, monkeypatch):
    asked: list[object] = []
    monkeypatch.setattr(mw, "ask_review", lambda *a, **k: asked.append(a) or rd.CANCEL)
    window.review_var.set(False)
    window._on_review_toggled()
    window._open_module_at(window.draft.find_current("Module1").id, 1)
    window.settings.auto_backup = False
    window.editor.text.insert("end", "\n' one\n")
    window.save()
    assert len(asked) == 1 and window.draft.is_dirty()  # no backup: the changes are shown
    window.settings.auto_backup = True
    window.save()
    assert len(asked) == 1 and not window.draft.is_dirty()


def test_breadcrumb_follows_module_and_procedure(window):
    module = next(m for m in window.draft.modules if m.pyopenvba_kind == "standard")
    window._open_module_at(module.id, 1)
    assert window.crumb_module.cget("text") == module.current_name
    body = window.editor.get_text().split("\n")
    line = next(i for i, text in enumerate(body, 1) if text.lstrip().lower().startswith(("sub ", "public sub ")))
    window.editor.goto_position(line + 1, 1)
    window._update_procedure_crumb()
    name = mw._PROC_DECL.match(body[line - 1]).group(1)
    assert window.proc_button.cget("text").startswith(name)


def test_review_dialog_lists_changes_with_diff(window, monkeypatch):
    module = window.draft.find_current("Module1") or next(
        m for m in window.draft.modules if m.pyopenvba_kind == "standard"
    )
    window._open_module_at(module.id, 1)
    window.editor.text.insert("end", "\n' added line\n")
    window._flush_all_editors()
    seen: list[rd.ReviewView] = []
    monkeypatch.setattr(mw, "ask_review", lambda _p, view, **k: seen.append(view) or rd.CANCEL)
    window.save()
    assert window.draft.is_dirty()
    (view,) = seen
    (entry,) = view.entries
    assert entry.badge == "M" and entry.name == module.current_name and entry.added >= 1
    dialog = rd.ReviewDialog(window.root, view, backup_var=window.auto_backup_var)
    try:
        shown = dialog.diff.get("1.0", "end")
        assert "+ ' added line" in shown
        assert dialog.backup_check.cget("text") == "Keep a backup"
    finally:
        dialog.win.destroy()


def test_review_revert_discards_after_confirming(window, monkeypatch):
    module = next(m for m in window.draft.modules if m.pyopenvba_kind == "standard")
    window._open_module_at(module.id, 1)
    window.editor.text.insert("end", "\n' to be reverted\n")
    window._flush_all_editors()
    monkeypatch.setattr(mw, "ask_review", lambda *a, **k: rd.REVERT)
    monkeypatch.setattr(mw.messagebox, "askyesno", lambda *a, **k: True)
    window.save()
    assert not window.draft.is_dirty()
    assert window.session.draft is window.draft


def test_ribbon_designer_shows_outline_and_missing_callback(window):
    window._show_view(1)
    window.root.update()
    d = window.ribbon_designer

    def rows(parent=""):
        for iid in d.tree.get_children(parent):
            yield iid
            yield from rows(iid)

    labels = [d.tree.item(i, "text").split("  ", 1)[-1] for i in rows()]
    assert labels[:3] == ["Tools", "Main", "Say Hello"]
    missing = next(e for e in d.elements if e.attr("id") == "btnMissing")
    assert d.tree.item(f"e{missing.index}", "values") == ("⚠",)
    assert d.select_start(missing.start)
    assert d.inspector.macro.link.cget("text") == "Create Sub"
    assert "need" in d.health.cget("text")


def test_successful_save_shows_a_toast_not_a_dialog(window, monkeypatch):
    module = next(m for m in window.draft.modules if m.pyopenvba_kind == "standard")
    window._open_module_at(module.id, 1)
    window.editor.text.insert("end", "\n' saved\n")
    monkeypatch.setattr(mw, "ask_review", lambda *a, **k: rd.SAVE)
    infos: list[str] = []
    monkeypatch.setattr(mw.messagebox, "showinfo", lambda _t, msg, **k: infos.append(msg))
    window.save()
    assert not window.draft.is_dirty()
    assert infos == []
    assert window.toast.visible and window.toast.title.cget("text").startswith("Saved ")


def test_review_diff_numbers_lines_from_the_hunk(window):
    from vba_addin_editor.services.review_service import _diff

    diff = _diff("a\nb\nc\n", "a\nB\nc\nd\n", "M")
    added, removed = rd.diff_stats(diff)
    entry = rd.ReviewEntry("M", "M", "VBA", "", diff, added, removed)
    view = rd.ReviewView("x.xlam", "C:/x.xlam", ".xlam", (entry,), "")
    dialog = rd.ReviewDialog(window.root, view)
    try:
        lines = dialog.diff.get("1.0", "end").splitlines()
        assert lines[:4] == ["  Line 1", "     1    a", "     2  − b", "     2  + B"]
        assert (added, removed) == (2, 1)
    finally:
        dialog.win.destroy()


def test_a_long_module_list_shows_its_scroll_bar(window):
    body = window.tree.master
    window.tree.tk.call(window.tree.cget("yscrollcommand"), "0.0", "0.5")
    # Bottom to top: the bar must not lie under the frame that keeps its room.
    stacked = [w for w in body.winfo_children() if w.winfo_manager()]
    assert stacked[-1].winfo_class() == "TScrollbar"
    window.tree.tk.call(window.tree.cget("yscrollcommand"), "0.0", "1.0")
    assert not any(w.winfo_class() == "TScrollbar" for w in body.winfo_children() if w.winfo_manager())
