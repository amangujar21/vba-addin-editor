"""GUI: scroll bars that size and drag their thumb; Expand All and Collapse All in every view's list."""

from __future__ import annotations

import shutil
import tkinter as tk
from pathlib import Path
from tkinter import ttk

import pytest
from conftest import build_xlam_with_form, build_xlam_with_ribbon

from vba_addin_editor.ui import main_window as mw


@pytest.fixture()
def window(tmp_path: Path, monkeypatch):
    monkeypatch.setenv("VBAAE_SESSION_ROOT", str(tmp_path / "sessions"))
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    win = mw.MainWindow(root)
    win.load_path(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam"))
    root.update()
    try:
        yield win
    finally:
        root.destroy()


def _parents(tree, parent: str = "") -> list[str]:
    """Every row that has rows under it."""
    found = []
    for iid in tree.get_children(parent):
        if tree.get_children(iid):
            found += [iid, *_parents(tree, iid)]
    return found


def _open(tree) -> list[str]:
    return [iid for iid in _parents(tree) if tree.item(iid, "open")]


@pytest.mark.parametrize("style", ["", "Editor."])
@pytest.mark.parametrize("orient", ["vertical", "horizontal"])
def test_the_thumb_shows_how_much_is_in_view_and_where(window, orient, style):
    moved = []
    window.root.geometry("500x500-4000-4000")  # a hidden window does not lay its scroll bars out
    window.root.deiconify()
    bar = ttk.Scrollbar(
        window.root, orient=orient, style=f"{style}{orient.title()}.TScrollbar", command=lambda *a: moved.append(a)
    )
    upright = orient == "vertical"
    bar.place(x=0, y=0, width=12 if upright else 400, height=400 if upright else 12)
    window.root.update()

    def thumb() -> tuple[int, int]:
        window.root.update()  # sized when idle
        inside = [i for i in range(400) if "thumb" in str(bar.identify(*((6, i) if upright else (i, 6))))]
        return (inside[0], inside[-1] + 1) if inside else (0, 0)

    bar.set(0.25, 0.75)
    start, end = thumb()
    assert abs(start - 100) <= 8 and abs(end - 300) <= 8
    at = lambda i: {"x": 6, "y": i} if upright else {"x": i, "y": 6}
    bar.event_generate("<ButtonPress-1>", **at(200))
    bar.event_generate("<B1-Motion>", **at(240))
    bar.event_generate("<ButtonRelease-1>", **at(240))
    assert moved and moved[-1][0] == "moveto" and abs(float(moved[-1][1]) - 0.35) < 0.03
    bar.set(0.5, 0.501)  # a very long list: still something to take hold of
    start, end = thumb()
    assert end - start >= 20


@pytest.mark.parametrize("view", [0, 1, 3])
def test_collapse_and_expand_all(window, view):
    window._show_view(view)
    side = window._view_sidebars()[view]
    everything = _parents(side.tree)
    assert everything and _open(side.tree) == everything
    window.fold_view(False)
    assert _open(side.tree) == []
    window._refresh_tree()
    window._refresh_xml_tree()
    window.ribbon_designer.refresh()
    assert _open(side.tree) == []  # an edit fills the lists again: they stay closed
    window.fold_view(True)
    assert _open(side.tree) == everything


def test_collapse_and_expand_all_forms(window, tmp_path):
    window.load_path(build_xlam_with_form(tmp_path / "work" / "Form.xlam"))
    window._show_view(2)
    tree = window.forms_tree
    everything = _parents(tree)
    assert everything
    window.fold_view(False)
    window.form_designer.refresh()
    assert _open(tree) == []
    window.fold_view(True)
    assert _open(tree) == everything


def test_each_view_has_the_two_buttons(window):
    for side in window._view_sidebars():
        found = [w for w in side.head.winfo_children() if w.winfo_class() == "TButton"]
        buttons = [w for w in found if "vbaae.list." in str(w.cget("image"))]
        collapse, expand = buttons
        collapse.invoke()
        assert _open(side.tree) == []
        expand.invoke()
        assert _open(side.tree) == _parents(side.tree)


def test_going_to_a_module_or_control_opens_what_hides_it(window):
    module = window.draft.modules[-1]
    window.fold_view(False)
    window._open_module_at(module.id, 1)
    window._refresh_tree()
    assert window.tree.item(window.tree.parent(module.id), "open")

    window._show_view(1)
    d = window.ribbon_designer
    window.fold_view(False)
    element = next(e for e in d.elements if e.attr("onAction"))
    assert d.select_start(element.start)
    d.refresh()
    parent = d.tree.parent(f"e{element.index}")
    assert parent and d.tree.item(parent, "open")


def test_what_is_picked_under_a_filter_stays_in_sight(window):
    window._show_view(1)
    d = window.ribbon_designer
    window.fold_view(False)
    element = next(e for e in d.elements if e.attr("onAction"))
    d.filter_var.set(element.attr("id"))
    assert _open(d.tree)  # a filter shows its matches
    d.tree.selection_set(f"e{element.index}")
    d._on_select()
    d.filter_var.set("")
    assert d.tree.item(d.tree.parent(f"e{element.index}"), "open")


def test_each_file_keeps_its_own_closed_rows(window, tmp_path):
    first = window.active_tab
    window._show_view(1)
    window.fold_view(False)
    window._show_view(0)
    window.fold_view(False)
    other = tmp_path / "work" / "Other.xlam"
    shutil.copy(first.path, other)
    window.load_path(other)
    assert _open(window.tree) == _parents(window.tree)
    window.select_tab(first.key)
    assert _open(window.tree) == []
    window._show_view(1)
    assert _open(window.ribbon_designer.tree) == []
