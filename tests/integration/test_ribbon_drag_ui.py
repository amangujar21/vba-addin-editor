"""GUI: moving ribbon controls by dragging them in the drawing, its drop-downs and the list."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from types import SimpleNamespace

import pytest
from conftest import build_xlam_with_ribbon

from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import ribbon_designer as rd
from vba_addin_editor.ui import ribbon_drag
from vba_addin_editor.ui.theme import px

PART = "customUI/customUI14.xml"
RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabA" label="Alpha">
        <group id="grpOne" label="One">
          <button id="big" label="Big" size="large" onAction="Hello" />
          <button id="s1" label="Small one" onAction="Hello" />
          <button id="s2" label="Small two" onAction="Hello" />
          <menu id="mnu" label="More things">
            <button id="m1" label="First" onAction="Hello" />
            <button id="m2" label="Second" onAction="Hello" />
            <menu id="sub" label="Deeper">
              <button id="d1" label="Inside" onAction="Hello" />
            </menu>
          </menu>
        </group>
        <group id="grpTwo" label="Two">
          <button id="t1" label="Other" onAction="Hello" />
          <splitButton id="split">
            <button id="splitBtn" label="Split" onAction="Hello" />
            <menu id="splitMnu"><button id="sm1" label="In split" onAction="Hello" /></menu>
          </splitButton>
        </group>
        <group idMso="GroupFont" />
      </tab>
      <tab id="tabB" label="Beta">
        <group id="grpThree" label="Three"><button id="b1" label="Far" onAction="Hello" /></group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""


@pytest.fixture()
def d(tmp_path: Path, monkeypatch):
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    window = mw.MainWindow(root)
    window.load_path(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam", RIBBON))
    window._show_view(1)
    root.update()
    monkeypatch.setattr(ribbon_drag, "REST_MS", 0)  # resting on a menu opens it at the second look
    try:
        yield window.ribbon_designer
    finally:
        root.destroy()


def _el(d: rd.RibbonDesigner, ident: str) -> rs.RibbonElement:
    return next(e for e in d.elements if e.attr("id") == ident)


def _ids(d: rd.RibbonDesigner, ident: str) -> list[str | None]:
    parent = _el(d, ident)
    return [e.attr("id") or e.attr("idMso") for e in d.elements if e.parent == parent.index and e.complete]


def _at(d: rd.RibbonDesigner, ident: str, across: float = 0.5, down: float = 0.5) -> tuple[int, int]:
    """Screen coordinates on a control of the drawing."""
    box = d.preview.cell_box(_el(d, ident).index)
    assert box is not None, ident
    canvas = d.preview.canvas
    return (
        round(canvas.winfo_rootx() + box[0] + (box[2] - box[0]) * across),
        round(canvas.winfo_rooty() + box[1] + (box[3] - box[1]) * down),
    )


def _row(d: rd.RibbonDesigner, level: int, ident: str, down: float = 0.5) -> tuple[int, int]:
    panel = d.dropdown.panels[level]
    row = panel.rows[panel.row_for(_el(d, ident))]  # type: ignore[index]
    return (
        d.winfo_rootx() + panel.x + px(40),
        round(d.winfo_rooty() + panel.y + row.top + (row.bottom - row.top) * down),
    )


def _drag(d: rd.RibbonDesigner, ident: str, *stops: tuple[int, int]) -> bool:
    """Press on ``ident``, go through ``stops`` and let go at the last."""
    start = (stops[0][0] - 200, stops[0][1] - 200)
    d.drag.arm(_el(d, ident), *start)
    for stop in stops:
        d.drag.motion(*stop)
    return d.drag.release()


def test_reorder_in_a_stack_and_beside_a_large_button(d):
    before = d.text
    assert _drag(d, "mnu", _at(d, "s1", down=0.1))
    assert _ids(d, "grpOne") == ["big", "mnu", "s1", "s2"]
    assert d.selected_element().attr("id") == "mnu"
    assert _drag(d, "s2", _at(d, "big", across=0.1))
    assert _ids(d, "grpOne") == ["s2", "big", "mnu", "s1"]
    d.app.undo()
    d.app.undo()
    assert d.app.draft.xml_part_by_path(PART).text == before


def test_move_to_another_group_and_to_its_end(d):
    assert _drag(d, "s1", _at(d, "t1", down=0.9))
    assert _ids(d, "grpTwo") == ["t1", "s1", "split"]
    # The group's name takes it in at the end.
    x, _y = _at(d, "t1")
    y = d.preview.canvas.winfo_rooty() + px(8 + 28 + 66 + 8)
    assert _drag(d, "big", (x, y))
    assert _ids(d, "grpTwo") == ["t1", "s1", "split", "big"]


def test_into_a_menu_loses_its_size_and_opens_the_menu(d):
    assert _drag(d, "big", _at(d, "mnu"))
    assert _ids(d, "mnu") == ["m1", "m2", "sub", "big"]
    assert _el(d, "big").attr("size") is None
    assert d.dropdown.root_key == "mnu"


def test_resting_on_menus_opens_them_down_to_a_submenu(d):
    over = _at(d, "mnu")
    d.drag.arm(_el(d, "t1"), 0, 0)
    d.drag.motion(*over)
    d.drag.motion(*over)
    assert d.dropdown.root_key == "mnu"
    deeper = _row(d, 0, "sub")
    d.drag.motion(*deeper)
    d.drag.motion(*deeper)
    assert d.dropdown.chain == ["mnu", "sub"]
    d.drag.motion(*_row(d, 1, "d1", 0.1))
    assert d.drag.release()
    assert _ids(d, "sub") == ["t1", "d1"]


def test_rows_of_a_list_reorder_and_come_out_onto_the_ribbon(d):
    d.open_dropdown(_el(d, "mnu"))
    assert _drag(d, "sub", _row(d, 0, "m1", 0.1))
    assert _ids(d, "mnu") == ["sub", "m1", "m2"]
    assert d.dropdown.is_open
    assert _drag(d, "m2", _at(d, "big", across=0.1))
    assert _ids(d, "grpOne") == ["m2", "big", "s1", "s2", "mnu"]
    assert not d.dropdown.is_open


def test_split_button_takes_a_control_into_its_menu(d):
    assert _drag(d, "s1", _at(d, "split"))
    assert _ids(d, "splitMnu") == ["sm1", "s1"]


def test_groups_move_and_go_to_another_tab(d):
    left = _at(d, "big", across=0.0)
    d.drag.arm(_el(d, "grpTwo"), 0, 0)
    d.drag.motion(*left)
    assert d.drag.release()
    assert _ids(d, "tabA") == ["grpTwo", "grpOne", "GroupFont"]

    canvas = d.preview.canvas
    beta = next(p for p in d.preview._places if p.kind == "tab" and p.index == _el(d, "tabB").index)
    over = (canvas.winfo_rootx() + px((beta.box[0] + beta.box[2]) // 2), canvas.winfo_rooty() + px(10))
    d.drag.arm(_el(d, "big"), 0, 0)
    d.drag.motion(*over)
    d.drag.motion(*over)
    assert d.preview.shown_tab == _el(d, "tabB").index  # resting on a tab shows it
    d.drag.motion(*_at(d, "b1", down=0.1))
    assert d.drag.release()
    assert _ids(d, "grpThree") == ["big", "b1"]
    assert _drag(d, "grpOne", over)
    assert _ids(d, "tabB") == ["grpThree", "grpOne"]
    assert _drag(d, "tabB", (canvas.winfo_rootx() + px(14), over[1]))
    tabs = [e.attr("id") for e in d.elements if rs.local_name(e.name) == "tab"]
    assert tabs == ["tabB", "tabA"]


def test_what_cannot_be_leaves_everything_as_it_was(d):
    before = d.text
    assert not _drag(d, "s1", _at(d, "s1"))  # onto itself
    assert not _drag(d, "s1", _at(d, "s2", down=0.1))  # where it is already
    assert not _drag(d, "splitBtn", _at(d, "s1", down=0.1))  # a split button's own button is fixed
    assert not _drag(d, "s1", (d.winfo_rootx() + 5, d.winfo_rooty() + 5000))  # beside everything
    font = next(p for p in d.preview._group_places if d.elements[p.index].attr("idMso") == "GroupFont")
    canvas = d.preview.canvas
    inside = (canvas.winfo_rootx() + px((font.box[0] + font.box[2]) // 2), canvas.winfo_rooty() + px(60))
    assert not _drag(d, "s1", inside)  # Office's own group
    d.drag.arm(_el(d, "s1"), 0, 0)
    d.drag.motion(*_at(d, "big", across=0.1))
    assert d.drag.landing is not None
    d.drag.cancel()  # Esc
    assert not d.drag.release()
    assert d.text == before and not d.app.draft.is_dirty()


def test_a_menu_does_not_go_into_itself(d):
    d.open_dropdown(_el(d, "mnu"))
    d.dropdown.open_submenu(0, _el(d, "sub"))
    d.drag.arm(_el(d, "sub"), 0, 0)
    d.drag.motion(*_row(d, 0, "m1", 0.1))
    assert d.dropdown.chain == ["mnu"]  # its own list folded up
    d.drag.motion(*_row(d, 0, "sub"))
    d.drag.motion(*_row(d, 0, "sub"))
    assert d.dropdown.chain == ["mnu"] and d.drag.landing is None
    assert not d.drag.release()


def test_a_small_move_is_still_a_click_and_a_drag_is_not_one(d):
    preview = d.preview
    x, y = _at(d, "s1")

    def event(dx: int = 0):
        return SimpleNamespace(
            x=x + dx - preview.canvas.winfo_rootx(), y=y - preview.canvas.winfo_rooty(), x_root=x + dx, y_root=y
        )

    preview._on_click(event())
    assert d.selected_element() is None  # nothing happens until the button comes up
    d.drag.motion(x + 2, y)
    preview._on_release(event(2))
    d.drag.release()
    assert d.selected_element().attr("id") == "s1"

    preview._on_click(event())
    target = _at(d, "big", across=0.1)
    d.drag.motion(*target)
    assert d.drag.moving
    preview._on_release(event())
    d.drag.release()
    assert _ids(d, "grpOne")[:2] == ["s1", "big"]
    assert d.app.editor_notebook.index("current") == 1


def test_a_row_of_the_list_can_be_pulled_onto_the_drawing(d):
    d._drag = {"iid": f"e{_el(d, 's2').index}", "y": 0, "moving": True}
    x, y = _at(d, "t1", down=0.1)
    d._drag_motion(SimpleNamespace(x=d.tree.winfo_width() + 5, y=5, x_root=x, y_root=y))
    assert d.drag.moving and d._drag is None
    assert d.drag.release()
    assert _ids(d, "grpTwo") == ["s2", "t1", "split"]
