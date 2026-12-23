"""GUI on a 144-DPI screen (150 %): pixel sizes grow with it, and the drawn views still map clicks.

The app is DPI aware (``theme.enable_dpi_awareness``), so Tk draws at the
screen's real resolution: fonts in points grow by themselves, and everything
given in pixels goes through ``theme.px``. Tests run DPI-unaware, so this sets
Tk's scaling by hand, as Tk itself does on such a screen.
"""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from types import SimpleNamespace

import pytest
from conftest import build_xlam_with_ribbon

from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import menu_dropdown as md
from vba_addin_editor.ui import ribbon_preview as rp
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.theme import px

POINTS_TO_PIXELS = 2.0  # Tk's scaling at 144 DPI: 144 pixels an inch, 72 points an inch

RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabTools" label="Tools">
        <group id="grpMain" label="Main">
          <button id="btnHello" label="Say Hello" size="large" onAction="Hello" />
          <button id="btnSmall" label="Small one" onAction="Hello" />
          <menu id="mnuMore" label="More">
            <button id="btnA" label="First" onAction="Hello" />
            <button id="btnB" label="Second" onAction="Hello" />
          </menu>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""


@pytest.fixture
def root(monkeypatch):
    monkeypatch.setattr(theme, "_scale", 1.0)  # px() reads module state: put it back afterwards
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    # Tk keeps its scaling per display, not per interpreter: every later
    # tk.Tk() in this process would start at 150 % unless it is put back.
    before = root.tk.call("tk", "scaling")
    root.tk.call("tk", "scaling", POINTS_TO_PIXELS)
    try:
        yield root
    finally:
        root.tk.call("tk", "scaling", before)
        root.destroy()


@pytest.fixture
def window(root, tmp_path: Path, monkeypatch) -> mw.MainWindow:
    monkeypatch.setenv("VBAAE_SESSION_ROOT", str(tmp_path / "sessions"))
    return mw.MainWindow(root)


def _event(x: float, y: float) -> SimpleNamespace:
    return SimpleNamespace(x=x, y=y)


def test_sizes_follow_the_screen(root):
    # 96 DPI is 1:1; Tk's inch at 120 DPI is a hair off (120.1 px): still 1.25.
    root.tk.call("tk", "scaling", 4 / 3)
    assert theme._measure_scale(root) == 1.0
    root.tk.call("tk", "scaling", 1.6683087027914612)
    assert theme._measure_scale(root) == 1.25
    root.tk.call("tk", "scaling", POINTS_TO_PIXELS)

    theme.apply_theme(root, "dark")
    assert theme.scale() == 1.5
    assert theme.px(20) == 30
    assert theme.px(8, 0) == (12, 0)
    assert theme.px(20, 16, 20, 16) == (30, 24, 30, 24)
    assert theme.px(1) == 2 and theme.px(0.2) == 1  # 1.5 rounds up; a hairline never vanishes
    assert theme.px(-6) == -9 and theme.px(0) == 0
    assert theme.size(1280, 800) == "1920x1200"
    width, height = map(int, theme.size(9000, 9000, fit=root).split("x"))
    assert width < root.winfo_screenwidth() and height < root.winfo_screenheight()


def test_window_is_laid_out_for_the_screen(window: mw.MainWindow):
    root = window.root
    assert theme.scale() == 1.5
    linespace = int(root.tk.call("font", "metrics", "TkDefaultFont", "-linespace"))
    assert int(root.tk.call("ttk::style", "configure", "Treeview", "-rowheight")) == linespace + px(11)
    assert root.wm_minsize() == theme.window_size(820, 520, fit=root)
    # The window keeps its size while it is built hidden (given before Tk's idle tasks ran).
    root.update_idletasks()
    assert root.geometry().startswith(theme.size(1280, 800, fit=root) + "+")


def test_form_designer_draws_and_drags_at_the_screen_scale(window: mw.MainWindow, work_xlam_with_form: Path):
    window.load_path(work_xlam_with_form)
    window._show_view(2)
    designer = window.form_designer
    designer.select("EntryForm", "cmdOK")
    control = designer.control()
    # A point is 2 pixels here (4/3 at 96 DPI): the form is drawn at its real size.
    x0, y0, x1, y1 = designer.control_box("cmdOK")
    assert x1 - x0 == pytest.approx(control.width * 2)
    assert y1 - y0 == pytest.approx(control.height * 2)

    # 60 pixels right and 30 down are 30 and 15 points.
    start = (x0 + 5, y0 + 5)
    designer.press(_event(*start))
    designer.motion(_event(start[0] + 60, start[1] + 30))
    designer.release(_event(start[0] + 60, start[1] + 30))
    moved = designer.control()
    assert (moved.left, moved.top) == (control.left + 30, control.top + 15)


def test_ribbon_preview_maps_clicks_at_the_screen_scale(window: mw.MainWindow, tmp_path: Path):
    window.load_path(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam", RIBBON))
    window._show_view(1)
    designer = window.ribbon_designer
    hello = next(e for e in designer.elements if e.attr("id") == "btnHello")
    designer._pick(hello.index)
    window.root.update_idletasks()
    preview = designer.preview
    assert int(preview.canvas.cget("height")) == px(rp.HEIGHT)
    for ident in ("btnHello", "btnSmall", "mnuMore"):
        element = next(e for e in designer.elements if e.attr("id") == ident)
        box = preview.cell_box(element.index)
        assert box is not None, ident
        left, top, right, bottom = box
        assert preview.element_at((left + right) // 2, (top + bottom) // 2) == element.index, ident
    # The large button spans the group's three rows, scaled to the screen.
    left, top, right, bottom = preview.cell_box(hello.index)  # type: ignore[misc]
    assert bottom - top == px(rp.ROW * rp.ROWS)


def test_menu_dropdown_rows_at_the_screen_scale(window: mw.MainWindow, tmp_path: Path):
    window.load_path(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam", RIBBON))
    window._show_view(1)
    designer = window.ribbon_designer
    menu = next(e for e in designer.elements if e.attr("id") == "mnuMore")
    designer._pick(menu.index)
    designer.update()
    panel = designer.dropdown.panels[0]
    first, second = panel.rows
    assert first.bottom - first.top == px(md.ROW_H)
    assert panel.width >= px(md.MIN_W)
    # A double click in the middle of the second row opens its macro in the code view.
    panel.double_click(px(40), (second.top + second.bottom) // 2)
    assert not designer.dropdown.is_open
    assert window.editor_notebook.index("current") == 0
