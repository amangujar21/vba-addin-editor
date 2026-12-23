"""Live gate for the Ribbon view: Office's own icons, clicks, double clicks and dragging.

The editor's window is on the screen and the mouse is the real one, because what a drag needs
(who gets the events once a list folds up) cannot be seen with made-up events. After the save
the running Office must show the controls in the order they were dragged into. Do not touch the
mouse meanwhile. VBAAE_LIVE_PICTURES=<folder> keeps pictures of both ribbons to compare.
"""

from __future__ import annotations

import ctypes
import os
import shutil
import time
import tkinter as tk
from pathlib import Path

import pytest
import test_live_reload_office as live

from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.theme import px

ui = live.ui  # the fixture
pytestmark = live.pytestmark
TAB = "Live Icons"


def _b(ident: str, label: str, icon: str = "", more: str = "") -> str:
    shown = f' imageMso="{icon}"' if icon else ""
    return f'<button id="{ident}" label="{label}"{shown} onAction="LiveHello" {more}/>'


RIBBON = f"""<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabLiveIcons" label="{TAB}">
        <group id="grpA" label="Group A">
          {_b("big", "Track Changes", "ReviewTrackChanges", 'size="large" ')}
          {_b("bare", "Bare Large", "", 'size="large" ')}
          {_b("one", "Item One", "Copy")}
          {_b("two", "Item Two", "HappyFace")}
          {_b("three", "Item Three")}
          <menu id="mnu" label="Tools Menu" imageMso="TableInsert">
            {_b("m1", "Row One", "FormatPainter")}
            {_b("m2", "Row Two", "SlideNew")}
            <menu id="sub" label="Deep Menu" imageMso="AutoSum">{_b("d1", "Deep One", "Delete")}</menu>
          </menu>
        </group>
        <group id="grpB" label="Group B">
          {_b("four", "Item Four", "FileSave")}
          <button idMso="Paste" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""


@pytest.fixture
def root():
    theme.enable_dpi_awareness()
    try:
        tk_root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    yield tk_root
    tk_root.destroy()


class Mouse:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.user32 = ctypes.windll.user32

    def _button(self, flag: int) -> None:
        self.user32.mouse_event(flag, 0, 0, 0, 0)
        self.settle(0.05)

    def settle(self, seconds: float) -> None:
        until = time.monotonic() + seconds
        while time.monotonic() < until:
            self.root.update()
            time.sleep(0.01)

    def to(self, x: int, y: int) -> None:
        self.user32.SetCursorPos(x, y)
        self.settle(0.03)

    def click(self, at: tuple[int, int], *, double: bool = False) -> None:
        self.settle(0.6)  # not the second click of a double one
        self.to(*at)
        for _ in range(2 if double else 1):
            self._button(2)
            self._button(4)
        self.settle(0.2)

    def drag(self, *stops) -> None:
        """Press at the first stop, rest on each next one, let go at the last (stops may be functions)."""
        self.settle(0.6)
        x, y = stops[0]
        self.to(x, y)
        self._button(2)
        for stop in stops[1:]:
            to_x, to_y = stop() if callable(stop) else stop
            for step in range(1, 13):
                self.to(x + (to_x - x) * step // 12, y + (to_y - y) * step // 12)
            x, y = to_x, to_y
            self.settle(0.7)
        self._button(4)
        self.settle(0.3)


def _picture(name: str, box: tuple[int, int, int, int]) -> None:
    folder = os.environ.get("VBAAE_LIVE_PICTURES")
    if folder:
        from PIL import ImageGrab

        ImageGrab.grab(box).save(Path(folder) / name)


def _work_the_ribbon(root: tk.Tk, ui, host: str, work: Path, hwnd: int) -> None:
    window = mw.MainWindow(root)
    window.settings.live_reload = True
    assert window.load_path(work)
    live._add_macros(window, live.CODE_V1)
    if window.draft.xml_part_by_path(live.PART) is None:
        assert window.apply_starter_ribbon(ss.StarterRibbonSpec(TAB, "Group A"))
    part = window.draft.xml_part_by_path(live.PART)
    window._batch_edit(lambda: setattr(part, "text", RIBBON))
    window._show_view(1)
    root.geometry(f"{px(1180)}x{px(720)}+{px(20)}+{px(20)}")
    root.update()
    live._switch_to(ctypes.windll.user32.GetParent(root.winfo_id()))
    d = window.ribbon_designer
    mouse = Mouse(root)
    el = lambda ident: next(e for e in d.elements if e.attr("id") == ident)

    def ids(ident: str) -> list[str | None]:
        parent = el(ident)
        return [e.attr("id") or e.attr("idMso") for e in d.elements if e.parent == parent.index and e.complete]

    def at(ident: str, across: float = 0.5, down: float = 0.5) -> tuple[int, int]:
        x1, y1, x2, y2 = d.preview.cell_box(el(ident).index)
        canvas = d.preview.canvas
        return round(canvas.winfo_rootx() + x1 + (x2 - x1) * across), round(canvas.winfo_rooty() + y1 + (y2 - y1) * down)

    def row(level: int, ident: str, down: float = 0.5) -> tuple[int, int]:
        panel = d.dropdown.panels[level]
        shown = panel.rows[panel.row_for(el(ident))]
        return (panel.canvas.winfo_rootx() + px(60),
                round(panel.canvas.winfo_rooty() + shown.top + (shown.bottom - shown.top) * down))

    # Office's icons arrive by themselves.
    deadline = time.monotonic() + 45
    while not isinstance(d.icon_for(el("big"), 32), tk.PhotoImage) and time.monotonic() < deadline:
        mouse.settle(0.2)
    store = d.icons.store
    assert not store.error, store.error
    for ident in ("big", "one", "two", "mnu", "m1", "m2", "sub", "d1", "four"):
        assert isinstance(d.icon_for(el(ident)), tk.PhotoImage), ident
    assert d.icon_for(el("three")) == ""

    # One click selects, on the ribbon and in a list; two open the macro.
    mouse.click(at("one"))
    assert d.selected_element().attr("id") == "one"
    mouse.click(at("mnu"))
    assert d.dropdown.is_open
    mouse.click(row(0, "m2"))
    assert d.selected_element().attr("id") == "m2" and d.dropdown.is_open
    assert window.editor_notebook.index("current") == 1
    canvas = d.preview.canvas
    corner = canvas.winfo_rootx(), canvas.winfo_rooty()
    _picture(f"{host}-editor.png", (*corner, corner[0] + canvas.winfo_width(), corner[1] + px(330)))
    mouse.click(row(0, "m1"), double=True)
    assert window.editor_notebook.index("current") == 0
    assert "Sub LiveHello" in window.editor.text.get("insert linestart", "insert lineend")
    window._show_view(1)
    mouse.click(at("two"), double=True)
    assert window.editor_notebook.index("current") == 0
    window._show_view(1)
    root.update()

    # Along the group, out of a list, down into a submenu, and a whole group.
    mouse.drag(at("three"), at("one", down=0.1))
    assert ids("grpA") == ["big", "bare", "three", "one", "two", "mnu"]
    mouse.click(at("mnu"))
    mouse.drag(row(0, "m1"), at("big", across=0.1))
    assert ids("grpA") == ["m1", "big", "bare", "three", "one", "two", "mnu"]
    mouse.drag(at("four"), at("mnu"), lambda: row(0, "sub"), lambda: row(1, "d1", 0.1))
    assert ids("sub") == ["four", "d1"] and ids("grpB") == ["Paste"]
    d.dropdown.close()
    mouse.drag(at("two"), at("bare", across=0.95))
    assert ids("grpA") == ["m1", "big", "bare", "two", "three", "one", "mnu"]
    assert window.editor_notebook.index("current") == 1  # no drag was taken for a click
    assert rs.check_ribbon(window.draft) == []

    window.save()
    root.update()
    result = window._last_result
    assert result is not None and result.kind == "success", (result, ui)
    assert result.details.get("live_host") == host and result.details.get("live_reloaded") is True, result.details
    live._switch_to(hwnd)
    out = live._ribbon_button(live._pid(hwnd), "Item One", click=False, tab=TAB)
    order = out[out.index("ORDER: ") + 7 :].split(" | ")
    assert [name.strip() for name in order][:7] == [
        "Row One", "Track Changes", "Bare Large", "Item Two", "Item Three", "Item One", "Tools Menu",
    ], out
    import win32gui

    left, top, right, _bottom = win32gui.GetWindowRect(hwnd)
    _picture(f"{host}-office.png", (max(left, 0), max(top, 0), right, max(top, 0) + px(230)))


def test_excel_ribbon_view(root, ui, tmp_path: Path):
    source = live.FIXTURES / "xlam" / "RealAddin.xlam"
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    import win32com.client as com

    live_pids, stop_new = live._procs()
    work = tmp_path / "LiveAddin.xlam"
    shutil.copy2(source, work)
    before = live_pids("EXCEL.EXE")
    app = com.DispatchEx("Excel.Application")
    try:
        app.Visible = True
        app.Workbooks.Add()
        app.Workbooks.Open(str(work))
        _work_the_ribbon(root, ui, "Excel", work, int(app.Hwnd))
    finally:
        app.DisplayAlerts = False
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()
        book = app = None  # let go before its process ends
        stop_new("EXCEL.EXE", before, 3)


def test_powerpoint_ribbon_view(root, ui, tmp_path: Path):
    source = live.FIXTURES / "ppam" / "RealAddin.ppam"
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    live_pids, stop_new = live._procs()
    before = live_pids("POWERPNT.EXE")
    if before:
        pytest.skip("PowerPoint runs one instance: close it before this test")
    import win32com.client as com
    import win32gui

    work = tmp_path / "LiveAddin.ppam"
    shutil.copy2(source, work)
    app = com.DispatchEx("PowerPoint.Application")
    try:
        app.Visible = -1
        app.AutomationSecurity = 1
        app.Presentations.Add(WithWindow=-1)
        app.AddIns.Add(str(work)).Loaded = -1
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        assert hwnd, "PowerPoint's window was not found"
        _work_the_ribbon(root, ui, "PowerPoint", work, hwnd)
    finally:
        for addin in list(app.AddIns):
            if Path(str(addin.FullName)) == work:
                addin.Loaded = 0
                app.AddIns.Remove(addin.Name)
        for deck in list(app.Presentations):
            deck.Saved = -1
            deck.Close()
        app.Quit()
        addin = deck = app = None
        stop_new("POWERPNT.EXE", before, 3)
