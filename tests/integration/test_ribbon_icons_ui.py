"""Office's own icons in the Ribbon view: the store, and where the pictures show."""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path

import pytest
from conftest import PORT_ICON_PNG, build_xlam_with_ribbon

from vba_addin_editor.platform import office_icons, windows_processes
from vba_addin_editor.services import icon_service
from vba_addin_editor.services import icon_store as ist
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui.ribbon_dialogs import IconPicker
from vba_addin_editor.ui.theme import px

PART = "customUI/customUI14.xml"
RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon><tabs><tab id="t" label="T"><group id="g" label="G">
    <button id="copy" label="Copy it" size="large" imageMso="Copy" />
    <button id="plain" label="Plain" />
    <button id="bad" label="Bad" imageMso="NoSuchIcon" />
    <button id="hidden" label="Hidden" imageMso="Copy" showImage="false" />
    <button id="asked" label="Asked" getImage="GetIt" />
    <button idMso="Paste" />
    <splitButton id="split"><button id="sb" label="Face" imageMso="Cut" /><menu id="sm">
      <button id="in" label="In" imageMso="Copy" /><button id="in2" label="In too" /></menu></splitButton>
  </group></tab></tabs></ribbon>
</customUI>
"""


class Reader:
    """Stands in for Excel: one flat colour per icon, light strokes for the probe."""

    def __init__(self, tone: int = 212) -> None:
        self.asked: list[tuple[set[str], list[int]]] = []
        self.tone = tone

    def __call__(self, names, edges, write_helper, folder, *, cancelled):
        assert threading.current_thread().name == "vbaae-icons"
        self.asked.append((set(names), list(edges)))
        found = office_icons.IconBits(unknown={n for n in names if n.startswith("NoSuch")})
        for name in set(names) - found.unknown:
            for edge in edges:
                found.pixels[name, edge] = bytes((self.tone, self.tone, self.tone, 255)) * (edge * edge)
        return found


def _pixel(png: bytes) -> tuple[int, ...]:
    import io

    from PIL import Image

    return Image.open(io.BytesIO(png)).convert("RGBA").getpixel((0, 0))  # type: ignore[return-value]


def test_store_reads_once_and_keeps_the_icons(tmp_path):
    reader = Reader()
    store = ist.IconStore(tmp_path / "icons", reader)
    assert store.picture("Copy", 16) is None
    assert store.request({"Copy", "NoSuchIcon"}, (16, 32))
    store.join()
    assert reader.asked == [({"Copy", "NoSuchIcon", "AutoSum"}, [16, 32])]
    assert _pixel(store.picture("copy", 16)) == (212, 212, 212, 255)  # type: ignore[arg-type]
    assert _pixel(store.picture("Copy", 16, dark=False)) == (43, 43, 43, 255)  # type: ignore[arg-type]
    assert store.is_unknown("NoSuchIcon") and store.is_unknown("../evil") and not store.is_unknown("Copy")
    assert not store.request({"Copy", "NoSuchIcon"}, (16, 32))

    again = ist.IconStore(tmp_path / "icons", reader)  # the next start of the editor
    assert again.picture("Copy", 32) and again.is_unknown("NoSuchIcon")
    assert not again.request({"Copy", "NoSuchIcon"}, (16, 32)) and len(reader.asked) == 1


def test_icons_drawn_for_a_light_ground_are_turned_for_a_dark_one(tmp_path):
    store = ist.IconStore(tmp_path / "icons", Reader(tone=60))
    store.request({"Copy"}, (16,))
    store.join()
    assert _pixel(store.picture("Copy", 16)) == (195, 195, 195, 255)  # type: ignore[arg-type]
    assert _pixel(store.picture("Copy", 16, dark=False)) == (60, 60, 60, 255)  # type: ignore[arg-type]
    colours = bytes((227, 145, 35, 255))
    assert ist.flip_greys(colours) == colours


def test_a_failed_reading_is_not_repeated(tmp_path):
    def fail(*_args, **_kwargs):
        raise office_icons.IconReadError("Excel could not be started to read its icons.")

    store = ist.IconStore(tmp_path / "icons", fail)
    assert store.request({"Copy"}, (16,))
    store.join()
    assert store.error and store.picture("Copy", 16) is None
    assert not store.request({"Copy"}, (16,))


def test_our_hidden_excel_is_not_the_users(monkeypatch):
    monkeypatch.undo()  # the real list of processes, of a made-up desktop
    wp = windows_processes
    lines = {7: "excel.exe /automation -Embedding", 8: "excel.exe book.xlsx"}
    monkeypatch.setattr(wp, "_command_line", lambda pid: lines[pid])
    monkeypatch.setattr(wp, "_has_exited", lambda _k, _pid: False)
    listed: list[tuple[int, str]] = []
    monkeypatch.setattr(wp, "_processes", lambda: list(listed))
    with wp.starting_helper("EXCEL.EXE"):
        listed.append((7, "EXCEL.EXE"))
        assert wp.running_process_names() == set()
        listed.append((8, "EXCEL.EXE"))  # the user starts theirs meanwhile
        assert wp.running_process_names() == {"EXCEL.EXE"}
    listed.pop()
    assert wp.running_process_names() == {"EXCEL.EXE"}
    monkeypatch.setattr(wp, "_helpers", {7})
    assert wp.running_process_names() == set()


def test_custom_pictures_are_scaled_smoothly_to_size():
    data = icon_service.shown_picture(PORT_ICON_PNG, 20)
    assert data is not None and _pixel(data) == (0, 128, 255, 255)
    assert icon_service.shown_picture(b"not a picture", 20) is None


@pytest.fixture()
def d(tmp_path: Path):
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    window = mw.MainWindow(root)
    window.office_icons.store._reader = Reader()
    window.load_path(build_xlam_with_ribbon(tmp_path / "work" / "Ribbon.xlam", RIBBON))
    window._show_view(1)
    root.update()
    try:
        yield window.ribbon_designer
    finally:
        root.destroy()


def _el(d, ident: str) -> rs.RibbonElement:
    return next(e for e in d.elements if ident in (e.attr("id"), e.attr("idMso")))


def _arrive(d) -> None:
    d.icons.store.join()
    if d.icons._after is not None:
        d.app.root.after_cancel(d.icons._after)
    d.icons._poll()


def test_the_ribbon_shows_what_office_shows(d):
    d.select_start(_el(d, "copy").start)
    d.inspector.label.var.set("Being typed")
    _arrive(d)
    assert d.inspector.label.var.get() == "Being typed"  # icons arriving disturb nothing
    assert d.icon_for(_el(d, "copy"), 32).width() == px(32)
    assert d.icon_for(_el(d, "Paste")).width() == px(16)
    assert d.icon_for(_el(d, "split")) is d.icon_for(_el(d, "sb"))
    assert [d.icon_for(_el(d, i)) for i in ("plain", "bad", "hidden")] == ["", "", ""]
    assert d.icon_for(_el(d, "asked")) is None  # a macro decides: a neutral square
    assert d.shown_label(_el(d, "split")) == "Face"
    images = {d.preview.canvas.itemcget(i, "image") for i in d.preview.canvas.find_all()
              if d.preview.canvas.type(i) == "image"}
    assert str(d.icon_for(_el(d, "copy"), 32)) in images
    # The list on the left and the form show it too.
    assert str(d.icon_for(_el(d, "copy"), gap=6)) in str(d.tree.item(f"e{_el(d, 'copy').index}", "image"))
    assert d.inspector.thumb.winfo_manager()
    d.inspector.label.var.set("Copy it")
    d.select_start(_el(d, "bad").start)
    assert d.inspector.thumb.cget("text") == "Office has no icon with this name"


def test_a_new_icon_name_is_read_and_a_theme_change_repaints(d):
    _arrive(d)
    reader = d.icons.store._reader
    d.set_attrs(_el(d, "plain"), d.text, {"imageMso": "Bold"})
    _arrive(d)
    assert reader.asked[-1][0] == {"Bold", "AutoSum"}
    dark = d.icon_for(_el(d, "plain"))
    assert dark.get(0, 0) == (212, 212, 212)
    d.app.theme_var.set("light")
    d.app._on_theme_chosen()
    assert d.icon_for(_el(d, "plain")).get(0, 0) == (43, 43, 43)


def test_the_icon_box_of_a_dialog_shows_the_icon(d):
    _arrive(d)
    picker = IconPicker(d, [])
    picker.image_var.set("Cut")
    picker.frame.after_cancel(picker._look)
    picker._look_up()
    assert picker.shown.winfo_manager() and picker._named is not None
    picker.image_var.set("NoSuchThing")
    picker.frame.after_cancel(picker._look)
    picker._look_up()
    _arrive(d)
    assert picker.shown.cget("text") == "No such icon"
    listeners = len(d.icons._listeners)
    picker.frame.destroy()
    assert len(d.icons._listeners) == listeners - 1
