"""Paste Macro in the window: the clipboard, the dialog, one undo step, and saving."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path

import pytest
from conftest import build_xlam, build_xlam_with_ribbon
from helpers import make_service

from vba_addin_editor.services import paste_service as pst
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import paste_dialog as pd

CODE = '''Option Explicit

Public Sub Totals_RibbonCallback(control As IRibbonControl)
    Totals
End Sub

Public Sub Totals()
    MsgBox Twice(2)
End Sub

Private Function Twice(n As Long) As Long
    Twice = n * 2
End Function
'''


@pytest.fixture()
def root(tmp_path: Path):
    try:
        tk_root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    tk_root.withdraw()
    try:
        yield tk_root
    finally:
        tk_root.destroy()


@pytest.fixture()
def window(root, tmp_path: Path):
    win = mw.MainWindow(root)
    assert win.load_path(build_xlam_with_ribbon(tmp_path / "Tools.xlam"))
    return win


@pytest.fixture()
def clipboard(monkeypatch):
    """Sets what the clipboard holds, without touching the real one."""

    def put(window, text: str) -> None:
        monkeypatch.setattr(window.root, "clipboard_get", lambda *a, **k: text)

    return put


def drive(monkeypatch, act=lambda dialog: None) -> list[pd.PasteDialog]:
    """Let the real dialog open; ``act`` on it, then press its main button."""
    seen: list[pd.PasteDialog] = []

    def ask(parent, draft, plan, changed_here):
        dialog = pd.PasteDialog(parent, draft, plan, changed_here)
        seen.append(dialog)
        act(dialog)
        if dialog.win.winfo_exists():
            dialog.check()
            dialog.confirm()
        return dialog.result

    monkeypatch.setattr(mw, "ask_paste", ask)
    return seen


def test_paste_add_then_update_then_undo(window, monkeypatch, clipboard):
    seen = drive(monkeypatch)
    names = [m.current_name for m in window.draft.modules]
    clipboard(window, CODE)
    assert window.paste_btn.winfo_manager() == "pack"
    window.paste_btn.invoke()
    module = window.draft.find_current("modTotals")
    assert module.body == CODE
    assert seen[0].ok_btn_text == "Add" and seen[0].notes == []
    part = rs.ribbon_parts(window.draft)[0]
    assert part.text.count('onAction="Totals_RibbonCallback"') == 1
    assert window.status.cget("text") == "Added Totals and its button. Save to use it in Office."

    clipboard(window, CODE.replace("n * 2", "n * 3"))
    window.paste_macro()
    assert seen[1].ok_btn_text == "Update" and seen[1].button_row is None
    assert "n * 3" in window.draft.find_current("modTotals").body
    assert part.text.count("Totals_RibbonCallback") == 1
    assert window.status.cget("text") == "Updated Totals. Save to use it in Office."
    # The code shown is the pasted one, at the macro.
    assert "n * 3" in window.editor.get_text()

    window.undo()
    assert window.draft.find_current("modTotals").body == CODE
    window.undo()
    assert [m.current_name for m in window.draft.modules if not m.is_deleted] == names
    assert "Totals_RibbonCallback" not in rs.ribbon_parts(window.draft)[0].text


def test_a_pasted_macro_is_saved(window, monkeypatch, clipboard):
    drive(monkeypatch)
    clipboard(window, CODE)
    window.paste_macro()
    result = make_service().save_addin(window.draft)
    assert result.kind == "success", result


def test_the_same_version_again_changes_nothing(window, monkeypatch, clipboard):
    seen = drive(monkeypatch)
    clipboard(window, CODE)
    window.paste_macro()
    xml = rs.ribbon_parts(window.draft)[0].text
    window.paste_macro()
    assert seen[1].stats_text == "modTotals already has this version"
    assert window.status.cget("text") == "Totals is already up to date."
    assert rs.ribbon_parts(window.draft)[0].text == xml


def test_edits_made_here_are_pointed_out(window, monkeypatch, clipboard):
    seen = drive(monkeypatch)
    clipboard(window, CODE)
    window.paste_macro()
    module = window.draft.find_current("modTotals")
    window._open_module_at(module.id, 1)
    window.editor.set_text(CODE.replace("Twice(2)", "Twice(7)"))
    clipboard(window, CODE.replace("n * 2", "n * 3"))
    window.paste_macro()
    assert any("changed here since you last pasted it" in note for note in seen[1].notes)


def test_cancel_and_unusable_text_change_nothing(window, monkeypatch, clipboard):
    drive(monkeypatch, lambda dialog: dialog.win.destroy())
    said: list[str] = []
    monkeypatch.setattr(mw.messagebox, "showinfo", lambda _t, text, **k: said.append(text))
    clipboard(window, CODE)
    window.paste_macro()
    clipboard(window, "hello there")
    window.paste_macro()
    clipboard(window, CODE[:-20])
    window.paste_macro()
    assert not window.draft.is_dirty()
    assert "no VBA code" in said[0] and "stops in the middle of Twice" in said[1]


def test_choices_in_the_dialog(window, monkeypatch, clipboard):
    def act(dialog):
        dialog.current.name.set("Module1")  # taken
        assert "already exists" in dialog.problem()
        dialog.current.name.set("modSums")
        index = next(i for i, p in enumerate(dialog.places) if p.new_tab)
        dialog.place_box.current(index)
        dialog._on_place()
        dialog.tab_var.set("Finance")
        dialog.group_var.set("Month end")
        dialog.label_var.set("Sum up")
        dialog.size_box.set("Small")
        dialog.icon_picker.image_var.set("AutoSum")

    drive(monkeypatch, act)
    clipboard(window, CODE)
    window.paste_macro()
    assert window.draft.find_current("modSums") is not None
    text = rs.ribbon_parts(window.draft)[0].text
    assert "Finance › Month end" in [c.display for c in rs.find_containers(text)]
    assert 'label="Sum up" size="normal" imageMso="AutoSum"' in text


def test_no_button_when_unticked(window, monkeypatch, clipboard):
    def act(dialog):
        dialog.button_var.set(False)
        dialog._on_button_toggled()

    drive(monkeypatch, act)
    before = rs.ribbon_parts(window.draft)[0].text
    clipboard(window, CODE)
    window.paste_macro()
    assert window.draft.find_current("modTotals") is not None
    assert rs.ribbon_parts(window.draft)[0].text == before


def test_choosing_another_module_keeps_its_own_code(window, monkeypatch, clipboard):
    def act(dialog):
        names = [m.current_name for m in dialog.current.targets]
        dialog.set_target(len(dialog.current.kinds) + names.index("Module1"))
        assert dialog.current.keep.get()
        assert "Hello" in dialog.keep_check.cget("text")

    drive(monkeypatch, act)
    clipboard(window, CODE)
    window.paste_macro()
    body = window.draft.find_current("Module1").body
    assert "Sub Hello" in body and "Sub Totals()" in body


def test_a_page_with_a_form_lists_both(window, monkeypatch, clipboard):
    form = "Private Sub UserForm_Initialize()\n    Me.Caption = \"Ask\"\nEnd Sub\n"
    page = f"```vba\n{CODE.replace('MsgBox Twice(2)', 'frmAsk.Show')}```\n\n## frmAsk (UserForm)\n\n```vba\n{form}```\n"

    def act(dialog):
        assert dialog.list is not None and len(dialog.list.get_children()) == 2
        dialog.list.selection_set("1")
        dialog._on_row()
        assert dialog.current.piece.name == "frmAsk" and "UserForm_Initialize" in dialog.preview.get("1.0", "end")

    drive(monkeypatch, act)
    clipboard(window, page)
    window.paste_macro()
    assert window.draft.is_form(window.draft.find_current("frmAsk"))


COUNTER = """Option Explicit
Private mCount As Long

Public Sub Clear()
    mCount = 0
End Sub
"""


def test_a_class_only_the_user_can_tell(window, monkeypatch, clipboard):
    def act(dialog):
        # Nothing in this code says class: it is offered as a module, with the choice beside it.
        assert dialog.current.piece.unsure and dialog.button_row is dialog.current
        assert dialog.target_box.cget("values")[:2] == ("New module", "New class module")
        dialog.set_target(1)
        assert dialog.current.name.get() == "clsClear" and dialog.button_row is None
        dialog.set_target(0)
        assert dialog.current.name.get() == "modClear" and dialog.button_row is dialog.current
        dialog.set_target(1)
        dialog.current.name.set("clsCounter")

    seen = drive(monkeypatch, act)
    before = rs.ribbon_parts(window.draft)[0].text
    clipboard(window, COUNTER)
    window.paste_macro()
    made = window.draft.find_current("clsCounter")
    assert pst.module_kind(made) == pst.CLASS and rs.ribbon_parts(window.draft)[0].text == before

    drive(monkeypatch)
    clipboard(window, COUNTER.replace("= 0", "= 1"))
    window.paste_macro()
    assert "= 1" in made.body and len(seen) == 1
    window.undo()
    window.undo()
    assert window.draft.find_current("clsCounter") is None


def test_a_macro_and_its_class_from_one_page(window, monkeypatch, clipboard):
    macro = CODE.replace("    MsgBox Twice(2)", "    Dim c As New clsCounter\n    c.Clear\n    MsgBox Twice(2)")
    drive(monkeypatch, lambda dialog: [dialog.check(), dialog.notes == [] or pytest.fail(str(dialog.notes))])
    clipboard(window, f"```vba\n{macro}```\n\n```vba\n{COUNTER}```\n")
    window.paste_macro()
    assert pst.module_kind(window.draft.find_current("clsCounter")) == pst.CLASS
    assert make_service().save_addin(window.draft).kind == "success"


def test_a_new_submenu_and_an_own_picture(window, monkeypatch, clipboard):
    from PIL import Image

    from vba_addin_editor.services import icon_service

    def act(dialog):
        assert dialog.menu_var.get() == "Exports"  # from the comment, as far as it is not there yet
        dialog.menu_var.set("Exports > Month end")
        picker = dialog.icon_picker
        assert picker._detail.winfo_manager() == ""
        picker.set_icon(icon_service.make_icon(Image.new("RGB", (64, 64), (10, 90, 200)), source="own.png"))
        assert picker._detail.winfo_manager() == "pack"

    drive(monkeypatch, act)
    before = rs.ribbon_parts(window.draft)[0].text
    clipboard(window, "' Group: Tools > Main > Exports\n" + CODE)
    window.paste_macro()
    text = rs.ribbon_parts(window.draft)[0].text
    assert "Tools › Main › Exports › Month end" in [c.display for c in rs.find_containers(text)]
    assert 'image="' in text
    window.undo()
    assert rs.ribbon_parts(window.draft)[0].text == before and not window.draft.is_dirty()


def test_a_file_without_a_ribbon(root, tmp_path, monkeypatch, clipboard):
    window = mw.MainWindow(root)
    assert window.load_path(build_xlam(tmp_path / "Plain.xlam"))
    drive(monkeypatch)
    clipboard(window, "' Button: Sum\n' Group: Reports > Build\n" + CODE)
    window.paste_macro()
    (part,) = rs.ribbon_parts(window.draft)
    assert [c.display for c in rs.find_containers(part.text)] == ["Reports › Build"]
    assert 'label="Sum"' in part.text
    window.undo()
    assert rs.ribbon_parts(window.draft) == [] and not window.draft.is_dirty()


def test_a_refused_paste_leaves_no_undo_step(window, monkeypatch):
    shown: list[str] = []
    monkeypatch.setattr(mw.messagebox, "showerror", lambda _t, text, **k: shown.append(text))
    plan = pst.plan_paste(window.draft, CODE)
    request = pd.PasteRequest([pst.Choice(plan.pieces[0], None, "Module1")], None)
    assert not window.apply_paste(request)
    assert "already exists" in shown[0] and not window.draft.is_dirty()
