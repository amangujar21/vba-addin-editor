"""The window with Word files and Excel workbooks: opening, naming, and what Office holds unsaved."""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "unit"))
from test_file_types import _without_project
from test_live_reload_ui import FakeSwap, _body, _window, dialogs, office, root  # noqa: F401

from vba_addin_editor.domain.file_types import SUPPORTED_EXTENSIONS
from vba_addin_editor.platform import office_live
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.ui import main_window as mw


@pytest.mark.parametrize("extension", SUPPORTED_EXTENSIONS)
def test_every_kind_of_file_opens_edits_and_saves(tmp_path: Path, root, dialogs, extension):  # noqa: F811
    path = tmp_path / f"My File{extension}"
    window = mw.MainWindow(root)
    assert window.create_new_file(path, ss.StarterRibbonSpec("Tab", "Group"))
    module = window.draft.find_current("Module1")
    window._open_module_at(module.id, 1)
    window.editor.text.insert("end", "Public Sub Typed()\nEnd Sub\n")
    for view in range(4):
        window._show_view(view)
    window.save()
    root.update()
    assert window._last_result.kind == "success", window._last_result
    saved = DocumentService().open(path)
    assert "Sub Typed" in saved.find_current("Module1").body
    assert saved.xml_part_by_path("customUI/customUI14.xml") is not None
    host = {"x": "Excel objects", "d": "Word objects", "p": "Document modules"}[extension[1]]
    assert window._document_group() == host
    assert dialogs["showerror"] == [] and dialogs["showwarning"] == []


def test_a_file_without_macros_is_offered_a_first_module(tmp_path: Path, root, dialogs):  # noqa: F811
    path = tmp_path / "Plain.xlsm"
    _without_project(path)
    before = path.read_bytes()
    window = mw.MainWindow(root)
    dialogs["answers"]["askyesno"] = False
    assert not window.load_path(path) and path.read_bytes() == before and window.draft is None
    assert "has no macros yet" in dialogs["askyesno"][0]
    dialogs["answers"]["askyesno"] = True
    assert window.load_path(path)
    assert window.draft.find_current("Module1") is not None and not window.draft.is_dirty()
    assert [p.read_bytes() for p in tmp_path.glob("Plain - backup*.xlsm")] == [before]


@pytest.fixture
def workbook(tmp_path: Path) -> Path:
    path = tmp_path / "Book.xlsm"
    ss.create_blank_file(path)
    return path


@pytest.fixture
def asked(monkeypatch):
    state = {"answer": None, "text": []}

    def ask(_title, text, **_how):
        state["text"].append(text)
        return state["answer"]

    monkeypatch.setattr("vba_addin_editor.ui.main_window.messagebox.askyesnocancel", ask)
    return state


def test_unsaved_work_in_an_open_workbook_is_kept(workbook, root, office, dialogs, asked, monkeypatch):  # noqa: F811
    """Yes: Excel saves first, and the edits made here go on top of what it wrote."""
    office["live"] = office_live.LiveState(office_live.EXCEL, loaded=True, unsaved=True)
    window = _window(root, workbook)
    typed = workbook.with_name("Typed.xlsm")
    shutil.copy2(workbook, typed)
    draft = DocumentService().open(typed)
    sheet = next(p for p in draft.xml_parts if p.path.endswith("sheet1.xml"))
    sheet.text = sheet.text.replace("<sheetData/>", '<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>')
    from helpers import make_service

    assert make_service().save_addin(draft).kind == "success"
    monkeypatch.setattr(office_live, "save_in_office", lambda path: shutil.copy2(typed, path))

    window.save()  # Cancel
    root.update()
    assert "not saved there" in asked["text"][0] and FakeSwap.made == [] and window.draft.is_dirty()

    asked["answer"] = True
    window.save()
    root.update()
    assert window._last_result.kind == "success", window._last_result
    assert not FakeSwap.made[-1].discard_unsaved
    assert dialogs["showinfo"] == [] and window._last_result.details["live_reloaded"] is True
    assert "live edit" in _body(workbook)
    saved = DocumentService().open(workbook)
    assert "<v>42</v>" in next(p for p in saved.xml_parts if p.path.endswith("sheet1.xml")).text


def test_unsaved_work_is_only_lost_when_the_user_says_so(workbook, root, office, dialogs, asked):  # noqa: F811
    office["live"] = office_live.LiveState(office_live.EXCEL, loaded=True, unsaved=True)
    window = _window(root, workbook)
    asked["answer"] = False
    window.save()
    root.update()
    assert window._last_result.kind == "success" and FakeSwap.made[-1].discard_unsaved is True


def test_other_documents_at_risk_are_named_before_word_is_touched(tmp_path, root, office, dialogs):  # noqa: F811
    path = tmp_path / "Letter.docm"
    ss.create_blank_file(path)
    office["live"] = office_live.LiveState(office_live.WORD, loaded=True, at_risk=("Report.docx",))
    window = _window(root, path)
    before = path.read_bytes()
    dialogs["answers"]["askyesno"] = False
    window.save()
    root.update()
    assert "Report.docx" in dialogs["askyesno"][-1] and FakeSwap.made == []
    assert window.draft.is_dirty() and path.read_bytes() == before
    dialogs["answers"]["askyesno"] = True
    window.save()
    root.update()
    assert window._last_result.kind == "success" and len(FakeSwap.made) == 1


def test_office_that_cannot_save_leaves_everything_as_it_is(workbook, root, office, dialogs, asked, monkeypatch):  # noqa: F811
    office["live"] = office_live.LiveState(office_live.EXCEL, loaded=True, unsaved=True)
    window = _window(root, workbook)
    before = workbook.read_bytes()

    def refuse(_path):
        raise office_live.LiveHostError("Excel is busy")

    monkeypatch.setattr(office_live, "save_in_office", refuse)
    asked["answer"] = True
    window.save()
    root.update()
    assert FakeSwap.made == [] and window.draft.is_dirty() and workbook.read_bytes() == before
    assert "Excel is busy" in dialogs["showwarning"][0]
