"""Things that would surprise the user: saves refused, work lost, a window that freezes or forgets."""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path

import pytest
from conftest import build_xlam, build_xlam_with_class
from helpers import make_service
from pyopenvba import ExcelFile

from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.speculative_stager import SpeculativeStager
from vba_addin_editor.ui import main_window as mw

PASTED = 'Attribute VB_Name = "Other"\nOption Explicit\nPublic Sub A()\nEnd Sub\n'
CLASS_FILE = 'VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\nAttribute VB_Name = "Zzz"\nPublic a\n'


@pytest.mark.parametrize("body", ["\nSub A()\nEnd Sub\n", "\n\n\n' x\n", "\n", PASTED, CLASS_FILE])
@pytest.mark.parametrize("name", ["Module1", "OrdinaryClass", "ThisWorkbook"])
def test_code_may_start_with_anything(tmp_path: Path, name: str, body: str):
    """A blank first line, or text pasted from an exported file, was refused by every save."""
    path = build_xlam_with_class(tmp_path / "a.xlam")
    with ExcelFile(path) as host:
        header = next(m for m in host.vba_project().modules if m.name == name).attribute_header.rstrip()
    draft = DocumentService().open(path)
    draft.find_current(name).body = body
    result = make_service().save_addin(draft)
    assert result.kind == "success", result.problems
    again = DocumentService().open(path)
    assert again.find_current(name).body == body and not again.is_dirty()
    with ExcelFile(path) as host:  # the module's own header is still there, and only once
        source = next(m for m in host.vba_project().modules if m.name == name).source
    assert source.startswith(header + "\r\n") and f'VB_Name = "{name}"' in header


@pytest.mark.parametrize("standard", [True, False])
@pytest.mark.parametrize("body", ["\nSub A()\nEnd Sub\n", PASTED])
def test_a_new_module_may_too(tmp_path: Path, body: str, standard: bool):
    path = build_xlam(tmp_path / "a.xlam")
    draft = DocumentService().open(path)
    draft.modules.append(ps._new_module("Fresh", body, standard=standard))
    result = make_service().save_addin(draft)
    assert result.kind == "success", result.problems
    assert DocumentService().open(path).find_current("Fresh").body == body


@pytest.fixture()
def root(monkeypatch, tmp_path: Path):
    monkeypatch.setenv("VBAAE_SESSION_ROOT", str(tmp_path / "sessions"))
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    root.withdraw()
    yield root
    try:
        root.destroy()
    except tk.TclError:
        pass


def _crash_with_unsaved_changes(root: tk.Tk, files: list[Path]) -> None:
    """A window with ``files`` open and the first one edited goes without closing."""
    window = mw.MainWindow(root)
    for path in files:
        assert window.load_path(path)
    window.select_tab(window.tabs[0].key)
    window.draft.find_current("Module1").body += "' unsaved\n"
    window._reload_editors_from_draft()
    window._checkpoint_now()
    for tab in window.tabs:
        window.session_service.close(tab.session)


@pytest.fixture()
def crashed(root, tmp_path: Path) -> list[Path]:
    files = [build_xlam(tmp_path / name) for name in ("One.xlam", "Two.xlam")]
    other = tk.Tk()
    other.withdraw()
    _crash_with_unsaved_changes(other, files)
    other.destroy()
    return files


def test_after_a_crash_all_tabs_come_back(root, crashed, monkeypatch):
    asked: list[str] = []
    monkeypatch.setattr(mw.messagebox, "askyesnocancel", lambda _t, text, **k: asked.append(text) or True)
    window = mw.MainWindow(root)
    window._startup()
    assert len(asked) == 1 and "One.xlam" in asked[0]
    assert sorted(t.path.name for t in window.tabs) == ["One.xlam", "Two.xlam"]
    one = window.tab_for_path(crashed[0])
    assert "' unsaved" in one.draft.find_current("Module1").body and one.is_dirty()


def test_escape_never_deletes_unsaved_work(root, crashed, monkeypatch):
    monkeypatch.setattr(mw.messagebox, "askyesnocancel", lambda *_a, **_k: None)
    window = mw.MainWindow(root)
    window._offer_recovery()
    assert len(window.recovery_service.list_recoverable()) == 1
    # Deleting it takes "No" and a second yes.
    monkeypatch.setattr(mw.messagebox, "askyesnocancel", lambda *_a, **_k: False)
    monkeypatch.setattr(mw.messagebox, "askyesno", lambda *_a, **_k: False)
    window._offer_recovery()
    assert len(window.recovery_service.list_recoverable()) == 1
    monkeypatch.setattr(mw.messagebox, "askyesno", lambda *_a, **_k: True)
    window._offer_recovery()
    assert window.recovery_service.list_recoverable() == []


def test_editing_on_does_not_wait_for_the_antivirus(tmp_path: Path):
    """Deleting the last head start's file waits while it is scanned: not on the window's thread."""
    path = build_xlam(tmp_path / "a.xlam")
    draft, service, stager = DocumentService().open(path), make_service(), SpeculativeStager()
    module = draft.find_current("Module1")
    module.body += "' 1\n"
    stager.stage(draft, service)
    stager.wait_idle()
    scanned, deleted_by = threading.Event(), []
    old = stager._staged
    assert old is not None
    monkey = old.discard
    old.discard = lambda: (scanned.wait(10), deleted_by.append(threading.current_thread()), monkey())
    module.body += "' 2\n"
    stager.stage(draft, service)  # returns while the file is still "being scanned"
    assert deleted_by == []
    scanned.set()
    stager.discard()
    assert deleted_by and deleted_by[0] is not threading.current_thread()
    assert [p.name for p in tmp_path.iterdir() if "candidate" in p.name] == []


def test_the_program_writes_a_log(tmp_path: Path, monkeypatch):
    """The error message points the user to it."""
    import logging

    from vba_addin_editor import __main__ as program
    from vba_addin_editor.platform.paths import log_dir

    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    logger = logging.getLogger("vba_addin_editor")
    monkeypatch.setattr(logger, "handlers", [])
    monkeypatch.setattr(mw, "run_gui", lambda: logging.getLogger(mw.__name__).error("seen"))
    assert program.main([]) == 0
    for handler in logger.handlers:
        handler.close()
    assert "seen" in (log_dir() / "vba_addin_editor.log").read_text(encoding="utf-8")
