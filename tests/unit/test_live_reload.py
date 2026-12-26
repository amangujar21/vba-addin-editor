"""Saving while Office has the add-in loaded: SaveService with a HostSwap.

The swap here is a fake that records what the pipeline asked of it; the real
one (``platform.office_live.HostSwap``) is exercised against real Excel and
PowerPoint in ``tests/integration/test_live_reload_office.py``.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from helpers import edit_module1, make_service

from vba_addin_editor.platform import office_live
from vba_addin_editor.platform import windows_file_ops as wfo
from vba_addin_editor.services.document_service import DocumentService


class FakeSwap:
    label = "Excel"

    def __init__(self, path: Path, *, loaded: bool = True, unload_error: str | None = None,
                 reload_error: str | None = None) -> None:
        self.path = path
        self.loaded = loaded
        self.unload_error = unload_error
        self.reload_error = reload_error
        self.calls: list[str] = []
        self.content_at_reload: bytes | None = None

    def unload(self) -> bool:
        self.calls.append("unload")
        if self.unload_error:
            raise office_live.LiveHostError(self.unload_error)
        return self.loaded

    def reload(self) -> None:
        self.calls.append("reload")
        self.content_at_reload = self.path.read_bytes()
        if self.reload_error:
            raise office_live.LiveHostError(self.reload_error)


def _body(path: Path) -> str:
    draft = DocumentService().open(path)
    return next(m.body for m in draft.modules if m.current_name == "Module1")


def test_save_with_office_running_closes_commits_and_reloads(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    swap = FakeSwap(work_xlam)
    # Office running would block a plain save; with a swap it is expected.
    result = make_service(process_probe=lambda p: True).save_addin(draft, swap=swap)
    assert result.kind == "success", result
    assert swap.calls == ["unload", "reload"]
    assert "V2" in _body(work_xlam)
    assert result.details["live_host"] == "Excel" and result.details["live_reloaded"] is True


def test_plain_save_still_blocked_while_office_runs(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    result = make_service(process_probe=lambda p: True).save_addin(draft)
    assert result.kind == "blocked" and result.reason == "office_running"


def test_not_loaded_swap_saves_without_reload(work_xlam: Path):
    """Office runs but does not have this file: the save goes through, nothing to reload."""
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    swap = FakeSwap(work_xlam, loaded=False)
    result = make_service(process_probe=lambda p: True).save_addin(draft, swap=swap)
    assert result.kind == "success", result
    assert swap.calls == ["unload"]
    assert "live_host" not in result.details


def test_office_refusing_to_close_saves_nothing(work_xlam: Path):
    before = work_xlam.read_bytes()
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    swap = FakeSwap(work_xlam, unload_error="Excel is busy")
    result = make_service(process_probe=lambda p: True).save_addin(draft, swap=swap)
    assert result.kind == "blocked" and result.reason == "live_unload_failed"
    assert "Excel is busy" in (result.message or "")
    assert swap.calls == ["unload"]
    assert work_xlam.read_bytes() == before
    assert not list(work_xlam.parent.glob(".*candidate*"))
    assert draft.is_dirty()


def test_file_still_locked_after_close_reloads_the_old_file(work_xlam: Path):
    before = work_xlam.read_bytes()
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    swap = FakeSwap(work_xlam)
    service = make_service(exclusive_probe=lambda p: "Excel is using this file.")
    service.lock_wait_seconds = 0
    result = service.save_addin(draft, swap=swap)
    assert result.kind == "blocked" and result.reason == "file_in_use"
    assert swap.calls == ["unload", "reload"]
    assert swap.content_at_reload == before  # Office gets its add-in back as it was
    assert work_xlam.read_bytes() == before


def test_failed_commit_still_reloads(work_xlam: Path):
    before = work_xlam.read_bytes()
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    swap = FakeSwap(work_xlam)

    def broken_commit(replaced, replacement, backup):
        raise wfo.FileOpsError("injected", win32_error=5)

    result = make_service(commit=broken_commit).save_addin(draft, swap=swap)
    assert result.kind == "error" and result.reason == "commit_failed"
    assert swap.calls == ["unload", "reload"]
    assert swap.content_at_reload == before


def test_reload_failure_is_reported_on_a_successful_save(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    swap = FakeSwap(work_xlam, reload_error="Excel could not reopen it")
    result = make_service().save_addin(draft, swap=swap)
    assert result.kind == "success"
    assert result.details["live_reloaded"] is False
    assert "could not reopen" in result.details["live_reload_error"]
    assert "V2" in _body(work_xlam)


def test_host_of():
    assert office_live.host_of(Path("a.XLAM")) == office_live.EXCEL
    assert office_live.host_of(Path("a.ppam")) == office_live.POWERPOINT
    assert office_live.host_of(Path("a.pptm")) == office_live.POWERPOINT
    assert office_live.host_of(Path("a.xlsm")) == office_live.EXCEL
    assert office_live.host_of(Path("a.docm")) == office_live.host_of(Path("a.dotm")) == office_live.WORD
    assert office_live.host_of(Path("a.xlsx")) is None


# -- "unsaved changes" that nobody made (Excel recompiling a reloaded add-in) --


class _Raises:
    def __getattr__(self, name):
        raise RuntimeError("Programmatic access to Visual Basic Project is not trusted")


class _Book:
    def __init__(self, saved, project=None):
        self.Saved = saved
        self.VBProject = project if project is not None else _Raises()
        self.calls = []

    def RunAutoMacros(self, which):
        self.calls.append(("auto", which))
        self.Saved = False  # Auto_Open / recompiling marks it changed


class _Project:
    def __init__(self, saved):
        self.Saved = saved


def test_unsaved_follows_the_vba_project_when_it_can_be_read():
    from vba_addin_editor.platform import office_live as ol

    assert ol._holds_unsaved(_Book(True)) is False
    assert ol._holds_unsaved(_Book(False)) is True  # cannot tell: ask
    assert ol._holds_unsaved(_Book(False, _Project(True))) is False  # code untouched
    assert ol._holds_unsaved(_Book(False, _Project(False))) is True
    assert ol._holds_unsaved(_Book(0, _Project(-1))) is False  # PowerPoint tri-state


def test_excel_reload_leaves_the_add_in_marked_saved(monkeypatch, tmp_path: Path):
    import sys
    import types

    from vba_addin_editor.platform import office_live as ol

    fake = types.ModuleType("pywintypes")
    fake.com_error = type("com_error", (Exception,), {})  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "pywintypes", fake)

    book = _Book(True)

    class _App:
        class Workbooks:
            @staticmethod
            def Open(path, **_kw):
                return book

    swap = ol.HostSwap(tmp_path / "Custom.xlam")
    swap._app = _App()
    swap.unloaded = True
    swap.reload()
    assert book.calls == [("auto", ol._XL_AUTO_OPEN)]
    assert book.Saved is True
    assert ol._holds_unsaved(book) is False


def test_excel_host_swap_suspends_and_restores_calc_and_screen(monkeypatch, tmp_path: Path):
    import sys
    import types

    from vba_addin_editor.platform import office_live as ol

    fake = types.ModuleType("pywintypes")
    fake.com_error = type("com_error", (Exception,), {})  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "pywintypes", fake)

    events: list[tuple[str, object]] = []
    xl_auto = -4105

    class _Workbooks:
        Count = 2

        @staticmethod
        def Open(path, **_kw):
            events.append(("open", app.Calculation, app.ScreenUpdating))
            return reloaded_book

    class _App:
        def __init__(self):
            self.ScreenUpdating = True
            self.Calculation = xl_auto
            self.Workbooks = _Workbooks()

    app = _App()

    class _UnloadBook(_Book):
        Application = app

        def Close(self, save_changes):
            events.append(("close", app.Calculation, app.ScreenUpdating))

    reloaded_book = _Book(True)
    open_books = [_UnloadBook(True), None]
    monkeypatch.setattr(ol, "_excel_workbook", lambda p, _pause: open_books.pop(0))

    swap = ol.HostSwap(tmp_path / "Custom.xlam")
    assert swap.unload() is True
    assert app.ScreenUpdating is False
    assert app.Calculation == ol._XL_CALCULATION_MANUAL
    swap.reload()
    assert app.ScreenUpdating is True
    assert app.Calculation == xl_auto
    assert events == [
        ("close", ol._XL_CALCULATION_MANUAL, False),
        ("open", ol._XL_CALCULATION_MANUAL, False),
    ]


def test_live_save_records_timings_and_refreshes_after_reload(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    before_sha = draft.baseline.file_fingerprint.sha256
    edit_module1(draft)
    sha_during_reload: list[str] = []

    class _ObservingSwap(FakeSwap):
        def reload(self) -> None:
            sha_during_reload.append(draft.baseline.file_fingerprint.sha256)
            super().reload()

    swap = _ObservingSwap(work_xlam)
    result = make_service(process_probe=lambda p: True).save_addin(draft, swap=swap)
    assert result.kind == "success", result
    # Baseline refresh happened after Excel reloaded, not while it was unloaded.
    assert sha_during_reload == [before_sha]
    assert draft.baseline.file_fingerprint.sha256 != before_sha
    timings = result.details["timings_ms"]
    for key in ("build", "verify", "write", "unload", "prescan_wait", "commit", "reload", "refresh", "total"):
        assert key in timings and timings[key] >= 0.0


def test_xml_only_save_skips_vba_reparse(monkeypatch, tmp_path: Path):
    from conftest import build_xlam_with_ribbon

    from vba_addin_editor.adapters import pyopenvba_adapter as pa

    xlam = tmp_path / "RibbonFast.xlam"
    build_xlam_with_ribbon(xlam)
    draft = DocumentService().open(xlam)
    ribbon = next(p for p in draft.xml_parts if "customui" in p.path.lower())
    assert ribbon.text is not None
    ribbon.text = ribbon.text + "\n<!-- fast-ribbon-test -->"

    # Neither verify_candidate nor _refresh_baseline should reopen vbaProject.bin.
    monkeypatch.setattr(
        pa,
        "_open_host",
        lambda *_a, **_kw: (_ for _ in ()).throw(AssertionError("VBA project should not be reparsed")),
    )
    service = make_service()
    result = service.save_addin(draft)
    assert result.kind == "success", result
    updated = next(p for p in draft.xml_parts if "customui" in p.path.lower()).text
    assert updated is not None and "fast-ribbon-test" in updated


class _RawExcel:
    """A workbook's and its Application's bare IDispatch, as ``_Pause`` uses them."""

    def __init__(self, interactive: object = True, fail_put: list[Exception] | None = None) -> None:
        self.interactive = interactive
        self.fail_put = fail_put or []
        self.calls = 0

    def Invoke(self, dispid, _lcid, flags, _result, *args):
        from vba_addin_editor.platform.office_live import _Pause

        self.calls += 1
        if dispid == _Pause._APPLICATION:
            return self
        assert dispid == _Pause._INTERACTIVE
        if not args:
            return self.interactive
        if args[0] is True and self.fail_put:
            raise self.fail_put.pop(0)
        self.interactive = args[0]
        return None


def test_excel_is_held_with_three_calls_and_given_back():
    from vba_addin_editor.platform import office_live as ol

    excel, pause = _RawExcel(), ol._Pause()
    pause.begin(excel)
    assert excel.interactive is False and excel.calls == 3  # each may take Excel 0.2 s
    pause.begin(excel)
    assert excel.calls == 3
    pause.end()
    assert excel.interactive is True
    pause.end()
    assert excel.calls == 4


def test_excel_held_by_another_program_stays_held():
    from vba_addin_editor.platform import office_live as ol

    excel, pause = _RawExcel(interactive=False), ol._Pause()
    pause.begin(excel)
    pause.end()
    assert excel.interactive is False and not pause.was_interactive


def test_excel_is_given_back_even_when_busy_at_first():
    from vba_addin_editor.platform import office_live as ol

    busy = Exception(ol._RPC_E_CALL_REJECTED, "busy")
    excel, pause = _RawExcel(fail_put=[busy, busy]), ol._Pause()
    pause.begin(excel)
    pause.end()
    assert excel.interactive is True


def test_leaving_the_swap_gives_excel_back_after_an_error(tmp_path: Path):
    from vba_addin_editor.platform import office_live as ol

    excel = _RawExcel()
    with pytest.raises(RuntimeError), ol.HostSwap(tmp_path / "Custom.xlam") as swap:
        swap._pause.begin(excel)
        assert excel.interactive is False
        raise RuntimeError
    assert excel.interactive is True
