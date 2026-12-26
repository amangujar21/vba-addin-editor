"""Live gate for documents and Word: .xlsm, .pptm, .docm and .dotm in real Office.

Each file is open in Office (a .dotm is loaded as an add-in) while the window
adds macros and ribbon buttons and saves, twice (``_rounds`` of
``test_live_reload_office``): Office must run the new macros, show the buttons
and run them when clicked, and give the user back the place they were at. What
the user has typed there and not saved is kept. Then the files Office itself
saved without a macro, and the editor's own new files, of every format.

Word is run without access to its VBA project object model, which is off by
default. Every add-in added to Word's list is deleted from it again.
"""

from __future__ import annotations

import contextlib
import shutil
import threading
import time
from pathlib import Path

import pytest
from test_live_reload_office import (  # noqa: F401 - root and ui are fixtures
    FIXTURES,
    MODULE,
    OFFICE,
    _add_macros,
    _procs,
    _rounds,
    _run_until,
    _save_live,
    root,
    ui,
)

from vba_addin_editor.adapters.pyopenvba_adapter import NoProjectError
from vba_addin_editor.domain.file_types import SUPPORTED_EXTENSIONS
from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.save_service import SaveService
from vba_addin_editor.ui import main_window as mw

pytestmark = [
    pytest.mark.live,
    pytest.mark.skipif(not OFFICE, reason="set VBAAE_LIVE_OFFICE=1 to drive real Office"),
]
WATCHDOG = 60  # seconds until an Office stuck in a dialog is stopped
EXTRA = '\nPublic Function LiveProbe3() As String\n    LiveProbe3 = "v3"\nEnd Function\n'


def _fixture(tmp_path: Path, name: str) -> Path:
    source = FIXTURES / name
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    work = tmp_path / f"Live{source.name}"
    shutil.copy2(source, work)
    return work


@contextlib.contextmanager
def _office(program: str, image: str):
    """A private, visible instance; only what this started is ever stopped."""
    import pythoncom
    import win32com.client as com

    live_pids, stop_new = _procs()
    before = live_pids(image)
    if before and image == "POWERPNT.EXE":
        pytest.skip("PowerPoint runs one instance: close it before this test")
    pythoncom.CoInitialize()
    app = com.DispatchEx(program)
    # A dialog in Office (a compile error) would hold the test for ever, and pytest's
    # own timeout ends the whole run without cleaning up.
    stuck = threading.Timer(WATCHDOG, lambda: stop_new(image, before, wait=0))
    stuck.daemon = True
    stuck.start()
    try:
        app.Visible = True
        app.AutomationSecurity = 1
        yield app
    finally:
        with contextlib.suppress(Exception):
            _quit(app, image)
        stuck.cancel()
        app = None
        pythoncom.CoUninitialize()
        stop_new(image, before)


def _quit(app, image: str) -> None:
    if image == "WINWORD.EXE":
        app.NormalTemplate.Saved = True  # the user's own; never written
        app.Quit(0)
    elif image == "EXCEL.EXE":
        app.DisplayAlerts = False
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()
    else:
        for deck in list(app.Presentations):
            deck.Saved = -1
            deck.Close()
        app.Quit()


def _window(root) -> mw.MainWindow:  # noqa: F811
    window = mw.MainWindow(root)
    window.settings.live_reload = True
    return window


def _keep_unsaved(window, root, ui, host, monkeypatch) -> None:  # noqa: F811
    """One more macro, saved while Office holds unsaved content: the user answers Yes, save that too."""
    asked: list[str] = []

    def yes(_title, text, **_how):
        asked.append(text)
        return True

    monkeypatch.setattr("vba_addin_editor.ui.main_window.messagebox.askyesnocancel", yes)
    _add_macros(window, EXTRA)
    _save_live(window, root, ui, host)
    assert len(asked) == 1 and "not saved there" in asked[0]


@pytest.mark.parametrize("alone", [True, False], ids=["the only workbook", "beside another"])
def test_workbook_open_in_excel(root, ui, tmp_path: Path, monkeypatch, alone):  # noqa: F811
    work = _fixture(tmp_path, "xlsm/RealWorkbook.xlsm")
    with _office("Excel.Application", "EXCEL.EXE") as app:
        if not alone:
            app.Workbooks.Add().Worksheets(1).Range("A1").Value = "someone's"
        book = app.Workbooks.Open(str(work))
        sheet = book.Worksheets(1)
        sheet.Activate()
        sheet.Range("C40").Select()
        app.ActiveWindow.ScrollRow = 30
        book = sheet = None
        window = _window(root)
        times = _rounds(
            window, root, ui, "Excel", work=work, in_place=False,
            run=lambda macro: app.Run(f"'{work.name}'!{MODULE}.{macro}"), hwnd=lambda: int(app.Hwnd),
        )
        book = app.Workbooks(work.name)
        assert Path(str(book.FullName)) == work and not book.IsAddin and book.Saved
        assert app.ActiveWorkbook.Name == work.name and app.Selection.Address == "$C$40"
        assert int(app.ActiveWindow.ScrollRow) == 30 and book.Worksheets(1).Range("A1").Value == 41

        book.Worksheets(1).Range("A2").Value = 7
        _keep_unsaved(window, root, ui, "Excel", monkeypatch)
        book = app.Workbooks(work.name)
        assert book.Worksheets(1).Range("A2").Value == 7 and book.Saved
        assert app.Run(f"'{work.name}'!{MODULE}.LiveProbe3") == "v3"
        assert app.Workbooks.Count == (1 if alone else 2) and app.ScreenUpdating and app.Interactive
        if not alone:
            assert not app.Workbooks(1).Saved and app.Workbooks(1).Worksheets(1).Range("A1").Value == "someone's"
        book = None
        print(f"\n.xlsm live saves: {times[0]:.2f}s, {times[1]:.2f}s")


def test_presentation_open_in_powerpoint(root, ui, tmp_path: Path, monkeypatch):  # noqa: F811
    work = _fixture(tmp_path, "pptm/RealPresentation.pptm")
    with _office("PowerPoint.Application", "POWERPNT.EXE") as app:
        import win32gui

        deck = app.Presentations.Open(str(work), WithWindow=-1)
        while deck.Slides.Count < 3:
            deck.Slides.Add(deck.Slides.Count + 1, 12)  # blank
        deck.Save()
        deck.Windows(1).View.GotoSlide(2)
        deck = None
        window = _window(root)
        times = _rounds(
            window, root, ui, "PowerPoint", work=work,
            run=lambda macro: app.Run(f"{work.name}!{MODULE}.{macro}"),
            hwnd=lambda: win32gui.FindWindow("PPTFrameClass", None),
        )
        deck = app.Presentations(work.name)
        assert deck.Slides.Count == 3 and int(deck.Windows(1).View.Slide.SlideIndex) == 2 and deck.Saved

        deck.Slides.Add(4, 12)
        _keep_unsaved(window, root, ui, "PowerPoint", monkeypatch)
        deck = app.Presentations(work.name)
        assert deck.Slides.Count == 4 and app.Run(f"{work.name}!{MODULE}.LiveProbe3") == "v3"
        deck = None
        print(f"\n.pptm live saves: {times[0]:.2f}s, {times[1]:.2f}s")


def _word_window(app) -> int:
    """Its window; Word turns calls away for a moment after a document was opened."""
    deadline = time.monotonic() + 20
    while True:
        try:
            return int(app.ActiveWindow.Hwnd)
        except Exception:
            if time.monotonic() > deadline:
                raise
            time.sleep(0.25)


@pytest.mark.parametrize("alone", [True, False], ids=["the only document", "beside another"])
def test_document_open_in_word(root, ui, tmp_path: Path, monkeypatch, alone):  # noqa: F811
    work = _fixture(tmp_path, "docm/RealDocument.docm")
    with _office("Word.Application", "WINWORD.EXE") as app:
        if not alone:
            app.Documents.Add().Content.Text = "Someone's letter"
        app.Documents.Open(str(work), AddToRecentFiles=False)
        app.Selection.SetRange(2, 6)
        window = _window(root)
        times = _rounds(
            window, root, ui, "Word", work=work,
            run=lambda macro: app.Run(f"{MODULE}.{macro}"), hwnd=lambda: _word_window(app),
        )
        doc = app.ActiveDocument
        assert Path(str(doc.FullName)) == work and doc.Saved
        assert (app.Selection.Start, app.Selection.End) == (2, 6)

        doc.Content.InsertAfter(" Typed later.")
        _keep_unsaved(window, root, ui, "Word", monkeypatch)
        doc = app.ActiveDocument
        assert "A line of text. Typed later." in str(doc.Content.Text) and doc.Saved
        assert app.Run(f"{MODULE}.LiveProbe3") == "v3"
        assert app.Documents.Count == (1 if alone else 2)
        if not alone:
            other = next(d for d in app.Documents if Path(str(d.FullName)) != work)
            assert "Someone's letter" in str(other.Content.Text) and not other.Saved
            other = None
        doc = None
        print(f"\n.docm live saves: {times[0]:.2f}s, {times[1]:.2f}s")


def _entries(app) -> list[str]:
    return sorted(f"{a.Path}\\{a.Name}|{a.Installed}" for a in app.AddIns)


def test_template_loaded_in_word(root, ui, tmp_path: Path):  # noqa: F811
    """A .dotm loaded as an add-in, with a letter based on it that has unsaved text."""
    work = _fixture(tmp_path, "dotm/RealTemplate.dotm")
    with _office("Word.Application", "WINWORD.EXE") as app:
        listed = _entries(app)
        try:
            app.AddIns.Add(str(work), True)
            letter = app.Documents.Add(str(work))
            letter.Content.Text = "A letter, not saved"
            window = _window(root)
            times = _rounds(
                window, root, ui, "Word", work=work,
                run=lambda macro: app.Run(f"{MODULE}.{macro}"), hwnd=lambda: _word_window(app),
            )
            assert _entries(app) == sorted([*listed, f"{work}|True"])
            assert "A letter, not saved" in str(letter.Content.Text) and not letter.Saved
            assert Path(str(letter.AttachedTemplate.FullName)) == work

            # AutoExec is what an add-in starts with: Word never runs it for another program.
            _add_macros(window, "\nPublic Sub AutoExec()\n    gClicks = 5\nEnd Sub\n")
            _save_live(window, root, ui, "Word")
            assert _run_until(lambda: app.Run(f"{MODULE}.LiveClicks"), 5) == 5
            assert "live_notes" not in window._last_result.details
            letter = None
            print(f"\n.dotm live saves: {times[0]:.2f}s, {times[1]:.2f}s")
        finally:
            for addin in list(app.AddIns):
                if Path(str(addin.Path)) == tmp_path:
                    addin.Installed = False
                    addin.Delete()
            assert _entries(app) == listed


def test_sheet_exported_into_a_workbook(tmp_path: Path):
    source, target = _fixture(tmp_path, "xlsm/RealWorkbook.xlsm"), tmp_path / "Target.xlsm"
    ss.create_blank_file(target)
    service = DocumentService()
    a, b = service.open(source), service.open(target)
    items = [i for i in ps.everything(a, b)[0] if i.kind == "sheet"]
    assert items
    ps.apply_port(b, ps.plan_export(a, b, items, suffix="_Copy"))
    assert SaveService(adapter=service.adapter).save_addin(b).kind == "success"
    with _office("Excel.Application", "EXCEL.EXE") as app:
        app.DisplayAlerts = False
        book = app.Workbooks.Open(str(target))
        assert book.Worksheets.Count == 2 and 41 in [s.Range("A1").Value for s in book.Worksheets]
        book = None


@pytest.mark.parametrize("extension", [".xlsm", ".pptm", ".docm"])
def test_first_ribbon_beside_unsaved_work(root, ui, tmp_path: Path, monkeypatch, extension):  # noqa: F811
    """Office writes the package anew and the ribbon adds to the same lists: both must be in the file."""
    names = {".xlsm": "RealWorkbook", ".pptm": "RealPresentation", ".docm": "RealDocument"}
    work = _fixture(tmp_path, f"{extension[1:]}/{names[extension]}{extension}")
    host = {"x": "Excel", "p": "PowerPoint", "d": "Word"}[extension[1]]
    with _office(*HOSTS[extension[1]]) as app:
        window = _window(root)
        assert window.load_path(work)
        if host == "Excel":
            book = app.Workbooks.Open(str(work))
            book.Worksheets.Add().Range("B2").Value = "new sheet"
        elif host == "PowerPoint":
            deck = app.Presentations.Open(str(work), WithWindow=-1)
            slides = deck.Slides.Count
            deck.Slides.Add(1, 12)
        else:
            app.Documents.Open(str(work), AddToRecentFiles=False).Content.InsertAfter(" Typed later.")
        book = deck = None
        assert window.apply_starter_ribbon(ss.StarterRibbonSpec("VBAAE Live", "Tools"))
        _keep_unsaved(window, root, ui, host, monkeypatch)
        if host == "Excel":
            assert "new sheet" in [s.Range("B2").Value for s in app.Workbooks(work.name).Worksheets]
        elif host == "PowerPoint":
            assert app.Presentations(work.name).Slides.Count == slides + 1
        else:
            assert "Typed later." in str(app.ActiveDocument.Content.Text)
        said = {"Excel": f"'{work.name}'!", "PowerPoint": f"{work.name}!", "Word": ""}[host]
        assert app.Run(f"{said}{MODULE}.LiveProbe3") == "v3"
    assert "VBAAE Live" in DocumentService().open(work).xml_part_by_path("customUI/customUI14.xml").text


HOSTS = {
    "x": ("Excel.Application", "EXCEL.EXE"),
    "p": ("PowerPoint.Application", "POWERPNT.EXE"),
    "d": ("Word.Application", "WINWORD.EXE"),
}


def _ask(app, path: Path, macro: str):
    """Load ``path`` the way its kind is used, run ``macro`` in it, and let go of it."""
    kind = path.suffix.lower()
    if kind.startswith(".x"):
        book = app.Workbooks.Open(str(path))
        try:
            assert bool(book.IsAddin) is (kind == ".xlam")
            return app.Run(f"'{path.name}'!{macro}")
        finally:
            book.Close(False)
    if kind == ".docm":
        doc = app.Documents.Open(str(path), AddToRecentFiles=False)
        try:
            return app.Run(macro)
        finally:
            doc.Close(0)
    if kind == ".pptm":
        deck = app.Presentations.Open(str(path), WithWindow=-1)
        try:
            return app.Run(f"{path.name}!{macro}")
        finally:
            deck.Saved = -1
            deck.Close()
    addin = app.AddIns.Add(str(path), True) if kind == ".dotm" else app.AddIns.Add(str(path))
    try:
        if kind == ".ppam":
            addin.Loaded = -1
            return app.Run(f"{path.name}!{macro}")
        return app.Run(macro)
    finally:
        if kind == ".ppam":
            addin.Loaded = 0
            app.AddIns.Remove(addin.Name)
        else:
            addin.Installed = False
            addin.Delete()


def _first_macro(path: Path) -> None:
    service = DocumentService()
    draft = service.open(path)
    draft.find_current("Module1").body = (
        f'Public Function VbaaeSays() As String\n    VbaaeSays = "{path.suffix}"\nEnd Function\n'
    )
    ss.add_starter_ribbon(draft, ss.StarterRibbonSpec("VBAAE New", "Tools"))
    result = SaveService(adapter=service.adapter).save_addin(draft)
    assert result.kind == "success", result


@pytest.mark.parametrize("host", list(HOSTS), ids=["excel", "powerpoint", "word"])
def test_new_files_load_in_office(tmp_path: Path, host):
    paths = [tmp_path / f"New{e}" for e in SUPPORTED_EXTENSIONS if e[1] == host]
    for path in paths:
        ss.create_blank_file(path)
        _first_macro(path)
    with _office(*HOSTS[host]) as app:
        for path in paths:
            assert _ask(app, path, "Module1.VbaaeSays") == path.suffix


# PowerPoint refuses to write a .ppam without a macro, so there is none to open.
@pytest.mark.parametrize("extension", [e for e in SUPPORTED_EXTENSIONS if e != ".ppam"])
def test_files_office_saved_without_macros(tmp_path: Path, extension):
    """Office writes no VBA project until there is a macro; the editor adds one Office accepts."""
    path = tmp_path / f"Plain{extension}"
    with _office(*HOSTS[extension[1]]) as app:
        if extension[1] == "x":
            book = app.Workbooks.Add()
            book.Worksheets(1).Range("A1").Value = 5
            book.SaveAs(str(path), FileFormat={".xlsm": 52, ".xlam": 55}[extension])
            book.Close(False)
        elif extension[1] == "d":
            doc = app.Documents.Add()
            doc.Content.Text = "Plain"
            doc.SaveAs2(str(path), FileFormat={".docm": 13, ".dotm": 15}[extension], AddToRecentFiles=False)
            doc.Close(0)
        else:
            deck = app.Presentations.Add(WithWindow=-1)
            deck.Slides.Add(1, 12)
            deck.SaveAs(str(path), 25)
            deck.Saved = -1
            deck.Close()
        book = doc = deck = None
        time.sleep(0.5)
        service = SaveService(adapter=DocumentService().adapter)
        try:
            DocumentService().open(path)
        except NoProjectError:
            added = service.add_project(path, host_checked=True)
            assert added.kind == "success", added
            print(f"\n{extension}: project added")
        draft = DocumentService().open(path)
        if draft.find_current("Module1") is None:
            pytest.fail(f"no module in {path.name}: {[m.current_name for m in draft.modules]}")
    _first_macro(path)
    with _office(*HOSTS[extension[1]]) as app:
        assert _ask(app, path, "Module1.VbaaeSays") == extension
