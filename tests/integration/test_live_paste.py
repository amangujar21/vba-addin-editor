"""Live gate for Paste Macro: a copied page, pasted and saved while Office has the add-in loaded.

The page is what the user's Notion skill writes: a macro, a class module and a UserForm. Its
button goes into a submenu that does not exist yet, with a picture of its own. The saved add-in
must show that menu on Office's ribbon, and clicking the button must run the macro, which uses
the class and the form. Pasting a changed version then updates it and leaves the button alone.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import zipfile
from pathlib import Path

import pytest
import test_live_reload_office as live
from PIL import Image

from vba_addin_editor.services import icon_service
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.ui import main_window as mw
from vba_addin_editor.ui import paste_dialog as pd

root, ui = live.root, live.ui  # the fixtures
pytestmark = live.pytestmark

PAGE = """Counts what it is given.

```visual basic
' Button: Count now
' Group: Paste Live > Build > Exports > Month end
' Tip: Counts with a class and a form
Option Explicit

Private lastResult As String

Public Sub CountNow_RibbonCallback(control As IRibbonControl)
    CountNow
End Sub

Public Sub CountNow()
    Dim counter As clsCounter
    Dim options As frmOptions
    Set counter = New clsCounter
    counter.Add 2
    counter.Add 3
    Set options = New frmOptions
    lastResult = counter.Total & "/" & options.Caption & "/" & options.Controls.Count
    Unload options
End Sub

Public Function PasteResult() As String
    PasteResult = lastResult
End Function
```

## clsCounter (Class module)

```visual basic
' Class: clsCounter
Option Explicit

Private runningTotal As Long

Public Sub Add(ByVal amount As Long)
    runningTotal = runningTotal + amount
End Sub

Public Property Get Total() As Long
    Total = runningTotal
End Property
```

## frmOptions (UserForm)

```visual basic
' UserForm: frmOptions
Option Explicit

Private WithEvents okButton As MSForms.CommandButton

Private Sub UserForm_Initialize()
    Me.Caption = "Options"
    Set okButton = Me.Controls.Add("Forms.CommandButton.1", "okButton")
End Sub

Private Sub okButton_Click()
    Me.Hide
End Sub
```
"""


def _click(pid: int, picture: Path | None) -> str:
    args = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(live.CLICKER), "-ProcessId", str(pid),
            "-Tab", "Paste Live", "-Menu", "Exports|Month end", "-Button", "Count now", "-Click"]
    if picture is not None:
        args += ["-Picture", str(picture)]
    run = subprocess.run(args, capture_output=True, text=True, timeout=90, check=False)
    return (run.stdout + run.stderr).strip()


def _paste_twice(root, ui, monkeypatch, host: str, work: Path, hwnd: int, run) -> None:
    def ask(parent, draft, plan, changed_here):
        dialog = pd.PasteDialog(parent, draft, plan, changed_here)
        dialog.check()
        assert dialog.notes == []
        if dialog.button_row is not None:
            picture = Image.new("RGB", (64, 64), (20, 90, 220))
            picture.paste((255, 200, 40), (16, 16, 48, 48))
            dialog.icon_picker.set_icon(icon_service.make_icon(picture))
        dialog.confirm()
        return dialog.result

    monkeypatch.setattr(mw, "ask_paste", ask)
    window = mw.MainWindow(root)
    window.settings.live_reload = True
    assert window.load_path(work)
    keep = os.environ.get("VBAAE_LIVE_PICTURES")
    for page, expected in ((PAGE, "5/Options/1"), (PAGE.replace("+ amount", "+ amount * 10"), "50/Options/1")):
        monkeypatch.setattr(window.root, "clipboard_get", lambda *_a, page=page, **_k: page)
        window.paste_macro()
        assert rs.check_ribbon(window.draft) == []
        window.save()
        root.update()
        result = window._last_result
        assert result is not None and result.kind == "success", (result, ui)
        assert result.details.get("live_host") == host and result.details.get("live_reloaded") is True, result.details

        # The add-in answers again. Excel, updated in place, may still hold the first round's result.
        assert live._run_until(lambda old=expected: run("PasteResult") != old, True) is True
        live._switch_to(hwnd)
        out = _click(live._pid(hwnd), Path(keep) / f"{host}.png" if keep else None)
        assert "CLICKED" in out, out
        assert live._run_until(lambda: run("PasteResult"), expected) == expected
    with zipfile.ZipFile(work) as saved:
        assert saved.read(live.PART).decode("utf-8").count("CountNow_RibbonCallback") == 1


def test_excel_paste_a_page_while_loaded(root, ui, monkeypatch, tmp_path: Path):
    source = live.FIXTURES / "xlam" / "RealAddin.xlam"
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    import pythoncom
    import win32com.client as com

    live_pids, stop_new = live._procs()
    work = tmp_path / "LiveAddin.xlam"
    shutil.copy2(source, work)
    before = live_pids("EXCEL.EXE")
    pythoncom.CoInitialize()
    app = com.DispatchEx("Excel.Application")
    try:
        app.Visible = True
        app.Workbooks.Add()
        app.Workbooks.Open(str(work))
        excel = app
        _paste_twice(
            root, ui, monkeypatch, "Excel", work, int(app.Hwnd),
            lambda macro: excel.Run(f"'{work.name}'!modCountNow.{macro}"),
        )
    finally:
        app.DisplayAlerts = False
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("EXCEL.EXE", before)


def test_powerpoint_paste_a_page_while_loaded(root, ui, monkeypatch, tmp_path: Path):
    source = live.FIXTURES / "ppam" / "RealAddin.ppam"
    if not source.exists():
        pytest.skip("run scripts/make_office_fixtures.py")
    live_pids, stop_new = live._procs()
    before = live_pids("POWERPNT.EXE")
    if before:
        pytest.skip("PowerPoint runs one instance: close it before this test")
    import pythoncom
    import win32com.client as com
    import win32gui

    work = tmp_path / "LiveAddin.ppam"
    shutil.copy2(source, work)
    pythoncom.CoInitialize()
    app = com.DispatchEx("PowerPoint.Application")
    try:
        app.Visible = -1
        app.AutomationSecurity = 1
        app.Presentations.Add(WithWindow=-1)
        app.AddIns.Add(str(work)).Loaded = -1
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        assert hwnd, "PowerPoint's window was not found"
        powerpoint = app
        _paste_twice(
            root, ui, monkeypatch, "PowerPoint", work, hwnd,
            lambda macro: powerpoint.Run(f"{work.name}!modCountNow.{macro}"),
        )
    finally:
        for addin in list(app.AddIns):
            if Path(str(addin.FullName)) == work:
                addin.Loaded = 0
                app.AddIns.Remove(addin.Name)
        for deck in list(app.Presentations):
            deck.Saved = -1
            deck.Close()
        app.Quit()
        app = None
        pythoncom.CoUninitialize()
        stop_new("POWERPNT.EXE", before)
