"""Shared fixtures: synthetic XLAM built from the Excel-authored baked template."""

from __future__ import annotations

import re
import shutil
import time
import tkinter as tk
import traceback
import zipfile
from pathlib import Path

import pytest
import suite_record
from pyopenvba import ExcelFile, PowerPointFile
from pyopenvba.vba import VBAModuleKind

# Under `pytest -n` several workers start Tcl at once, and Windows (antivirus scanning the
# .tcl scripts) now and then lets one of them fail to read its own init.tcl/auto.tcl.
# The GUI fixtures turn any TclError from tk.Tk() into a "no display" skip, so the test
# would silently not run. Retry those startup read errors; anything else raises at once.
_TCL_STARTUP_ERROR = re.compile(r"init\.tcl|auto\.tcl|tcl_findLibrary|couldn't read file")
_tk_init = tk.Tk.__init__


def _tk_init_retrying(self, *args, **kwargs):
    for attempt in range(6):
        try:
            return _tk_init(self, *args, **kwargs)
        except tk.TclError as error:
            if attempt == 5 or not _TCL_STARTUP_ERROR.search(str(error)):
                raise
            time.sleep(0.1 * (attempt + 1))


tk.Tk.__init__ = _tk_init_retrying


def pytest_configure(config):
    suite_record.register(config)


def build_xlam(path: Path) -> Path:
    """Create a real-template XLAM with synthetic modules for round-trip tests."""
    with ExcelFile.create_new(path) as host:
        host.set_module(
            "Module1",
            'Public Const TEST_BUILD As String = "ORIGINAL"\r\n'
            "Public Sub Hello()\r\n    MsgBox TEST_BUILD\r\nEnd Sub\r\n",
        )
        host.save()
    return path


def build_xlam_with_class(path: Path, *, stream_name: str | None = None) -> Path:
    """Synthetic XLAM with Module1 plus an ordinary class OrdinaryClass."""
    with ExcelFile.create_new(path) as host:
        host.set_module(
            "Module1",
            'Public Const TEST_BUILD As String = "ORIGINAL"\r\n'
            "Public Sub Hello()\r\n    MsgBox TEST_BUILD\r\nEnd Sub\r\n",
        )
        project = host.vba_project()
        project.add_module(
            "OrdinaryClass",
            "Public X As Long\r\nPublic Sub Ping()\r\nEnd Sub\r\n",
            kind=VBAModuleKind.other,
            stream_name=stream_name,
        )
        host.save()
    return path


def excel_made_form(form):
    """``form`` as Excel makes one: its caption is the title bar's alone.

    pyOpenVBA's ``add_form`` also puts it on the form's own record, which
    Excel draws as a line of text at the top inside the form.
    """
    form.set_property("Caption", None)
    return form


def build_xlam_with_form(path: Path) -> Path:
    """Synthetic XLAM with Module1 plus UserForm EntryForm (a frame holding a textbox, a button)."""
    with ExcelFile.create_new(path) as host:
        host.set_module(
            "Module1",
            'Public Const TEST_BUILD As String = "ORIGINAL"\r\n'
            "Public Sub Hello()\r\n    EntryForm.Show\r\nEnd Sub\r\n",
        )
        form = excel_made_form(host.add_form("EntryForm", caption="Entry"))
        form.add_control("Frame", "fraMain")
        form.add_control("TextBox", "txtName", container="fraMain")
        form.add_control("CommandButton", "cmdOK")
        form.control("cmdOK").set_property("Caption", "OK")
        host.set_module("EntryForm", "Private Sub cmdOK_Click()\r\n    Unload Me\r\nEnd Sub\r\n")
        host.save()
    return path


def build_xlam_with_caption_line(path: Path) -> Path:
    """Synthetic XLAM with UserForm frmOld as earlier versions made forms: its
    caption also on its record, which Excel shows as a line inside the form."""
    build_xlam(path)
    with ExcelFile(path) as host:
        form = host.add_form("frmOld", caption="frmOld")
        form.add_control("CommandButton", "cmdGo", left=12, top=12)
        host.save()
    return path


FORM_SOURCE_HELPERS = (
    "Public Function Greeting(ByVal who As String) As String\r\n"
    '    Greeting = "Hello, " & who\r\n'
    "End Function\r\n"
)
FORM_SOURCE_CODE = (
    "Private Sub cmdOK_Click()\r\n"
    "    txtName.Value = Greeting(txtName.Value)\r\n"
    "End Sub\r\n"
)


def build_form_source(path: Path) -> Path:
    """An add-in whose UserForm EntryForm calls a public function in another module."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with ExcelFile.create_new(path) as host:
        host.vba_project().add_module("Helpers", FORM_SOURCE_HELPERS)
        form = excel_made_form(host.add_form("EntryForm", caption="Entry"))
        form.add_control("Frame", "fraMain")
        form.add_control("TextBox", "txtName", container="fraMain")
        form.add_control("CommandButton", "cmdOK", left=120, top=90)
        form.control("cmdOK").set_property("Caption", "OK")
        host.set_module("EntryForm", FORM_SOURCE_CODE)
        host.save()
    return path


def build_xlam_with_orphan_form(path: Path) -> Path:
    """Like build_xlam_with_form, plus a layout-only form ``StaleForm``: its
    designer storage is left in the project with no code module, as other
    tools sometimes leave one."""
    from unittest import mock

    import pyopenvba._host as host_mod

    build_xlam_with_form(path)
    with ExcelFile(path) as host:
        excel_made_form(host.add_form("StaleForm", caption="Stale")).add_control("CommandButton", "cmdGo")
        host.save()
    real = host_mod.form_names
    with ExcelFile(path) as host:
        host.vba_project().delete_module("StaleForm")
        # Delete only the code: keep the designer storage behind.
        with mock.patch.object(
            host_mod,
            "form_names",
            lambda cfb, root=(): [n for n in real(cfb, root=root) if n != "StaleForm"],
        ):
            host.save()
    return path


_SIG_REL = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature"


def add_signature_parts(path: Path, vba_entry: str = "xl/vbaProject.bin") -> None:
    """Lay out a (fake) VBA signature in package parts, as Office stores one."""
    folder, _, name = vba_entry.rpartition("/")
    sig_part = f"{folder}/vbaProjectSignature.bin"
    rels_part = f"{folder}/_rels/{name}.rels"
    with zipfile.ZipFile(path) as package:
        members = {info.filename: package.read(info) for info in package.infolist()}
    assert rels_part not in members
    members[sig_part] = b"\x00" * 64
    members[rels_part] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{_SIG_REL}" Target="vbaProjectSignature.bin"/>'
        "</Relationships>"
    ).encode()
    types = members["[Content_Types].xml"].decode("utf-8")
    override = (
        f'<Override PartName="/{sig_part}" '
        'ContentType="application/vnd.ms-office.vbaProjectSignature"/>'
    )
    members["[Content_Types].xml"] = types.replace("</Types>", override + "</Types>").encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for member, data in members.items():
            package.writestr(member, data)


RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabTools" label="Tools">
        <group id="grpMain" label="Main">
          <button id="btnHello" label="Say Hello" size="large" onAction="Hello" />
          <!-- <button id="btnOld" onAction="Ghost" /> -->
          <button id="btnMissing" label="Broken" onAction="NoSuchMacro" />
        </group>
        <group id="grpMenus" label="Menus">
          <menu id="mnuMore" label="More">
            <toggleButton id="tglX" label="Toggle" onAction="OnToggle" getPressed="GetToggle" />
          </menu>
        </group>
        <group id="grpEmpty" label="Empty"></group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""


def build_xlam_with_ribbon(path: Path, xml: str = RIBBON) -> Path:
    build_xlam_with_class(path)
    with zipfile.ZipFile(path, "a") as package:
        package.writestr("customUI/customUI14.xml", xml.encode("utf-8"))
    return path


def build_pptm_with_class(path: Path) -> Path:
    with PowerPointFile.create_new(path) as host:
        host.set_module(
            "Module1",
            'Public Const TEST_BUILD As String = "ORIGINAL"\r\n'
            "Public Sub Hello()\r\n    MsgBox TEST_BUILD\r\nEnd Sub\r\n",
        )
        host.vba_project().add_module(
            "OrdinaryClass",
            "Public X As Long\r\n",
            kind=VBAModuleKind.other,
        )
        host.save()
    return path


_IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

PORT_RIBBON_CODE = """Option Explicit
Private gRibbon As IRibbonUI
Public Const APP_TITLE As String = "Tools"

Public Sub OnLoadRibbon(ribbon As IRibbonUI)
    Set gRibbon = ribbon
End Sub

' Runs the report.
Public Sub RunReport(control As IRibbonControl)
    BuildReport APP_TITLE
    gRibbon.InvalidateControl "btnReport"
    gRibbon.InvalidateControl "btnOther"
    Application.OnTime Now, "AfterReport"
    Application.Run "'Source.xlam'!RibbonCode.AfterReport"
    Helpers.BuildReport "x"
End Sub

Public Sub AfterReport()
    MsgBox "done"
End Sub

Public Sub Unrelated(control As IRibbonControl)
    MsgBox "unrelated"
End Sub
"""

PORT_HELPERS = """Option Explicit
#If VBA7 Then
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
#Else
Private Declare Function GetTickCount Lib "kernel32" () As Long
#End If

Public Type ReportRow
    Name As String
    Total As Double
End Type

Public Enum ReportKind
    rkDaily = 1
    rkWeekly
End Enum

Public Sub BuildReport(title As String)
    Dim r As ReportRow
    Dim c As New Counter
    r.Name = title
    c.Bump
    Debug.Print GetTickCount, rkWeekly, ReportKind.rkDaily, Utility()
End Sub

Public Function Utility() As Long
    Utility = 42
End Function

Public Function NotNeeded() As Long
End Function
"""

PORT_COUNTER = """Private n As Long

Public Sub Bump()
    n = n + 1
End Sub
"""

PORT_SOURCE_RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="OnLoadRibbon">
  <ribbon>
    <tabs>
      <tab id="tabSrc" label="Source">
        <group id="grpReports" label="Reports">
          <button id="btnReport" label="Run Report" size="large" onAction="RunReport" image="rIdImg1" />
          <button id="btnOther" label="Other" onAction="Unrelated" imageMso="Help" />
          <menu id="mnuMore" label="More">
            <button id="btnMenuItem" label="In menu" description="A menu item" onAction="RunReport" />
          </menu>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""

_PORT_SOURCE_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    f'<Relationship Id="rIdImg1" Type="{_IMAGE_REL_TYPE}" Target="images/report.png"/>'
    "</Relationships>"
)


def _port_icon() -> bytes:
    import io

    from PIL import Image

    out = io.BytesIO()
    Image.new("RGBA", (32, 32), (0, 128, 255, 255)).save(out, "PNG")
    return out.getvalue()


PORT_ICON_PNG = _port_icon()


def build_port_source(path: Path, ribbon: str = PORT_SOURCE_RIBBON, *, powerpoint: bool = False) -> Path:
    """A source add-in for Import Button: ribbon, three modules (one a class), an icon."""
    path.parent.mkdir(parents=True, exist_ok=True)
    host_cls = PowerPointFile if powerpoint else ExcelFile
    with host_cls.create_new(path) as host:
        project = host.vba_project()
        project.add_module("RibbonCode", PORT_RIBBON_CODE.replace("\n", "\r\n"))
        project.add_module("Helpers", PORT_HELPERS.replace("\n", "\r\n"))
        project.add_module("Counter", PORT_COUNTER.replace("\n", "\r\n"), kind=VBAModuleKind.other)
        host.save()
    with zipfile.ZipFile(path, "a") as package:
        package.writestr("customUI/customUI14.xml", ribbon.encode("utf-8"))
        package.writestr("customUI/_rels/customUI14.xml.rels", _PORT_SOURCE_RELS.encode("utf-8"))
        package.writestr("customUI/images/report.png", PORT_ICON_PNG)
    return path


@pytest.fixture()
def xlam_path(tmp_path: Path) -> Path:
    return build_xlam(tmp_path / "TestAddin.xlam")


@pytest.fixture()
def work_xlam(tmp_path: Path, xlam_path: Path) -> Path:
    """A disposable copy per test."""
    dest = tmp_path / "work" / "TestAddin.xlam"
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(xlam_path, dest)
    return dest


def build_pptm(path: Path) -> Path:
    """Create a synthetic PPTM with one module for VBA round-trip tests."""
    with PowerPointFile.create_new(path) as host:
        host.set_module(
            "Module1",
            'Public Const TEST_BUILD As String = "ORIGINAL"\r\n'
            "Public Sub Hello()\r\n    MsgBox TEST_BUILD\r\nEnd Sub\r\n",
        )
        host.save()
    return path


@pytest.fixture()
def pptm_path(tmp_path: Path) -> Path:
    return build_pptm(tmp_path / "TestPresentation.pptm")


@pytest.fixture()
def work_pptm(tmp_path: Path, pptm_path: Path) -> Path:
    """A disposable copy per test."""
    dest = tmp_path / "work" / "TestPresentation.pptm"
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(pptm_path, dest)
    return dest


@pytest.fixture()
def work_xlam_with_form(tmp_path: Path) -> Path:
    return build_xlam_with_form(tmp_path / "FormAddin.xlam")


@pytest.fixture()
def work_xlam_with_orphan_form(tmp_path: Path) -> Path:
    return build_xlam_with_orphan_form(tmp_path / "OrphanFormAddin.xlam")


@pytest.fixture
def work_xlam_with_class(tmp_path: Path) -> Path:
    dest = tmp_path / "work" / "ClassAddin.xlam"
    dest.parent.mkdir(parents=True, exist_ok=True)
    return build_xlam_with_class(dest)


@pytest.fixture()
def work_pptm_with_class(tmp_path: Path) -> Path:
    dest = tmp_path / "work" / "ClassDeck.pptm"
    dest.parent.mkdir(parents=True, exist_ok=True)
    return build_pptm_with_class(dest)


@pytest.fixture()
def work_ppam_with_class(tmp_path: Path) -> Path:
    dest = tmp_path / "work" / "ClassAddin.ppam"
    dest.parent.mkdir(parents=True, exist_ok=True)
    build_pptm_with_class(dest.with_suffix(".pptm"))
    shutil.copy2(dest.with_suffix(".pptm"), dest)
    return dest


@pytest.fixture()
def work_ppam(tmp_path: Path, pptm_path: Path) -> Path:
    """A disposable PPAM-compatible copy with a real parseable VBA project."""
    dest = tmp_path / "work" / "TestAddin.ppam"
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(pptm_path, dest)
    return dest


@pytest.fixture()
def replace_package_payload():
    """Return a helper that replaces one ZIP member while preserving metadata."""

    def replace(path: Path, member: str, replacement: bytes) -> None:
        temp = path.with_suffix(".malformed" + path.suffix)
        with zipfile.ZipFile(path) as src, zipfile.ZipFile(temp, "w") as dst:
            for info in src.infolist():
                data = replacement if info.filename == member else src.read(info.filename)
                dst.writestr(info, data)
            dst.comment = src.comment
        temp.replace(path)

    return replace


@pytest.fixture(autouse=True)
def _own_session_root(tmp_path, monkeypatch):
    """Each test gets its own sessions/settings folder, so tests can run in parallel (pytest -n).

    Fixtures that set VBAAE_SESSION_ROOT themselves run later and win.
    """
    monkeypatch.setenv("VBAAE_SESSION_ROOT", str(tmp_path / "sessions"))


@pytest.fixture(autouse=True)
def _office_not_running(request, monkeypatch):
    """Excel/PowerPoint open on the developer's desktop must not block test saves.

    Tests that want "Office running" set `save_service.process_probe` or patch
    `probe_host_process` themselves; `live` tests see the real processes.
    """
    if request.node.get_closest_marker("live"):
        return
    from vba_addin_editor.platform import windows_processes as wp

    monkeypatch.setattr(wp, "running_process_names", lambda: set())


@pytest.fixture(autouse=True)
def _no_live_office(monkeypatch):
    """Tests never reach the user's running Office; live-reload tests opt back in."""
    from vba_addin_editor.platform import office_live

    def locate(path):
        return office_live.LiveState(office_live.host_of(path), loaded=False, error="off in tests")

    monkeypatch.setattr(office_live, "locate", locate)
    monkeypatch.setattr(office_live, "user_in_excel", lambda: False)  # whatever is on this desktop


@pytest.fixture(autouse=True)
def _no_icon_reading(request, monkeypatch):
    """No test starts the hidden Excel that reads Office's icons, except a ``live`` one.

    A store given a ``reader`` of its own uses that.
    """
    if request.node.get_closest_marker("live"):
        return
    from vba_addin_editor.services.icon_store import IconStore

    request_icons = IconStore.request
    monkeypatch.setattr(
        IconStore, "request",
        lambda self, names, edges: self._reader is not None and request_icons(self, names, edges),
    )


@pytest.fixture(autouse=True)
def _no_hidden_errors(request, monkeypatch):
    """An error in a click, key or timer fails the test: Tk itself would only print it.

    The save's head start (speculative stager) also runs as in the program, up to its thread.
    Mark a test ``real_stager`` to have the thread too.
    """
    from vba_addin_editor.services import speculative_stager as sps
    from vba_addin_editor.ui import main_window as mw

    errors: list[str] = []

    def note(exc) -> None:
        errors.append("".join(traceback.format_exception(type(exc), exc, exc.__traceback__)))

    monkeypatch.setattr(mw.MainWindow, "_on_callback_error", lambda self, kind, exc, trace: note(exc))
    monkeypatch.setattr(mw.MainWindow, "_log_unexpected", lambda self, doing, exc: note(exc))
    if not request.node.get_closest_marker("real_stager"):

        class KeyOnly(sps.SpeculativeStager):
            def stage(self, draft, save_service) -> None:
                sps.draft_state_key(sps._clone_draft_for_staging(draft))

        monkeypatch.setattr(mw, "SpeculativeStager", KeyOnly)
    yield errors
    assert not errors, "errors the user would not have seen:\n" + "\n".join(errors)


@pytest.fixture(autouse=True)
def _no_modal_review(monkeypatch):
    """A test that reaches the review dialog without patching main_window.ask_review fails, not hangs."""
    from vba_addin_editor.ui import review_dialog

    def refuse(self):
        self.win.destroy()
        raise AssertionError("patch vba_addin_editor.ui.main_window.ask_review in GUI tests")

    monkeypatch.setattr(review_dialog.ReviewDialog, "wait", refuse)
