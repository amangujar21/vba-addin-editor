"""Updating a loaded add-in in place: what is planned, and how a save carries it out.

Excel itself is only in ``tests/integration/test_live_reload_office.py``.
"""

from __future__ import annotations

import io
import os
import re
import threading
import zipfile
from dataclasses import replace
from pathlib import Path

import pytest
from conftest import PORT_ICON_PNG, build_xlam_with_ribbon
from helpers import make_service

from vba_addin_editor.adapters import pyopenvba_adapter as pa
from vba_addin_editor.adapters.xml_codec import validate_xml_bytes
from vba_addin_editor.domain.changes import compute_changes
from vba_addin_editor.domain.document import (
    LibraryReference,
    ModuleDisplayKind,
    ModuleDraft,
    new_module_id,
)
from vba_addin_editor.platform import office_live as ol
from vba_addin_editor.services import form_service, icon_service
from vba_addin_editor.services import live_patch as lp
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.live_primer import FAILED, READY, SKIPPED, LivePrimer

NS = 'xmlns="http://schemas.microsoft.com/office/2009/07/customui"'
RIBBON = (
    f'<customUI {NS} onLoad="Loaded"><!-- <tab id="no"/> --><ribbon><tabs>'
    '<tab id="t" label="T"><group id="g" getVisible="V"><button id="a" image="pic" onAction="M.A"/></group></tab>'
    "<tab id = 'u'><group id=\"h\"><button id=\"b\" onAction='Other.xlam!Go'/></group></tab>"
    '<tab idMso="TabHome"><group id="k"><button id="c" onAction=""/></group></tab></tabs>'
    '<contextualTabs><tabSet idMso="TabSetTableToolsExcel"><tab id="ctx"/></tabSet></contextualTabs></ribbon>'
    '<backstage><tab id="bt" label="B"/></backstage></customUI>'
)


NEW = '<button id="n" label="N" onAction="Hi"/>'


# -- ribbon ---------------------------------------------------------------------


def test_the_overlay_ribbon_calls_the_add_in_and_shares_its_tabs():
    out = lp.overlay_ribbon(RIBBON, "R&D's.xlam", "urn:x")
    assert not validate_xml_bytes(out.encode(), part_path="customUI/customUI14.xml")
    book = "'R&amp;D''s.xlam'!"
    for text in (f'onLoad="{book}Loaded"', f'getVisible="{book}V"', f'onAction="{book}M.A"'):
        assert text in out
    assert '<tab idQ="vbaaelive:t"' in out and "<tab idQ='vbaaelive:u'" in out
    # Not tabs of their own on the ribbon, already tied to a book, or no callback at all.
    for text in ('<tab id="ctx"/>', '<tab id="bt"', "'Other.xlam!Go'", 'onAction=""', '<!-- <tab id="no"/> -->',
                 '<group id="g"', '<button id="a" image="pic"'):
        assert text in out
    # Order and content are the user's own: nothing else is different.
    assert [e.name for e in rs.element_tree(out)] == [e.name for e in rs.element_tree(RIBBON)]


def test_tabs_keep_their_ids_for_code_that_activates_them():
    out = lp.overlay_ribbon(RIBBON, "A.xlam", "urn:x", own_tab_ids=True)
    assert '<tab id="t"' in out and "idQ" not in out


def test_the_overlay_carries_the_icons(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    part = ss.add_starter_ribbon(draft, ss.StarterRibbonSpec("Tab", "Group"))
    assert part.text is not None
    part.text = part.text.replace("</group>", NEW + "</group>") if "</group>" in part.text else re.sub(
        r"<group ([^>]*)/>", rf"<group \1>{NEW}</group>", part.text)
    start = next(e.start for e in rs.element_tree(part.text) if e.attr("id") == "n")
    image = icon_service.set_custom_icon(draft, part.path, start, icon_service.IconImage(PORT_ICON_PNG, 16, ""))
    service = make_service(process_probe=lambda p: True)
    result, swap = _save(service, draft, work_xlam)
    assert result.kind == "success" and swap.calls == ["unload", "prime"], result
    assert swap.overlay is not None
    with zipfile.ZipFile(io.BytesIO(swap.overlay)) as zf, zipfile.ZipFile(work_xlam) as saved:
        for name in zf.namelist():
            if name != image:
                assert not validate_xml_bytes(zf.read(name), part_path=name), name
        assert zf.read(image) == PORT_ICON_PNG == saved.read(image)
        assert f'PartName="/{image}" ContentType="image/png"' in zf.read("[Content_Types].xml").decode()
        assert not any("vbaProject" in n for n in zf.namelist())


# -- planning a save -------------------------------------------------------------


@pytest.fixture
def ribbon_xlam(tmp_path: Path) -> Path:
    path = tmp_path / "Live.xlam"
    build_xlam_with_ribbon(path)
    # Linked from the package root, as Excel needs it to see it.
    package = path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(package)) as zf:
        rels = zf.read("_rels/.rels").decode()
    link = f'<Relationship Id="rIdUi" Type="{lp._REL_2010}" Target="customUI/customUI14.xml"/></Relationships>'
    rels = rels.replace("</Relationships>", link)
    path.write_bytes(make_service().package_adapter.build_package(package, {"_rels/.rels": rels.encode()}))
    return path


def _open(path: Path):
    draft = DocumentService().open(path)
    ribbon = lp.effective_ribbon(draft)
    assert ribbon is not None and ribbon.text is not None
    return draft, ribbon


def _add_module(draft, name: str = "Extra", body: str = "Option Explicit\n\nPublic Sub Hi()\nEnd Sub\n") -> None:
    draft.modules.append(ModuleDraft(
        id=new_module_id(), origin_name=None, current_name=name, body=body,
        kind=ModuleDisplayKind.STANDARD, pyopenvba_kind="standard", is_new=True, is_deleted=False,
        destructive_ops_safe=True, can_delete=True, can_rename=True, project_item_kind="standard"))


def _plan(draft, session=None, **kw):
    session = session or lp.LiveSession("tok", draft.baseline.file_fingerprint.sha256, **kw)
    return lp.plan_patch(draft, compute_changes(draft), session, draft.baseline.package_bytes)


@pytest.mark.parametrize(
    ("code", "reloads"),
    [
        ("Sub S()\n    ThisWorkbook.Save\nEnd Sub", True),
        ("Sub S()\n    With ThisWorkbook ' me\n        .Save\n    End With\nEnd Sub", True),
        ("Sub S()\n    Set wb = ThisWorkbook\n    wb.SaveAs x\nEnd Sub", True),
        ("Sub S()\n    Workbooks( ThisWorkbook.Name ).Save\nEnd Sub", True),
        ("Sub S()\n    ActiveWorkbook.Save\n    With wb\n        .Save\n    End With\nEnd Sub", False),
        ("Sub S()\n    x = ThisWorkbook.Saved ' ThisWorkbook.Save\n    ThisWorkbook.SaveCopyAs y\nEnd Sub", False),
        ("Sub Auto_Open()\nEnd Sub", False),
        ('Sub S()\n    r.ActivateTab "t"\nEnd Sub', False),
    ],
)
def test_only_an_add_in_that_saves_itself_is_reloaded_for_its_code(work_xlam: Path, code: str, reloads: bool):
    draft = DocumentService().open(work_xlam)
    _add_module(draft, body=code + "\n")
    assert (_plan(draft) is None) is reloads


def test_load_time_code_of_the_workbook_runs_again(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    book = draft.find_current("ThisWorkbook")
    assert book is not None
    book.body += "\nPrivate Sub Workbook_Open()\nEnd Sub\n"
    patch = _plan(draft)
    assert patch is not None and patch.changes_code
    assert patch.open == {"thisworkbook"} and not patch.before_close  # it had none to run


def test_a_file_other_than_the_loaded_one_is_reloaded(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    _add_module(draft)
    assert lp.plan_patch(draft, compute_changes(draft), None, b"") is None
    assert _plan(draft, lp.LiveSession("tok", "0" * 64)) is None


def test_renames_deletions_and_references_go_in_place(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    module = draft.find_current("Module1")
    assert module is not None
    module.current_name = "Renamed"
    draft.added_references.append(LibraryReference("Scripting", "{420B2830-E718-11CF-893D-00A0C9054228}"))
    patch = _plan(draft)
    assert patch is not None and patch.renamed == (("Module1", "Renamed"),) and not patch.modules
    assert [r.name for r in patch.references] == ["Scripting"]
    module.current_name, module.is_deleted = "Module1", True
    patch = _plan(draft)
    assert patch is not None and patch.removed == ("Module1",) and not patch.renamed


def test_hidden_attributes_go_through_an_import(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    module = draft.find_current("Module1")
    assert module is not None
    attribute = 'Attribute X.VB_Description = "d"\n'
    module.body += "\nPublic Sub X()\n" + attribute + "End Sub\n"
    patch = _plan(draft)
    assert patch is not None
    (change,) = patch.modules
    assert change.suffix == ".bas" and change.source is not None
    assert change.source.startswith(b'Attribute VB_Name = "Module1"\r\n')
    assert attribute.strip().encode() in change.source and "Attribute" not in change.new
    # The one VBA keeps for a WithEvents variable is its own business.
    module.body = (module.original_body or "") + "\nAttribute App.VB_VarHelpID = -1\nPublic Y As Long\n"
    patch = _plan(draft)
    assert patch is not None and patch.modules[0].source is None and "HelpID" not in patch.modules[0].new
    # The workbook's own module cannot be imported.
    book = draft.find_current("ThisWorkbook")
    assert book is not None
    book.body += attribute
    assert _plan(draft) is None


def test_forms_and_classes_are_imported_as_the_vba_editor_exports_them(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    form = form_service.add_blank_form(draft, "frmNew", "Hello")
    _add_module(draft, "clsNew")
    draft.modules[-1].kind, draft.modules[-1].project_item_kind = ModuleDisplayKind.CLASS, "class"
    draft.modules[-1].pyopenvba_kind = "other"
    draft.modules[-1].hidden_header = 'Attribute VB_Name = "Old"\nAttribute VB_PredeclaredId = True'
    patch = _plan(draft)
    assert patch is not None
    by_name = {m.name: m for m in patch.modules}
    cls = (by_name["clsNew"].source or b"").decode()
    assert cls.startswith("VERSION 1.0 CLASS\r\n") and "VB_PredeclaredId = True" in cls and '"Old"' not in cls
    frm = (by_name["frmNew"].source or b"").decode()
    head, _sep, rest = frm.partition("\r\nEnd\r\n")
    assert " frmNew" in head and head.endswith('OleObjectBlob   =   "frmNew.frx":0000')
    assert "TypeInfoVer" not in head and rest.startswith('Attribute VB_Name = "frmNew"') and "VB_Base" not in rest
    frx = by_name["frmNew"].binary
    assert frx is not None and frx[:2] == b"LB" and int.from_bytes(frx[4:8], "little") == len(frx) - 24
    from pyopenvba.cfb import CFB

    assert form.form_storage is not None
    held = pa._read_storage(CFB.from_bytes(frx[24:]), [])
    assert held.streams == form.form_storage.streams


def test_parts_other_than_the_ribbon_and_copied_sheets_are_reloaded(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    part = next(p for p in draft.xml_parts if p.path == "xl/workbook.xml")
    assert part.text is not None
    part.text += "\n"
    assert _plan(draft) is None
    part.text = part.original_text
    _add_module(draft, "Sheet9")
    draft.modules[-1].kind, draft.modules[-1].project_item_kind = ModuleDisplayKind.AMBIGUOUS, "document"
    assert _plan(draft) is None


def test_the_ribbon_is_loaded_again_when_changed_code_loses_its_hold_on_it(ribbon_xlam: Path):
    draft, ribbon = _open(ribbon_xlam)
    _add_module(draft)
    patch = _plan(draft, overlay=4)
    callbacks = re.search(r'(onLoad|get[A-Z]\w*)="', ribbon.text or "")
    assert patch is not None and patch.keep_overlay is (callbacks is None)
    baseline = draft.baseline.package_bytes
    assert baseline is not None
    ribbon.text = (ribbon.text or "").replace("<customUI ", '<customUI onLoad="Ready" ', 1)
    built = make_service().package_adapter.build_package(baseline, {ribbon.path: ribbon.text.encode()})
    ribbon.original_text = ribbon.text  # saved like that before
    session = lp.LiveSession("tok", draft.baseline.file_fingerprint.sha256, 4)
    patch = lp.plan_patch(draft, compute_changes(draft), session, built)
    assert patch is not None and not patch.keep_overlay and patch.overlay_number == 5
    # Pinned to Excel's own toolbar, it shows its own ribbon, which only a reload renews.
    assert lp.plan_patch(draft, compute_changes(draft), replace(session, own_ribbon=True), built) is None


# -- the save --------------------------------------------------------------------


class PatchSwap:
    """An Excel that can be updated in place; records what the pipeline asked."""

    label = "Excel"

    def __init__(self, path: Path, *, patch_error: bool = False, patchable: bool = True) -> None:
        self.path, self.patch_error, self.patchable = path, patch_error, patchable
        self.calls: list[str] = []
        self.primed = False
        self.discard_unsaved = False
        self.patches: list[lp.LivePatch] = []
        self.on_disk_at_patch = b""
        self.overlay: bytes | None = None
        self.package = b""

    def unload(self) -> bool:
        self.calls.append("unload")
        return True

    def reload(self, token=None, package=None, overlay=None) -> None:
        self.calls.append("prime" if token else "reload")
        self.overlay, self.package = overlay, package.read_bytes() if package else b""
        self.primed = token is not None

    def can_patch(self, token: str) -> bool:
        return self.patchable

    def apply_patch(self, patch: lp.LivePatch) -> None:
        self.calls.append("patch")
        self.patches.append(patch)
        self.on_disk_at_patch = self.path.read_bytes()
        if self.patch_error:
            raise ol.LiveHostError("Excel refused")


def _save(service, draft, path, **kw):
    swap = PatchSwap(path, **kw)
    return service.save_addin(draft, swap=swap), swap


def test_first_added_macro_primes_and_the_next_is_applied_in_place(work_xlam: Path):
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    result, swap = _save(service, draft, work_xlam)
    assert result.kind == "success" and swap.calls == ["unload", "prime"]
    assert result.details["live_primed"] is True

    _add_module(draft, "Two")
    module = draft.find_current("One")
    assert module is not None
    module.body += "\nPublic Sub More()\nEnd Sub\n"
    result, swap = _save(service, draft, work_xlam)
    assert result.kind == "success" and swap.calls == ["patch"]
    assert result.details["live_in_place"] is True and result.details["live_reloaded"] is True
    assert {(p.name, p.old is None) for p in swap.patches[0].modules} == {("One", False), ("Two", True)}
    # The file was committed first, and the draft now sits on it.
    assert swap.on_disk_at_patch == work_xlam.read_bytes() == draft.baseline.package_bytes
    assert not draft.is_dirty()
    assert service.live_sessions[work_xlam].sha256 == draft.baseline.file_fingerprint.sha256


def test_excel_refusing_the_patch_falls_back_to_a_reload(work_xlam: Path):
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    _save(service, draft, work_xlam)
    _add_module(draft, "Two")
    result, swap = _save(service, draft, work_xlam, patch_error=True)
    assert result.kind == "success" and swap.calls == ["patch", "unload", "reload"]
    assert swap.discard_unsaved  # only the half-made patch is lost
    assert result.details["live_reloaded"] is True and "live_in_place" not in result.details
    assert work_xlam not in service.live_sessions


def test_add_in_closed_or_edited_in_excel_since_is_reloaded(work_xlam: Path):
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    _save(service, draft, work_xlam)
    _add_module(draft, "Two")
    result, swap = _save(service, draft, work_xlam, patchable=False)
    assert result.kind == "success" and swap.calls == ["unload", "prime"]


def test_a_save_that_cannot_go_in_place_does_not_pay_for_priming(work_xlam: Path):
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work_xlam)
    module = draft.find_current("Module1")
    assert module is not None
    module.body += "\nSub Keep()\n    ThisWorkbook.Save\nEnd Sub\n"
    result, swap = _save(service, draft, work_xlam)
    assert result.kind == "success", result
    assert swap.calls == ["unload", "reload"] and not service.live_sessions


def test_every_ribbon_change_is_the_next_overlay(ribbon_xlam: Path):
    service = make_service(process_probe=lambda p: True)
    draft, ribbon = _open(ribbon_xlam)
    path = ribbon.path

    def shown(package: bytes | None) -> str:
        assert package is not None
        with zipfile.ZipFile(io.BytesIO(package)) as zf:
            return zf.read(path).decode()

    def change(old: str, new: str):
        part = lp.effective_ribbon(draft)
        assert part is not None and part.text is not None and old in part.text
        part.text = part.text.replace(old, new, 1)
        return _save(service, draft, ribbon_xlam)

    group = '<group id="grpMain" label="Main">'
    result, swap = change(group, group + '<button id="one" label="One"/>')
    assert result.kind == "success" and swap.calls == ["unload", "prime"]
    assert 'id="one"' in shown(swap.overlay)
    with zipfile.ZipFile(io.BytesIO(swap.package)) as copy, zipfile.ZipFile(ribbon_xlam) as saved:
        assert lp.HIDDEN in copy.read(path).decode() and 'id="one"' in copy.read(path).decode()
        assert all(copy.read(n) == saved.read(n) for n in saved.namelist() if n != path)
    assert [p.name for p in ribbon_xlam.parent.iterdir() if ".vbaae-live" in p.name] == []
    numbers = []
    for old, new in (('label="One"', 'label="Uno"'), (group, '<group id="grpMain" label="Other">'),
                     ('<button id="one" label="Uno"/>', "")):
        result, swap = change(old, new)
        assert result.kind == "success" and swap.calls == ["patch"]
        patch = swap.patches[0]
        assert new in shown(patch.overlay) and not patch.changes_code
        numbers.append(patch.overlay_number)
    assert numbers == [2, 3, 4] and 'id="one"' not in shown(patch.overlay)
    with zipfile.ZipFile(ribbon_xlam) as zf:
        assert b"vbaaelive" not in zf.read(path)  # never in the user's file


# -- the primed load and the patch, against a stand-in Excel ----------------------


class _Code:
    def __init__(self, text: str = "") -> None:
        self.text = text.split("\n") if text else []
        self.deleted = 0

    @property
    def CountOfLines(self) -> int:
        return len(self.text)

    def Lines(self, start: int, count: int) -> str:
        return "\r\n".join(self.text[start - 1 : start - 1 + count])

    def DeleteLines(self, start: int, count: int) -> None:
        self.deleted += count
        del self.text[start - 1 : start - 1 + count]

    def InsertLines(self, start: int, text: str) -> None:
        self.text[start - 1 : start - 1] = text.split("\r\n")


class _Project:
    def __init__(self, **modules: str) -> None:
        self.items = {k: type("C", (), {"Name": k, "CodeModule": _Code(v)})() for k, v in modules.items()}
        self.VBComponents = self

    def Item(self, name: str):  # by its current name, as VBA finds it
        return next(c for c in self.items.values() if c.Name == name)

    def Remove(self, component) -> None:
        self.items = {k: c for k, c in self.items.items() if c is not component}

    def Import(self, file: str):
        text = Path(file).read_bytes().decode("mbcs").replace("\r\n", "\n")
        name = re.search(r'VB_Name = "(\w+)"', text)
        assert name is not None and all(c.Name != name[1] for c in self.items.values())
        code = "\n".join(line for line in text.split("\n") if not line.startswith("Attribute "))
        made = type("C", (), {"Name": name[1], "CodeModule": _Code("\n" + code)})()  # a form's blank line
        self.items[f"new {name[1]}"] = made
        return made


def test_patch_touches_only_the_lines_that_differ():
    old = "Sub A()\n    x = 1\nEnd Sub\nSub B()\nEnd Sub\n"
    # VBA changed the case and has a blank line the editor does not show.
    project = _Project(M="\nSub a()\n    X = 1\nEnd Sub\nSub B()\nEnd Sub")
    ol._patch_module(project, lp.ModulePatch("M", old, old.replace("Sub B()", "Sub C()\nEnd Sub\nSub B()")))
    code = project.Item("M").CodeModule
    assert code.deleted == 0
    assert code.text == ["", "Sub a()", "    X = 1", "End Sub", "Sub C()", "End Sub", "Sub B()", "End Sub"]


def test_module_that_is_not_as_expected_is_replaced_whole():
    project = _Project(M="Sub Other()\nEnd Sub")
    ol._patch_module(project, lp.ModulePatch("M", "Sub A()\nEnd Sub\n", "Sub B()\nEnd Sub\n"))
    assert project.Item("M").CodeModule.text == ["Sub B()", "End Sub"]


def test_an_imported_module_has_exactly_its_own_code():
    project = _Project(N="Sub Old()\nEnd Sub")
    code = "Option Explicit\nSub A()\nEnd Sub\n"
    source = b'Attribute VB_Name = "N"\r\n' + code.replace("\n", "\r\n").encode()
    ol._patch_module(project, lp.ModulePatch("N", "Sub Old()\nEnd Sub", code, source, ".bas"))
    assert len(project.items) == 1
    assert ol._lines("\n".join(project.Item("N").CodeModule.text)) == ["Option Explicit", "Sub A()", "End Sub"]
    with pytest.raises(ol.LiveHostError):
        ol._patch_module(project, lp.ModulePatch("P", None, "Sub Z()\nEnd Sub", source.replace(b'"N"', b'"P"'), ".bas"))


def test_two_modules_can_swap_names():
    project = _Project(A="' a", B="' b")
    ol._rename_modules(project, (("A", "B"), ("B", "A")))
    assert project.Item("A").CodeModule.text == ["' b"] and project.Item("B").CodeModule.text == ["' a"]


@pytest.mark.parametrize("opens", [True, False])
def test_primed_load_leaves_the_very_same_file_in_place(monkeypatch, tmp_path: Path, opens: bool):
    path, package = tmp_path / "A.xlam", tmp_path / "shared.tmp"
    path.write_bytes(b"saved")
    package.write_bytes(b"shared ids")
    identity = os.stat(path).st_ino
    seen: list[bytes] = []
    swap = ol.HostSwap(path)
    swap.unloaded = swap.can_prime = True

    def fake_open(*, read_only: bool = False, token: str | None = None, overlay: bytes | None = None) -> None:
        seen.append(path.read_bytes())
        if read_only and not opens:
            raise ol.LiveHostError("no")
        swap.primed = token is not None

    monkeypatch.setattr(swap, "_reload_excel", fake_open)
    swap.reload("tok", package, b"overlay")
    assert seen == ([b"shared ids"] if opens else [b"shared ids", b"saved"])
    assert swap.primed is opens
    assert path.read_bytes() == b"saved" and os.stat(path).st_ino == identity
    assert sorted(p.name for p in tmp_path.iterdir()) == ["A.xlam"]


# -- getting ready while the user edits ---------------------------------------------


class PrimeSwap(PatchSwap):
    refusal: str | None = None
    reload_error: str | None = None
    gate: threading.Event | None = None

    def __enter__(self):
        return self

    def __exit__(self, *_exc) -> None:
        self.calls.append("exit")

    def prime_refusal(self) -> str | None:
        return self.refusal

    def reload(self, token=None, package=None, overlay=None) -> None:
        if self.gate is not None:
            assert self.gate.wait(10)
        if self.reload_error:
            raise ol.LiveHostError(self.reload_error)
        super().reload(token, package, overlay)


def _prime(draft, service, **attrs):
    made: list[PrimeSwap] = []

    def factory(path):
        swap = PrimeSwap(path)
        for name, value in attrs.items():
            setattr(swap, name, value)
        made.append(swap)
        return swap

    primer = LivePrimer(swap_factory=factory)
    started = primer.start(draft, service)
    return primer, made, started


def test_primed_while_editing_so_even_the_first_save_goes_in_place(work_xlam: Path):
    before = work_xlam.read_bytes()
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    primer, made, started = _prime(draft, service)
    primer.settle()
    assert started and primer.state == READY
    assert made[0].calls == ["unload", "prime", "exit"]
    assert work_xlam.read_bytes() == before and draft.is_dirty()  # nothing was saved
    result, swap = _save(service, draft, work_xlam)
    assert result.kind == "success" and swap.calls == ["patch"]
    assert [p.name for p in swap.patches[0].modules] == ["One"]


def test_priming_loads_the_file_as_it_is_not_the_draft(ribbon_xlam: Path):
    draft, ribbon = _open(ribbon_xlam)
    assert ribbon.text is not None
    ribbon.text = ribbon.text.replace('<group id="grpEmpty" label="Empty">', '<group id="grpEmpty" label="Empty">' + NEW)
    baseline = draft.baseline.package_bytes
    assert baseline is not None
    adapter = make_service().package_adapter
    plan = lp.plan_prime(draft, compute_changes(draft), baseline, adapter)
    assert plan is not None and plan.package is not None and plan.overlay is not None
    for package in (plan.package, plan.overlay):
        with zipfile.ZipFile(io.BytesIO(package)) as zf:
            assert b'id="n"' not in zf.read(ribbon.path)
    # A pinned button the hidden ribbon cannot have: it keeps its ribbon, and only code is worth it.
    ribbon.text = ribbon.text.replace("</ribbon>", '<contextualTabs><tabSet idMso="TabSetTableToolsExcel">'
                                      '<tab id="ctx"/></tabSet></contextualTabs></ribbon>')
    built = adapter.build_package(baseline, {ribbon.path: ribbon.text.encode()})
    pins = frozenset({"ctx"})
    assert lp.plan_prime(draft, compute_changes(draft), built, adapter, pins=pins) is None
    ribbon.text = ribbon.original_text
    _add_module(draft)
    plan = lp.plan_prime(draft, compute_changes(draft), built, adapter, pins=pins)
    assert plan is not None and plan.own_ribbon and plan.package is None and plan.overlay is None


def test_only_ribbon_controls_count_as_pinned(monkeypatch, tmp_path: Path):
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    file = tmp_path / "Microsoft" / "Office" / "Excel.officeUI"
    file.parent.mkdir(parents=True)
    add_in = Path(r"C:\AddIns\R&D Tools.xlam")
    assert not ol.pinned_controls(add_in)
    file.write_text(
        '<mso:customUI xmlns:x1="http://schemas.microsoft.com/office/2009/07/customui/macro" '
        r'xmlns:x2="C:\AddIns\R&amp;D Tools.xlam"><mso:control idQ="mso:FileSave"/><mso:control idQ="x2:b1"/>'
        r'<mso:button idQ="x1:R&amp;D Tools.xlam_Go_1" onAction="C:\AddIns\R&amp;D Tools.xlam!Go"/></mso:customUI>',
        encoding="utf-8",
    )
    assert ol.pinned_controls(add_in) == {"b1"}
    assert not ol.pinned_controls(Path(r"C:\AddIns\Tools.xlam"))


def test_the_primed_copy_keeps_every_button_in_a_hidden_ribbon():
    own = RIBBON.replace("<contextualTabs>", '<contextualTabs id="gone">').replace(
        '<tab idMso="TabHome">', '<tab idMso="TabHome" label="Mine"><group idMso="GroupFont" visible="false"/>')
    out = lp.hidden_ribbon(own)
    assert out is not None and not validate_xml_bytes(out.encode(), part_path="customUI/customUI14.xml")
    shown = {e.attr("id") or e.attr("idMso"): e for e in rs.element_tree(out)}
    assert shown.keys() >= {"t", "g", "a", "u", "h", "b", "TabHome", "k", "c"}
    assert all(shown[i].attr("visible") == "false" for i in ("t", "u", "k"))
    assert shown["TabHome"].attr("visible") is None and shown["TabHome"].attr("label") is None
    assert not {"ctx", "bt", "GroupFont"} & shown.keys() and "onLoad" not in out
    assert 'onAction="M.A"' in out  # its own macros, by their own names
    only_shared = f'<customUI {NS} xmlns:x="u"><ribbon><tabs><tab idQ="x:t"/></tabs></ribbon></customUI>'
    assert lp.hidden_ribbon(only_shared) is None


def test_a_changed_pinned_button_is_caught_up_with_in_the_background(ribbon_xlam: Path):
    draft, ribbon = _open(ribbon_xlam)
    assert ribbon.text is not None and ribbon.original_text is not None
    pin = next(e for e in rs.element_tree(ribbon.text) if e.name == "button" and e.attr("id"))
    pins = frozenset({pin.attr("id") or ""})
    built = draft.baseline.package_bytes
    assert built is not None
    session = lp.LiveSession("tok", draft.baseline.file_fingerprint.sha256, 1)

    def plan(text: str, held: lp.LiveSession = session):
        ribbon.text = text
        patch = lp.plan_patch(draft, compute_changes(draft), held, built, pins)
        assert patch is not None and patch.overlay is not None
        return patch

    before = ribbon.original_text
    other = before.replace('<group id="grpEmpty"', '<group id="grpNew"/><group id="grpEmpty"')
    assert other != before and not plan(other).stale_pins
    assert plan(before[: pin.start] + before[pin.end :]).stale_pins
    assert plan(other, replace(session, stale_pins=True)).stale_pins  # until Excel loads it again
    # The next pause in editing does that, though the add-in could be updated as it is.
    service = make_service()
    service.live_sessions[ribbon_xlam] = replace(session, stale_pins=True)
    primer, made, _ = _prime(draft, service)
    primer.settle()
    assert primer.state == READY and made[0].calls == ["unload", "prime", "exit"]
    assert not service.live_sessions[ribbon_xlam].stale_pins


def test_priming_waits_for_the_user_and_is_not_forced_on_excel(work_xlam: Path):
    service = make_service()
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    primer, made, _ = _prime(draft, service, refusal=ol.NOT_NOW)
    primer.settle()
    assert primer.state == SKIPPED and made[0].calls == ["exit"]
    assert primer.start(draft, service)  # tried again at the next pause
    primer.settle()
    primer, made, _ = _prime(draft, service, refusal=ol.NEVER)
    primer.settle()
    assert primer.state == SKIPPED and not primer.start(draft, service)
    assert not service.live_sessions


def test_priming_leaves_a_file_changed_by_someone_else_alone(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    work_xlam.write_bytes(work_xlam.read_bytes() + b"x")
    primer, made, _ = _prime(draft, make_service())
    primer.settle()
    assert primer.state == SKIPPED and made[0].calls == ["exit"]


def test_excel_not_loading_it_again_is_reported(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    primer, _made, _ = _prime(draft, make_service(), reload_error="Excel is no longer running.")
    primer.settle()
    assert primer.state == FAILED and "no longer running" in (primer.error or "")


def test_powerpoint_add_ins_are_not_primed(work_xlam: Path):
    """PowerPoint reloads one in a tenth of a second."""
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    draft.baseline = replace(draft.baseline, path=work_xlam.with_suffix(".ppam"))
    assert _prime(draft, make_service())[2] is False


def test_an_interrupted_priming_is_undone_on_open(ribbon_xlam: Path):
    draft, _ribbon = _open(ribbon_xlam)
    saved = ribbon_xlam.read_bytes()
    _add_module(draft)
    plan = lp.plan_prime(draft, compute_changes(draft), saved, make_service().package_adapter)
    assert plan is not None and plan.package is not None
    old = ribbon_xlam.with_name(f".{ribbon_xlam.stem}.vbaae-live-hold-20200101T000000Z-abcdef.xlam")
    now = ol.paths.sibling_temp_path(ribbon_xlam, kind="live-hold")
    for hold, restored in ((now, False), (old, True)):  # a fresh one may be another window's
        ribbon_xlam.write_bytes(plan.package)
        hold.write_bytes(saved)
        assert ol.recover_held(ribbon_xlam) is restored
        assert (ribbon_xlam.read_bytes() == saved) is restored
    assert not old.exists()
    # The user's own newer file is never replaced by a left-over.
    old.write_bytes(b"left over")
    assert ol.recover_held(ribbon_xlam) is False and ribbon_xlam.read_bytes() == saved


def test_an_add_in_with_load_time_code_is_not_loaded_again_just_for_being_opened(ribbon_xlam: Path):
    draft, ribbon = _open(ribbon_xlam)
    ribbon.text = re.sub(r'\sonLoad="[^"]*"', "", ribbon.text or "")
    assert not lp.runs_code_at_load(draft)
    # Opened and not edited yet, it can be made ready.
    assert ribbon.is_dirty() or lp.plan_prime(
        draft, compute_changes(draft), draft.baseline.package_bytes or b"", make_service().package_adapter
    ) is not None
    plain = ribbon.text
    ribbon.text = plain.replace("<customUI ", '<customUI onLoad="L" ', 1)
    assert lp.runs_code_at_load(draft)
    ribbon.text = plain
    _add_module(draft, body="Sub Auto_Open()\nEnd Sub\n")
    assert lp.runs_code_at_load(draft)


def test_excel_is_left_alone_while_the_user_is_in_it(work_xlam: Path, monkeypatch):
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    monkeypatch.setattr(ol, "user_in_excel", lambda: True)
    primer, made, _started = _prime(draft, service)
    primer.settle()
    assert primer.state == SKIPPED and made == []


def test_a_refused_priming_leaves_no_copy_behind(ribbon_xlam: Path):
    service = make_service(process_probe=lambda p: True)
    primer, made, _started = _prime(DocumentService().open(ribbon_xlam), service, refusal=ol.NOT_NOW)
    primer.settle()
    assert primer.state == SKIPPED and "unload" not in made[0].calls
    assert [p.name for p in ribbon_xlam.parent.iterdir() if "vbaae" in p.name] == []


def test_what_excel_has_loaded_is_remembered_after_a_restart(work_xlam: Path, tmp_path: Path):
    from vba_addin_editor.services.live_sessions import LiveSessions

    file = tmp_path / "live.json"
    service = make_service(process_probe=lambda p: True, live_sessions=LiveSessions(file))
    primer, _made, _started = _prime(DocumentService().open(work_xlam), service)
    primer.settle()
    assert primer.state == READY
    # The editor is started again: the first save needs no load.
    again = make_service(process_probe=lambda p: True, live_sessions=LiveSessions(file))
    draft = DocumentService().open(work_xlam)
    _add_module(draft, "One")
    result, swap = _save(again, draft, work_xlam)
    assert result.kind == "success" and swap.calls == ["patch"]
    assert LiveSessions(file)[work_xlam].sha256 == draft.baseline.file_fingerprint.sha256
    again.live_sessions.pop(work_xlam, None)
    assert not LiveSessions(file)
    file.write_text('{"a": {"token": 1}, "b": 2, "c": {"other": ""}}', encoding="utf-8")
    assert not LiveSessions(file)


def test_later_pauses_only_ask_excel_and_load_again_when_it_lost_the_add_in(work_xlam: Path, monkeypatch):
    service = make_service(process_probe=lambda p: True)
    draft = DocumentService().open(work_xlam)
    primer, made, _started = _prime(draft, service)
    primer.settle()
    assert primer.state == READY and "prime" in made[0].calls
    _add_module(draft, "One")
    with monkeypatch.context() as patched:
        patched.setattr(lp, "plan_prime", lambda *_a, **_k: pytest.fail("planned a load"))
        assert primer.start(draft, service)
        primer.settle()
    assert primer.state == READY and made[1].calls == ["exit"]
    monkeypatch.setattr(PrimeSwap, "can_patch", lambda _self, _token: False)  # Excel was restarted
    assert primer.start(draft, service)
    primer.settle()
    assert primer.state == SKIPPED and made[2].calls == ["exit"]
    assert primer.start(draft, service)
    primer.settle()
    assert primer.state == READY and "prime" in made[3].calls
