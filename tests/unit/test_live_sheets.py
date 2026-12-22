"""Worksheets of a save, planned for the add-in Excel has loaded (Excel itself: test_live_reload_office)."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest
from helpers import make_service
from sheet_builders import build_template_source
from test_export_everything import _addin, _open

from vba_addin_editor.domain.changes import compute_changes
from vba_addin_editor.services import live_patch as lp
from vba_addin_editor.services import live_sheets as ls
from vba_addin_editor.services import port_service as ps

TARGET = "Public Sub Hello()\nEnd Sub\n"


def _export(source, target, **options) -> None:
    item = next(c for c in ps.portable_controls(source) if c.control_id == "btnApply")
    plan = ps.plan_export(
        source, target, [ps.ExportItem.of_control(item)], suffix="_T", check_references=False, **options
    )
    assert plan.ok, plan.describe()
    ps.apply_port(target, plan)


def _save(draft) -> bytes:
    result = make_service().save_addin(draft)
    assert result.kind == "success", result.message
    return draft.baseline.path.read_bytes()


def _sheets(draft, built: bytes) -> ls.SheetPatch | None:
    paths = {p.path for p in draft.changed_xml_parts()} | {p.path for p in draft.binary_parts}
    return ls.plan_sheets(draft, built, {p for p in paths if p.startswith("xl/") or p == "[Content_Types].xml"})


@pytest.fixture
def pair(tmp_path: Path):
    source = _open(build_template_source(tmp_path / "Source.xlam"))
    return source, _open(_addin(tmp_path / "Target.xlam", {"Main": TARGET}))


def _package(draft) -> bytes:
    return draft.baseline.path.read_bytes()


def test_exported_sheets_go_into_the_loaded_add_in(pair, tmp_path: Path):
    source, target = pair
    built_from = _open(_addin(tmp_path / "copy" / "Target.xlam", {"Main": TARGET}))
    _export(source, target)
    _export(source, built_from)
    built = _save(built_from)
    session = lp.LiveSession("tok", target.baseline.file_fingerprint.sha256)
    patch = lp.plan_patch(target, compute_changes(target), session, built)
    assert patch is not None and patch.sheets is not None and patch.changes_code
    index, template = patch.sheets.sheets
    assert (index.name, index.visible, index.replaces) == ("TPL_INDEX", 2, False)
    assert template.tables == ("tblPrices",) and template.macros == (("Logo", "LogoClick_T"),)
    assert patch.sheets.names == (ls.BookName("TplRate", "=TPL_INDEX!$B$2"),) and not patch.sheets.old_names
    assert patch.sheets.order == ("Sheet1", "TPL_INDEX", "TPL_A")
    # Their modules get their code once the sheets are there, never by an import.
    assert {m.name for m in patch.sheet_modules} == {index.code_name, template.code_name}
    assert not {m.name for m in patch.modules} & {index.code_name, template.code_name}

    with zipfile.ZipFile(io.BytesIO(patch.sheets.carrier)) as carrier:
        assert carrier.testzip() is None
        names = carrier.namelist()
        assert not [n for n in names if "vba" in n.lower() or n.lower().startswith("customui")]
        text = {n: carrier.read(n).decode() for n in names if n.endswith((".xml", ".rels"))}
    assert "vbaProject.bin" not in text["[Content_Types].xml"] + text["xl/_rels/workbook.xml.rels"]
    assert "sheet.main+xml" in text["[Content_Types].xml"] and "extensibility" not in text["_rels/.rels"]
    assert " state=" not in text["xl/workbook.xml"]
    assert 'macro=""' in text["xl/drawings/drawing1.xml"]


def test_a_first_save_with_sheets_gets_the_add_in_ready(pair):
    source, target = pair
    _export(source, target)
    built = _built(target)
    assert lp.plan_prime(target, compute_changes(target), built, make_service().package_adapter) is not None


def _built(draft) -> bytes:
    """The package a save of ``draft`` would write, but for its VBA."""
    replaced = {p.path: (p.text or "").encode() for p in draft.modified_xml_parts()}
    added = {p.path: (p.text or "").encode() for p in draft.new_xml_parts()} | {
        b.path: b.data for b in draft.binary_parts
    }
    return make_service().package_adapter.build_package(_package(draft), replaced, added)


def test_a_changed_sheet_takes_along_those_it_is_tied_to(pair, tmp_path: Path):
    source, target = pair
    _export(source, target)
    _save(target)
    newer = _open(build_template_source(tmp_path / "newer" / "Source.xlam", price="99"))
    _export(newer, target)
    patch = _sheets(target, _built(target))
    assert patch is not None
    # Only TPL_A changed, but its formula uses TplRate, which is in TPL_INDEX.
    assert [(s.name, s.replaces) for s in patch.sheets] == [("TPL_INDEX", True), ("TPL_A", True)]
    assert patch.old_names == ("TplRate",)


def test_unrelated_sheets_stay(pair, tmp_path: Path):
    source, target = pair
    _export(source, target)
    _save(target)
    part = next(p for p in target.xml_parts if p.path == "xl/worksheets/sheet1.xml")
    part.text = part.text.replace("<sheetData/>", '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>')
    assert part.is_dirty()
    patch = _sheets(target, _built(target))
    assert patch is not None and [s.name for s in patch.sheets] == ["Sheet1"] and patch.names == ()


@pytest.mark.parametrize(
    "path, old, new",
    [
        ("xl/workbook.xml", 'name="Sheet1"', 'name="Renamed"'),
        ("xl/workbook.xml", "<sheets>", "<workbookProtection lockStructure=\"1\"/><sheets>"),
        ("xl/workbook.xml", 'defaultThemeVersion="', 'date1904="1" defaultThemeVersion="'),
        ("xl/theme/theme1.xml", "<a:", "<a:"),
        ("xl/styles.xml", "<fonts", "<fonts"),
    ],
)
def test_other_changes_of_the_workbook_need_a_reload(pair, path: str, old: str, new: str):
    _source, target = pair
    part = target.xml_part_by_path(path)
    assert old in part.text
    part.text = part.text.replace(old, new, 1) if old != new else part.text.replace('val="', 'val="0', 1)
    assert part.is_dirty()
    with pytest.raises(ls.CannotCarry):
        _sheets(target, _package(target))


def test_a_sheet_with_controls_needs_a_reload(pair):
    source, target = pair
    _export(source, target)
    part = next(p for p in target.new_xml_parts() if "<legacyDrawing" in (p.text or ""))
    part.text = part.text.replace("<legacyDrawing", "<controls/><legacyDrawing")
    with pytest.raises(ls.CannotCarry):
        _sheets(target, _built(target))
