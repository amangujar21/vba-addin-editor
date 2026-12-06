"""Exporting code that uses its add-in's own worksheets: the sheets and names come along."""

from __future__ import annotations

import shutil
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from helpers import make_service
from pyopenvba import PowerPointFile
from pyopenvba.cfb import CFB
from pyopenvba.vba import parse_project_stream
from sheet_builders import RATES_UID, SHEET_BASE, build_sheet_source, build_sheet_target

from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import sheet_copy as sc
from vba_addin_editor.services.document_service import DocumentService


def _open(path: Path):
    return DocumentService().open(path)


def _text(draft, path: str) -> str:
    part = draft.xml_part_by_path(path)
    assert part is not None, [p.path for p in draft.xml_parts]
    return part.text or ""


def _sheet_part(draft, name: str) -> str:
    book = sc.book_of(draft)
    assert book is not None
    sheet = book.sheet_named(name)
    assert sheet is not None, [s.name for s in book.sheets]
    return _text(draft, sheet.part)


@pytest.fixture()
def source(tmp_path: Path):
    return _open(build_sheet_source(tmp_path / "src" / "Source.xlam"))


def test_reading_the_source_workbook(source):
    book = sc.book_of(source)
    assert book is not None
    assert [(s.name, s.code_name, s.part) for s in book.sheets] == [
        ("Data", "Sheet1", "xl/worksheets/sheet1.xml"),
        ("Rates", "Sheet2", "xl/worksheets/sheet2.xml"),
        ("Spare", "Sheet3", "xl/worksheets/sheet3.xml"),
    ]
    assert [(n.name, n.local, n.formula) for n in book.names][:3] == [
        ("_xlnm.Print_Area", 0, "Data!$A$1:$F$4"),
        ("TaxRate", None, "Rates!$B$1"),
        ("Unused", None, "0.5"),
    ]
    assert len(book.shared_strings()) == 6
    assert ps.portable_sheets(source) == ["Data", "Rates", "Spare"]


def test_formula_scanning_and_rewriting():
    info = sc.scan_formula("SUM('My Sheet'!A1:B2)+Rates!B1*TaxRate+AddTax(1)+\"Rates!x\"+T[@Col]")
    assert info.sheets() == {"my sheet", "rates"}
    assert "taxrate" in info.names() and "addtax" in info.functions() and "sum" in info.functions()
    assert not info.external and sc.scan_formula("[1]Ext!A1").external
    assert sc.scan_formula("'C:\\x\\[B.xlsx]S'!A1").external
    new = sc.rewrite_formula(
        "Rates!B1+'My Sheet'!A1+TaxRate+Rates!TaxRate+AddTax(1)+\"Rates!B1\"+Sheet1:Rates!A1",
        sheets={"rates": "Rates (Src)", "my sheet": "Plain"},
        names={"taxrate": "TaxRate_T"},
        functions={"addtax": "AddTax_T"},
    )
    assert new == (
        "'Rates (Src)'!B1+Plain!A1+TaxRate_T+'Rates (Src)'!TaxRate+AddTax_T(1)+\"Rates!B1\"+'Sheet1:Rates (Src)'!A1"
    )
    assert sc.sheet_reference(("A1",)) == "'A1'!"  # looks like a cell: quoted


def test_macro_brings_the_sheets_names_and_functions_it_uses(tmp_path: Path, source):
    target_path = build_sheet_target(tmp_path / "work" / "Target.xlam")
    target = _open(target_path)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("Pricing", "ShowRates")], suffix="_T")
    assert plan.ok, plan.describe()
    draft = plan.draft
    book = sc.book_of(draft)
    assert [s.name for s in book.sheets] == ["Sheet1", "Rates", "Data", "Rates (Source)"]
    # Code names follow the module names chosen; both differ from the target's Sheet1/Sheet2.
    data, rates = book.sheet_named("Data"), book.sheet_named("Rates (Source)")
    assert data.code_name not in ("Sheet1", "Sheet2") and rates.code_name not in ("Sheet1", "Sheet2")
    assert data.part and data.part not in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml")
    assert ("sheet", "Rates", "Rates (Source)") in plan.renames
    assert ("name", "TaxRate", "TaxRate_T") in plan.renames

    # The macro follows: renamed sheet tab and code name, renamed macro and function.
    code = draft.find_current("Pricing").body
    assert 'ThisWorkbook.Worksheets("Rates (Source)").Activate' in code
    assert f'MsgBox {data.code_name}.Range("A1").Value' in code
    assert "Public Function AddTax_T(x As Double)" in code  # used by a formula of Data
    assert 'ThisWorkbook.Names("TaxRate_T")' in code
    assert "NoSheets" not in code

    # Each sheet has its code module, as Excel declares one; Rates' event code with it.
    rates_module = draft.find_current(rates.code_name)
    assert rates_module is not None and rates_module.project_item_kind == "document"
    assert "Worksheet_Activate" in rates_module.body and SHEET_BASE in rates_module.hidden_header
    assert draft.find_current(data.code_name).project_item_kind == "document"
    # Its own revision id, not the source's (the target's Rates has that one too).
    copied_rates = _sheet_part(draft, "Rates (Source)")
    assert 'xr:uid="{' in copied_rates and RATES_UID not in copied_rates

    # The Data sheet: formulas follow; inline strings; formats re-indexed; extras dropped.
    sheet = _sheet_part(draft, "Data")
    assert "<f>B2*TaxRate_T</f>" in sheet and "<f>'Rates (Source)'!B1*2</f>" in sheet
    assert "<f>AddTax_T(B2)</f>" in sheet
    assert '<c r="F2"><v>7</v></c>' in sheet  # read another workbook: its value only
    assert "<formula1>'Rates (Source)'!$A$1:$A$3</formula1>" in sheet
    assert 'location="\'Rates (Source)\'!A1"' in sheet
    assert '<hyperlink ref="B1" r:id="rId2"/>' in sheet and '<hyperlink ref="A2" r:id="rId3"/>' in sheet
    assert "<drawing" not in sheet and "rId4" not in sheet and "tabSelected" not in sheet
    assert f'<sheetPr codeName="{data.code_name}"/>' in sheet
    assert '<c r="A1" s="1" t="inlineStr"><is><t>Item</t></is></c>' in sheet
    assert "<is><r><rPr><b/></rPr><t>Pen</t></r>" in sheet
    assert '<f t="shared" ref="A3:A4" si="0">B2&amp;"x"</f>' in sheet and '<f t="shared" si="0"/>' in sheet
    rels = _text(draft, "xl/worksheets/_rels/" + data.part.rsplit("/", 1)[1] + ".rels")
    assert "https://example.com/" in rels and "file:///C:/x.xlsx" in rels and "printerSettings" not in rels
    assert any("pictures, shapes and charts" in w for w in plan.warnings)
    assert any("copied as values" in w for w in plan.warnings)

    # Styles: the bold font, the EUR format and two cell formats appended; dxf too.
    styles = _text(draft, "xl/styles.xml")
    assert '<fonts count="2"' in styles and "<b/>" in styles
    assert 'formatCode="0.00 &quot;EUR&quot;"' in styles and '<numFmts count="1">' in styles
    assert '<cellXfs count="3">' in styles and '<dxfs count="1">' in styles
    assert 's="1"' in sheet and 's="2"' in sheet and 'dxfId="0"' in sheet

    # Workbook: sheets, names (Print_Area on the new Data, TaxRate renamed); no Unused.
    workbook = _text(draft, "xl/workbook.xml")
    assert '<definedName name="TaxRate_T">\'Rates (Source)\'!$B$1</definedName>' in workbook
    assert '<definedName name="_xlnm.Print_Area" localSheetId="2">Data!$A$1:$F$4</definedName>' in workbook
    assert "Unused" not in workbook and "XLOOKUP" not in workbook
    for part in draft.xml_parts:
        if part.is_dirty():
            ET.fromstring((part.text or "").encode("utf-8"))

    # Saved: the sheets' modules are declared Document=, the file reopens as written.
    ps.apply_port(target, plan)
    result = make_service().save_addin(target)
    assert result.kind == "success", (result.message, result.details)
    with zipfile.ZipFile(target_path) as package:
        cfb = CFB.from_bytes(package.read("xl/vbaProject.bin"))
    declared = {n.casefold() for n, _id in parse_project_stream(cfb.get_stream("PROJECT"), code_page=1252).document_modules}
    assert {data.code_name.casefold(), rates.code_name.casefold()} <= declared
    reopened = _open(target_path)
    assert [s.name for s in sc.book_of(reopened).sheets] == ["Sheet1", "Rates", "Data", "Rates (Source)"]
    module = reopened.find_current(rates.code_name)
    assert module.project_item_kind == "document" and not module.can_rename and not module.can_delete
    assert "Worksheet_Activate" in module.body


def test_everything_copies_every_used_sheet_and_name(tmp_path: Path, source):
    target_path = build_sheet_target(tmp_path / "work" / "Plain.xlam", rates=False)
    target = _open(target_path)
    items, notes = ps.everything(source, target)
    kinds = [(i.kind, i.module) for i in items if i.kind in ("sheet", "names")]
    assert kinds == [("sheet", "Data"), ("sheet", "Rates"), ("names", "")]  # Spare is empty
    assert any("Spare" in n for n in notes)
    plan = ps.plan_everything(source, target, suffix="_E")
    assert plan.ok, plan.describe()
    workbook = _text(plan.draft, "xl/workbook.xml")
    # Nothing clashes: names and tabs stay; constants come along too.
    assert '<sheet name="Data"' in workbook and '<sheet name="Rates"' in workbook
    assert '<definedName name="TaxRate">Rates!$B$1</definedName>' in workbook
    assert '<definedName name="Unused">0.5</definedName>' in workbook
    ps.apply_port(target, plan)
    result = make_service().save_addin(target)
    assert result.kind == "success", (result.message, result.details)
    reopened = _open(target_path)
    assert [s.name for s in sc.book_of(reopened).sheets] == ["Sheet1", "Data", "Rates"]


def test_macro_without_sheets_copies_none(tmp_path: Path, source):
    target = _open(build_sheet_target(tmp_path / "work" / "Target.xlam"))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("Pricing", "NoSheets")], suffix="_T")
    assert plan.ok, plan.describe()
    assert plan.draft.new_xml_parts() == [] and _text(plan.draft, "xl/workbook.xml") == _text(target, "xl/workbook.xml")


def test_sheets_cannot_go_into_powerpoint(tmp_path: Path, source):
    made = tmp_path / "work" / "Deck.pptm"
    made.parent.mkdir(parents=True)
    with PowerPointFile.create_new(made) as host:
        host.vba_project().add_module("Main", "Sub A()\r\nEnd Sub\r\n")
        host.save()
    shutil.copy2(made, made.with_suffix(".ppam"))
    target = _open(made.with_suffix(".ppam"))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("Pricing", "ShowRates")], suffix="_P")
    assert plan.ok, plan.describe()
    assert any("worksheets" in w for w in plan.warnings)
    assert plan.draft.new_xml_parts() == []
    _items, notes = ps.everything(source, target)
    assert any("PowerPoint" in n for n in notes)
