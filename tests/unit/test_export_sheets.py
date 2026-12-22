"""Exporting code that uses its add-in's own worksheets: the sheets and names come along."""

from __future__ import annotations

import shutil
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from helpers import make_service
from pyopenvba import ExcelFile, PowerPointFile
from pyopenvba.cfb import CFB
from pyopenvba.vba import parse_project_stream
from sheet_builders import RATES_UID, SHEET_BASE, _rewrite, build_sheet_source, build_sheet_target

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


def _with_names(path: Path, names: str) -> Path:
    """``path`` with ``<definedNames>`` (raw XML) after its sheets."""
    with zipfile.ZipFile(path) as package:
        members = {name: package.read(name) for name in package.namelist()}
    text = members["xl/workbook.xml"].decode("utf-8")
    assert "</sheets>" in text and "<definedNames" not in text
    members["xl/workbook.xml"] = text.replace("</sheets>", f"</sheets><definedNames>{names}</definedNames>", 1).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for name, data in members.items():
            package.writestr(name, data)
    return path


TAX_CODE = (
    "Public Function WithTax(x As Double) As Double\r\n"
    '    WithTax = x * (1 + Evaluate(ThisWorkbook.Names("TaxRate").RefersTo))\r\n'
    "End Function\r\n"
)


def test_names_come_along_without_any_sheet(tmp_path: Path):
    """A constant name the code reads is copied though no worksheet is."""
    made = build_sheet_target(tmp_path / "src" / "Tax.xlam", rates=False)
    with ExcelFile(made) as host:
        host.vba_project().add_module("TaxTools", TAX_CODE)
        host.save()
    source = _open(_with_names(made, '<definedName name="TaxRate">0.25</definedName>'))
    target_path = build_sheet_target(tmp_path / "work" / "Target.xlam", rates=False)
    target = _open(target_path)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("TaxTools", "WithTax")], suffix="_T",
                          check_references=False)
    assert plan.ok, plan.describe()
    assert '<definedName name="TaxRate">0.25</definedName>' in _text(plan.draft, "xl/workbook.xml")
    assert any("Defined names: TaxRate" in line for line in plan.summary)
    assert sc.book_of(plan.draft).sheets == sc.book_of(target).sheets  # no sheet came along
    ps.apply_port(target, plan)
    assert make_service().save_addin(target).kind == "success"
    names = [(n.name, n.formula) for n in sc.book_of(_open(target_path)).names]
    assert ("TaxRate", "0.25") in names


def test_a_name_alone_is_renamed_when_the_target_has_it(tmp_path: Path):
    made = build_sheet_target(tmp_path / "src" / "Tax.xlam", rates=False)
    with ExcelFile(made) as host:
        host.vba_project().add_module("TaxTools", TAX_CODE)
        host.save()
    source = _open(_with_names(made, '<definedName name="TaxRate">0.25</definedName>'))
    target = _open(_with_names(build_sheet_target(tmp_path / "work" / "Target.xlam", rates=False),
                               '<definedName name="TaxRate">0.1</definedName>'))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("TaxTools", "WithTax")], suffix="_T",
                          check_references=False)
    assert plan.ok, plan.describe()
    workbook = _text(plan.draft, "xl/workbook.xml")
    assert '<definedName name="TaxRate">0.1</definedName>' in workbook  # the target's own stays
    assert '<definedName name="TaxRate_T">0.25</definedName>' in workbook
    assert 'ThisWorkbook.Names("TaxRate_T")' in plan.draft.find_current("TaxTools").body


def _edit_package(path: Path, edit) -> Path:
    with zipfile.ZipFile(path) as package:
        members = {name: package.read(name).decode("utf-8") if name.endswith((".xml", ".rels")) else package.read(name)
                   for name in package.namelist()}
    edit(members)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for name, data in members.items():
            package.writestr(name, data.encode("utf-8") if isinstance(data, str) else data)
    return path


def _date1904(members: dict) -> None:
    members["xl/workbook.xml"] = members["xl/workbook.xml"].replace("<workbookPr ", '<workbookPr date1904="1" ', 1)


def _dated_source(path: Path, *, date: str, early: str, date1904: bool) -> Path:
    """The sheet source with dates on Data: a date, a date-and-time, a time, an early date, a validation."""
    def edit(m: dict) -> None:
        if date1904:
            _date1904(m)
        m["xl/styles.xml"] = m["xl/styles.xml"].replace('<cellXfs count="3">', '<cellXfs count="6">').replace(
            "</cellXfs>",
            '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'  # 3: date
            '<xf numFmtId="20" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'  # 4: time
            '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'  # 5: custom
            "</cellXfs>",
        ).replace('<numFmts count="1">', '<numFmts count="2">').replace(
            "</numFmts>", '<numFmt numFmtId="165" formatCode="dd/mm/yyyy\\ hh:mm"/></numFmts>'
        )
        m["xl/worksheets/sheet1.xml"] = m["xl/worksheets/sheet1.xml"].replace(
            '<c r="A4" t="str"><f t="shared" si="0"/><v>x</v></c></row>',
            f'<c r="A4" t="str"><f t="shared" si="0"/><v>x</v></c><c r="B4" s="3"><v>{date}</v></c>'
            f'<c r="C4" s="4"><v>0.5</v></c><c r="D4" s="5"><v>{date}.25</v></c>'
            f'<c r="E4" s="3"><f>B4+1</f><v>{int(date) + 1}</v></c><c r="F4" s="3"><v>{early}</v></c></row>',
        ).replace(
            "</dataValidations>",
            f'<dataValidation type="date" operator="greaterThan" sqref="B4"><formula1>{date}</formula1>'
            "</dataValidation></dataValidations>",
        ).replace('<dataValidations count="1">', '<dataValidations count="2">')

    return _edit_package(build_sheet_source(path), edit)


def test_dates_keep_their_day_between_date_systems(tmp_path: Path):
    """19 June 2024 is 44000 in a 1904 workbook and 45462 in a 1900 one: the copy shows the same day."""
    source = _open(_dated_source(tmp_path / "src" / "Mac.xlam", date="44000", early="100", date1904=True))
    assert sc.book_of(source).date1904
    target = _open(build_sheet_target(tmp_path / "work" / "Target.xlam", rates=False))
    assert not sc.book_of(target).date1904
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("Pricing", "ShowRates")], suffix="_T")
    assert plan.ok, plan.describe()
    sheet = _sheet_part(plan.draft, "Data")
    assert '<c r="B4" s="3"><v>45462</v></c>' in sheet
    assert '<c r="D4" s="5"><v>45462.25</v></c>' in sheet  # a custom date-and-time format
    assert '<c r="E4" s="3"><f>B4+1</f><v>45463</v></c>' in sheet  # the formula's last value too
    assert '<c r="F4" s="3"><v>1562</v></c>' in sheet
    assert '<c r="C4" s="4"><v>0.5</v></c>' in sheet  # a time of day is no date
    assert '<c r="B2" s="2"><v>2.5</v></c>' in sheet  # nor is a number in another format
    assert "<formula1>45462</formula1>" in sheet  # a date validation's limit
    assert any("1904 date system" in w and "1900" in w for w in plan.warnings)


def test_dates_into_a_1904_workbook(tmp_path: Path):
    source = _open(_dated_source(tmp_path / "src" / "Win.xlam", date="45462", early="1000", date1904=False))
    target = _open(_edit_package(build_sheet_target(tmp_path / "work" / "Mac.xlam", rates=False), _date1904))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("Pricing", "ShowRates")], suffix="_T")
    assert plan.ok, plan.describe()
    sheet = _sheet_part(plan.draft, "Data")
    assert '<c r="B4" s="3"><v>44000</v></c>' in sheet
    # 1902 has no place on the 1904 system: left as it was, and said.
    assert '<c r="F4" s="3"><v>1000</v></c>' in sheet
    assert any("before 1904" in w for w in plan.warnings)
    ps.apply_port(target, plan)
    assert make_service().save_addin(target).kind == "success"


def test_same_date_system_leaves_dates_alone(tmp_path: Path):
    source = _open(_dated_source(tmp_path / "src" / "Mac.xlam", date="44000", early="100", date1904=True))
    target = _open(_edit_package(build_sheet_target(tmp_path / "work" / "Mac.xlam", rates=False), _date1904))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("Pricing", "ShowRates")], suffix="_T")
    assert plan.ok, plan.describe()
    sheet = _sheet_part(plan.draft, "Data")
    assert '<c r="B4" s="3"><v>44000</v></c>' in sheet and "<formula1>44000</formula1>" in sheet
    assert not any("date system" in w for w in plan.warnings)


BY_PLACE = (
    "Private Const RATES_PLACE As Long = 2\r\n\r\n"
    "Public Sub WriteData()\r\n"
    '    ThisWorkbook.Worksheets(1).Range("A1").Value = "x"\r\n'
    '    ThisWorkbook.Sheets(2).Range("A1").Value = "y"\r\n'
    "    ThisWorkbook.Worksheets(RATES_PLACE).Activate\r\n"
    "    Debug.Print RATES_PLACE + 1\r\n"
    "    Dim i As Long\r\n"
    "    For i = 1 To ThisWorkbook.Worksheets.Count\r\n"
    "        Debug.Print ThisWorkbook.Worksheets(i).Name\r\n"
    "    Next\r\n"
    "End Sub\r\n"
)


def test_a_sheet_picked_by_its_place_is_named(tmp_path: Path):
    """Worksheets(1) is Data in the source; here the copies come after the target's sheets."""
    made = build_sheet_source(tmp_path / "src" / "Source.xlam")
    with ExcelFile(made) as host:
        host.vba_project().add_module("ByPlace", BY_PLACE)
        host.save()
    source = _open(made)
    target_path = build_sheet_target(tmp_path / "work" / "Target.xlam")
    target = _open(target_path)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("ByPlace", "WriteData")], suffix="_T")
    assert plan.ok, plan.describe()
    book = sc.book_of(plan.draft)
    assert [s.name for s in book.sheets] == ["Sheet1", "Rates", "Data", "Rates (Source)"]
    code = plan.draft.find_current("ByPlace").body
    assert 'ThisWorkbook.Worksheets("Data").Range("A1").Value = "x"' in code
    assert 'ThisWorkbook.Sheets("Rates (Source)").Range("A1").Value = "y"' in code
    assert 'ThisWorkbook.Worksheets("Rates (Source)").Activate' in code
    # The constant itself stays a number: it is used as one too.
    assert "Private Const RATES_PLACE As Long = 2" in code and "Debug.Print RATES_PLACE + 1" in code
    assert "ThisWorkbook.Worksheets(i).Name" in code  # worked out as it runs: said, not changed
    warnings = " ".join(plan.warnings)
    assert 'ThisWorkbook.Worksheets(1) now names its sheet, "Data"' in warnings
    assert "worked out as it runs: if that is a number" in warnings and "own 2 sheet(s)" in warnings
    assert "goes through ThisWorkbook.Worksheets as a whole" in warnings
    ps.apply_port(target, plan)
    assert make_service().save_addin(target).kind == "success"
    assert 'ThisWorkbook.Worksheets("Data")' in _open(target_path).find_current("ByPlace").body


def test_a_place_worked_out_by_a_constant_expression(tmp_path: Path):
    """RATE_INDEX = 1 + 1 is sheet 2 (Rates), not sheet 1: the whole expression counts."""
    made = build_sheet_source(tmp_path / "src" / "Source.xlam")
    code = (
        "Private Const RATE_INDEX As Long = 1 + 1\r\n"
        "Private Const FIRST As Long = (RATE_INDEX * 3 - 2) \\ 4\r\n"
        "Private Const ODD As Long = 1 + Rnd\r\n\r\n"
        "Public Sub WriteRates()\r\n"
        '    ThisWorkbook.Worksheets(RATE_INDEX).Range("A1").Value = "x"\r\n'
        '    ThisWorkbook.Worksheets(FIRST).Range("A1").Value = "y"\r\n'
        '    ThisWorkbook.Worksheets(ODD).Range("A1").Value = "z"\r\n'
        "End Sub\r\n"
    )
    with ExcelFile(made) as host:
        host.vba_project().add_module("ByPlace", code)
        host.save()
    target = _open(build_sheet_target(tmp_path / "work" / "Target.xlam"))
    plan = ps.plan_export(_open(made), target, [ps.ExportItem.of_macro("ByPlace", "WriteRates")], suffix="_T")
    assert plan.ok, plan.describe()
    body = plan.draft.find_current("ByPlace").body
    assert 'ThisWorkbook.Worksheets("Rates (Source)").Range("A1").Value = "x"' in body
    assert 'ThisWorkbook.Worksheets("Data").Range("A1").Value = "y"' in body
    assert 'ThisWorkbook.Worksheets(ODD).Range("A1").Value = "z"' in body
    assert "worked out as it runs: if that is a number" in " ".join(plan.warnings)
    ps.apply_port(target, plan)
    assert make_service().save_addin(target).kind == "success"
    assert 'Worksheets("Rates (Source)")' in _open(target.baseline.path).find_current("ByPlace").body


def test_a_place_the_source_does_not_have_is_said(tmp_path: Path):
    made = build_sheet_source(tmp_path / "src" / "Source.xlam")
    with ExcelFile(made) as host:
        host.vba_project().add_module("ByPlace", "Public Sub Nine()\r\n    ThisWorkbook.Worksheets(9).Activate\r\nEnd Sub\r\n")
        host.save()
    target = _open(build_sheet_target(tmp_path / "work" / "Target.xlam"))
    plan = ps.plan_export(_open(made), target, [ps.ExportItem.of_macro("ByPlace", "Nine")], suffix="_T")
    assert plan.ok, plan.describe()
    assert "ThisWorkbook.Worksheets(9).Activate" in plan.draft.find_current("ByPlace").body
    assert any("Worksheets(9), which Source.xlam does not have" in w for w in plan.warnings)


def test_function_descriptions_are_not_taken_for_names(tmp_path: Path):
    """Excel keeps the descriptions of a function's arguments in an <x14:definedName>; as a real
    name it would make a file Excel refuses."""
    source = build_sheet_source(tmp_path / "Source.xlam")
    extension = (
        '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" '
        'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:definedNames>'
        '<x14:definedName name="Described"><x14:argumentDescriptions count="1"><x14:argumentDescription index="0">'
        "A value</x14:argumentDescription></x14:argumentDescriptions></x14:definedName></x14:definedNames></ext></extLst>"
    )

    def edit(members: dict) -> None:
        book = members["xl/workbook.xml"].decode()
        members["xl/workbook.xml"] = book.replace("</workbook>", extension + "</workbook>").encode()

    _rewrite(source, edit)
    draft = DocumentService().open(source)
    assert "Described" not in [n.name for n in sc.book_of(draft).names]


def test_a_pivot_table_left_behind_is_mentioned(tmp_path: Path):
    """The sheet's XML does not show it: only its relationships do."""
    source = build_sheet_source(tmp_path / "Source.xlam")
    kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"

    def edit(members: dict) -> None:
        name = "xl/worksheets/_rels/sheet1.xml.rels"
        members[name] = members[name].replace(
            b"</Relationships>",
            f'<Relationship Id="rId99" Type="{kind}" Target="../pivotTables/pivotTable1.xml"/></Relationships>'.encode(),
        )

    _rewrite(source, edit)
    target = DocumentService().open(build_sheet_target(tmp_path / "Target.xlam"))
    plan = ps.plan_export(
        DocumentService().open(source), target, [ps.ExportItem.of_sheet("Data")], suffix="_T", check_references=False
    )
    assert plan.ok and any("pivot tables were copied as plain cells" in w for w in plan.warnings), plan.describe()
