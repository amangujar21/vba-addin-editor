"""Synthetic Excel add-ins with worksheets, names, styles and sheet code (export tests)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from pyopenvba import ExcelFile
from pyopenvba.vba import VBAModuleKind

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SHEET_BASE = "0{00020820-0000-0000-C000-000000000046}"

DATA_SHEET = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{MAIN}" xmlns:r="{R}"><sheetPr codeName="Sheet1"/><dimension ref="A1:F4"/>\
<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="14.5"/>\
<cols><col min="1" max="1" width="20.5" style="1" customWidth="1"/></cols><sheetData>\
<row r="1" s="1" customFormat="1"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="1" t="s"><v>1</v></c></row>\
<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" s="2"><v>2.5</v></c><c r="C2"><f>B2*TaxRate</f><v>0.5</v></c>\
<c r="D2"><f>Rates!B1*2</f><v>0.4</v></c><c r="E2" s="2"><f>AddTax(B2)</f><v>3</v></c>\
<c r="F2"><f>[1]Ext!A1</f><v>7</v></c></row>\
<row r="3"><c r="A3"><f t="shared" ref="A3:A4" si="0">B2&amp;"x"</f><v>2.5x</v></c></row>\
<row r="4"><c r="A4"><f t="shared" si="0"/><v>x</v></c></row></sheetData>\
<mergeCells count="1"><mergeCell ref="A5:B5"/></mergeCells>\
<conditionalFormatting sqref="B2:B10"><cfRule type="expression" dxfId="0" priority="1"><formula>B2&gt;2</formula>\
</cfRule></conditionalFormatting>\
<dataValidations count="1"><dataValidation type="list" sqref="A2"><formula1>Rates!$A$1:$A$3</formula1></dataValidation>\
</dataValidations><hyperlinks><hyperlink ref="A1" location="Rates!A1" display="Rates"/>\
<hyperlink ref="B1" r:id="rId2"/><hyperlink ref="A2" r:id="rId3"/></hyperlinks>\
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>\
<pageSetup orientation="portrait" r:id="rId4"/><drawing r:id="rId1"/></worksheet>"""

DATA_RELS = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\
<Relationship Id="rId1" Type="{R}/drawing" Target="../drawings/drawing1.xml"/>\
<Relationship Id="rId2" Type="{R}/hyperlink" Target="https://example.com/" TargetMode="External"/>\
<Relationship Id="rId3" Type="{R}/hyperlink" Target="file:///C:/x.xlsx" TargetMode="External"/>\
<Relationship Id="rId4" Type="{R}/printerSettings" Target="../printerSettings/printerSettings1.bin"/>\
</Relationships>"""

XR = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
RATES_UID = "{6A1B0C2D-0000-4000-8000-000000000002}"
RATES_SHEET = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{MAIN}" xmlns:r="{R}" xmlns:xr="{XR}" xr:uid="{RATES_UID}"><sheetPr codeName="Sheet2"/><dimension ref="A1:B3"/><sheetData>\
<row r="1"><c r="A1" t="s"><v>3</v></c><c r="B1"><v>0.2</v></c></row>\
<row r="2"><c r="A2" t="s"><v>4</v></c></row><row r="3"><c r="A3" t="s"><v>5</v></c></row></sheetData>\
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"""

EMPTY_SHEET = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{MAIN}" xmlns:r="{R}"><sheetPr codeName="Sheet3"/><dimension ref="A1"/><sheetData/>\
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"""

STRINGS = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="{MAIN}" count="6" uniqueCount="6"><si><t>Item</t></si><si><t>Price</t></si>\
<si><r><rPr><b/></rPr><t>Pen</t></r><r><t xml:space="preserve"> &amp; ink</t></r></si>\
<si><t>Low</t></si><si><t>Mid</t></si><si><t>High</t></si></sst>"""

PRICING = (
    "Public Function AddTax(x As Double) As Double\r\n"
    '    AddTax = x * (1 + ThisWorkbook.Names("TaxRate").RefersToRange.Value)\r\n'
    "End Function\r\n\r\n"
    "Public Sub ShowRates()\r\n"
    '    ThisWorkbook.Worksheets("Rates").Activate\r\n'
    '    MsgBox Sheet1.Range("A1").Value\r\n'
    "End Sub\r\n\r\n"
    "Public Sub NoSheets()\r\n"
    '    MsgBox "plain"\r\n'
    "End Sub\r\n"
)
RATES_CODE = 'Private Sub Worksheet_Activate()\r\n    MsgBox "Rates"\r\nEnd Sub\r\n'


def _document_header(name: str) -> str:
    return (
        f'Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "{SHEET_BASE}"\r\n'
        "Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n"
        "Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n"
        "Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n"
    )


def _rewrite(path: Path, edit) -> None:
    with zipfile.ZipFile(path) as package:
        members = {name: package.read(name) for name in package.namelist()}
    edit(members)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for name, data in members.items():
            package.writestr(name, data)


def _sub(members: dict, name: str, old: str, new: str) -> None:
    text = members[name].decode("utf-8")
    assert old in text, (name, old)
    members[name] = text.replace(old, new, 1).encode("utf-8")


def build_sheet_source(path: Path) -> Path:
    """An add-in from Office's blank template with two worksheets, names, formats and code."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with ExcelFile.create_new(path) as host:
        host.vba_project().add_module("Pricing", PRICING)
        host.save()

    def edit(m: dict) -> None:
        m["xl/worksheets/sheet1.xml"] = DATA_SHEET.encode()
        m["xl/worksheets/_rels/sheet1.xml.rels"] = DATA_RELS.encode()
        m["xl/worksheets/sheet2.xml"] = RATES_SHEET.encode()
        m["xl/worksheets/sheet3.xml"] = EMPTY_SHEET.encode()
        m["xl/sharedStrings.xml"] = STRINGS.encode()
        _sub(
            m, "xl/workbook.xml", '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>',
            '<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Rates" sheetId="2" r:id="rId10"/>'
            '<sheet name="Spare" sheetId="3" r:id="rId11"/></sheets><definedNames>'
            '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$F$4</definedName>'
            '<definedName name="TaxRate">Rates!$B$1</definedName>'
            '<definedName name="Unused">0.5</definedName>'
            '<definedName name="_xlfn.XLOOKUP" hidden="1">#NAME?</definedName></definedNames><sheets>',
        )
        _sub(m, "xl/workbook.xml", "</definedNames><sheets></sheets>", "</definedNames>")
        text = m["xl/workbook.xml"].decode()
        # The <sheets> element must come first: move the names after it.
        names = re.search(r"<definedNames>.*?</definedNames>", text).group()
        text = text.replace(names, "").replace("</sheets>", "</sheets>" + names)
        m["xl/workbook.xml"] = text.encode()
        _sub(
            m, "xl/_rels/workbook.xml.rels", "</Relationships>",
            f'<Relationship Id="rId10" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/>'
            f'<Relationship Id="rId11" Type="{R}/worksheet" Target="worksheets/sheet3.xml"/>'
            f'<Relationship Id="rId12" Type="{R}/sharedStrings" Target="sharedStrings.xml"/></Relationships>',
        )
        ws = "application/vnd.openxmlformats-officedocument.spreadsheetml"
        _sub(
            m, "[Content_Types].xml", "</Types>",
            f'<Override PartName="/xl/worksheets/sheet2.xml" ContentType="{ws}.worksheet+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet3.xml" ContentType="{ws}.worksheet+xml"/>'
            f'<Override PartName="/xl/sharedStrings.xml" ContentType="{ws}.sharedStrings+xml"/></Types>',
        )
        _sub(
            m, "xl/styles.xml", "<fonts count=\"1\" x14ac:knownFonts=\"1\">",
            '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.00 &quot;EUR&quot;"/></numFmts>'
            '<fonts count="1" x14ac:knownFonts="1">',
        )
        _sub(m, "xl/styles.xml", '<fonts count="1"', '<fonts count="2"')
        _sub(
            m, "xl/styles.xml", "</font></fonts>",
            '</font><font><b/><sz val="11"/><color theme="1"/><name val="Aptos Narrow"/><family val="2"/>'
            '<scheme val="minor"/></font></fonts>',
        )
        _sub(
            m, "xl/styles.xml", '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
            '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
            '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
        )
        _sub(
            m, "xl/styles.xml", '<dxfs count="0"/>',
            '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font></dxf></dxfs>',
        )

    _rewrite(path, edit)
    with ExcelFile(path) as host:  # the sheets' code modules, declared as Excel declares them
        host._document_names.update({"sheet2", "sheet3"})
        host.vba_project().add_module("Sheet2", _document_header("Sheet2") + RATES_CODE, kind=VBAModuleKind.other)
        host.vba_project().add_module("Sheet3", _document_header("Sheet3"), kind=VBAModuleKind.other)
        host.save()
    return path


def build_sheet_target(path: Path, *, rates: bool = True) -> Path:
    """An add-in that already has a sheet named Rates and a name TaxRate."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with ExcelFile.create_new(path) as host:
        host.vba_project().add_module("Main", "Public Sub Hello()\r\nEnd Sub\r\n")
        host.save()
    if not rates:
        return path

    def edit(m: dict) -> None:
        m["xl/worksheets/sheet2.xml"] = RATES_SHEET.replace("Sheet2", "Sheet2").replace(
            '<c r="A1" t="s"><v>3</v></c>', ""
        ).replace('<c r="A2" t="s"><v>4</v></c>', "").replace('<c r="A3" t="s"><v>5</v></c>', "").encode()
        _sub(
            m, "xl/workbook.xml", '<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>',
            '<sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Rates" sheetId="2" r:id="rId10"/></sheets>'
            '<definedNames><definedName name="TaxRate">Rates!$B$1</definedName></definedNames>',
        )
        _sub(
            m, "xl/_rels/workbook.xml.rels", "</Relationships>",
            f'<Relationship Id="rId10" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
        )
        ws = "application/vnd.openxmlformats-officedocument.spreadsheetml"
        _sub(
            m, "[Content_Types].xml", "</Types>",
            f'<Override PartName="/xl/worksheets/sheet2.xml" ContentType="{ws}.worksheet+xml"/></Types>',
        )

    _rewrite(path, edit)
    with ExcelFile(path) as host:
        host._document_names.add("sheet2")
        host.vba_project().add_module("Sheet2", _document_header("Sheet2"), kind=VBAModuleKind.other)
        host.save()
    return path
