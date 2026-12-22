"""Synthetic Excel add-ins with worksheets, names, styles and sheet code (export tests)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from pyopenvba import ExcelFile
from pyopenvba.vba import VBAModuleKind

from vba_addin_editor.services import sheet_copy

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
<row r="3"><c r="A3" t="str"><f t="shared" ref="A3:A4" si="0">B2&amp;"x"</f><v>2.5x</v></c></row>\
<row r="4"><c r="A4" t="str"><f t="shared" si="0"/><v>x</v></c></row></sheetData>\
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


TEMPLATE_CODE = """Option Explicit
Private Const INDEX_SHEET As String = "TPL_INDEX"

Private Function Store() As Workbook
    Set Store = ThisWorkbook
End Function

Public Sub ApplyTemplate(control As IRibbonControl)
    Dim wb As Workbook, id As String
    Set wb = ThisWorkbook
    id = Store.Worksheets(INDEX_SHEET).Range("A2").Value
    wb.Worksheets(id).Copy
    Debug.Print wb.Worksheets(id).ListObjects("tblPrices").Name
End Sub

Public Sub LogoClick()
    MsgBox "Logo"
End Sub

Public Function WithTax(ByVal v As Double) As Double
    WithTax = v * 2
End Function
"""
TEMPLATE_RIBBON = """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabTools" label="Tools">
        <group id="grpTemplates" label="Templates">
          <button id="btnApply" label="Apply Template" size="large" onAction="ApplyTemplate" imageMso="FileOpen" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""
PNG = bytes.fromhex(
    "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
    "1f15c4890000000d49444154789c6360f8cfc0000003010100c9fe92ef0000000049454e44ae426082"
)
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_SML = "application/vnd.openxmlformats-officedocument.spreadsheetml"
_DML = "application/vnd.openxmlformats-officedocument"


def _text_cell(ref: str, text: str) -> str:
    return f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>'


def _links(*links: tuple[str, str, str]) -> bytes:
    lines = "".join(f'<Relationship Id="{i}" Type="{_REL}/{k}" Target="{t}"/>' for i, k, t in links)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns='
        f'"http://schemas.openxmlformats.org/package/2006/relationships">{lines}</Relationships>'
    ).encode()


def build_template_source(path: Path, *, price: str = "10", title: str = "Quote", code: str = TEMPLATE_CODE) -> Path:
    """An add-in whose button copies a template sheet named in a cell of its hidden index sheet.

    ``TPL_A`` has a picture that runs a macro, a chart, a note, a table, a formula that spills, one
    that calls the add-in's own function and one with a name; ``Unrelated`` belongs to nothing.
    ``price`` and ``title`` are in cells of ``TPL_A``, to change it.
    """
    path.parent.mkdir(parents=True, exist_ok=True)
    with ExcelFile.create_new(path) as host:
        host.vba_project().add_module("Templates", code.replace("\n", "\r\n"))
        host.save()

    def sheet(rows: str, after: str = "") -> bytes:
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" xmlns:r="{R}">'
            f"<sheetData>{rows}</sheetData>{after}</worksheet>"
        ).encode()

    def edit(m: dict) -> None:
        m["xl/worksheets/sheet1.xml"] = sheet(
            f'<row r="1">{_text_cell("A1", "Template")}</row><row r="2">{_text_cell("A2", "TPL_A")}<c r="B2"><v>0.5</v></c></row>'
        )
        m["xl/worksheets/sheet2.xml"] = sheet(
            f'<row r="1">{_text_cell("A1", title)}{_text_cell("B1", "Price")}</row>'
            f'<row r="2">{_text_cell("A2", "Pen")}<c r="B2"><v>{price}</v></c>'
            '<c r="D2" cm="1"><f t="array" ref="D2:D4">_xlfn.SEQUENCE(3)</f><v>1</v></c>'
            f'<c r="E2"><f>WithTax(B2)</f><v>{2 * float(price):g}</v></c><c r="F2"><f>B2*TplRate</f><v>0</v></c></row>'
            '<row r="3"><c r="D3"><v>2</v></c><c r="E3"><f>SUM(D2#)</f><v>6</v></c></row><row r="4"><c r="D4"><v>3</v></c></row>'.replace(
                "D2#", "_xlfn.ANCHORARRAY(D2)"
            ),
            '<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>'
            '<tableParts count="1"><tablePart r:id="rId4"/></tableParts>',
        )
        m["xl/worksheets/sheet3.xml"] = sheet(f'<row r="1">{_text_cell("A1", "Mine")}</row>')
        m["xl/worksheets/_rels/sheet2.xml.rels"] = _links(
            ("rId1", "drawing", "../drawings/drawing1.xml"), ("rId2", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
            ("rId3", "comments", "../comments1.xml"), ("rId4", "table", "../tables/table1.xml"),
        )
        place = (
            "<xdr:from><xdr:col>{0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>{1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        )
        a = "http://schemas.openxmlformats.org/drawingml/2006"
        m["xl/drawings/drawing1.xml"] = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="{a}/spreadsheetDrawing" '
            f'xmlns:a="{a}/main"><xdr:twoCellAnchor>{place.format(0, 2)}<xdr:pic macro="[0]!LogoClick"><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/>'
            f'<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="{R}" r:embed="rId1"/><a:stretch><a:fillRect/>'
            '</a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="600000" cy="600000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>'
            f'<xdr:twoCellAnchor>{place.format(3, 8)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
            '<xdr:cNvPr id="3" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/>'
            f'<a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{a}/chart"><c:chart xmlns:c="{a}/chart" '
            f'xmlns:r="{R}" r:id="rId2"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'
        ).encode()
        m["xl/drawings/_rels/drawing1.xml.rels"] = _links(
            ("rId1", "image", "../media/image1.png"), ("rId2", "chart", "../charts/chart1.xml")
        )
        m["xl/media/image1.png"] = PNG
        m["xl/charts/chart1.xml"] = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="{a}/chart" xmlns:a="{a}/main">'
            "<c:chart><c:autoTitleDeleted val=\"1\"/><c:plotArea><c:layout/><c:barChart><c:barDir val=\"col\"/>"
            '<c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>'
            "<c:cat><c:strRef><c:f>TPL_A!$A$2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>TPL_A!$B$2</c:f></c:numRef></c:val>"
            '</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation '
            'val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx>'
            '<c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'
            '<c:crossAx val="1"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>'
        ).encode()
        m["xl/comments1.xml"] = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="{MAIN}"><authors><author>Me</author>'
            '</authors><commentList><comment ref="B2" authorId="0"><text><t>Without tax</t></text></comment></commentList></comments>'
        ).encode()
        m["xl/drawings/vmlDrawing1.vml"] = (
            b'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
            b'xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" '
            b'path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;'
            b'margin-left:100pt;margin-top:10pt;width:96pt;height:55pt;visibility:hidden" o:insetmode="auto"><x:ClientData '
            b'ObjectType="Note"><x:Anchor>3, 15, 1, 2, 5, 15, 5, 3</x:Anchor><x:Row>1</x:Row><x:Column>1</x:Column>'
            b'</x:ClientData></v:shape><v:shape id="_x0000_s1026"><x:ClientData ObjectType="Button"/></v:shape></xml>'
        )
        m["xl/tables/table1.xml"] = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="{MAIN}" id="1" name="tblPrices" '
            f'displayName="tblPrices" ref="A1:B2" totalsRowShown="0"><autoFilter ref="A1:B2"/><tableColumns count="2">'
            f'<tableColumn id="1" name="{title}"/><tableColumn id="2" name="Price"/></tableColumns></table>'
        ).encode()
        m["customUI/customUI14.xml"] = TEMPLATE_RIBBON.encode()
        _sub(
            m, "_rels/.rels", "</Relationships>",
            '<Relationship Id="rIdUI14" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" '
            'Target="customUI/customUI14.xml"/></Relationships>',
        )
        _sub(
            m, "xl/workbook.xml", '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>',
            '<sheet name="TPL_INDEX" sheetId="1" state="veryHidden" r:id="rId1"/><sheet name="TPL_A" sheetId="2" '
            'state="veryHidden" r:id="rId10"/><sheet name="Unrelated" sheetId="3" r:id="rId11"/>',
        )
        _sub(
            m, "xl/_rels/workbook.xml.rels", "</Relationships>",
            f'<Relationship Id="rId10" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/>'
            f'<Relationship Id="rId11" Type="{R}/worksheet" Target="worksheets/sheet3.xml"/></Relationships>',
        )
        _sub(m, "xl/workbook.xml", "</sheets>", '</sheets><definedNames><definedName name="TplRate">TPL_INDEX!$B$2'
             "</definedName></definedNames>")
        m["xl/metadata.xml"] = sheet_copy._SPILL_METADATA.encode()
        _sub(m, "xl/_rels/workbook.xml.rels", "</Relationships>",
             f'<Relationship Id="rId12" Type="{R}/sheetMetadata" Target="metadata.xml"/></Relationships>')
        parts = {
            "metadata.xml": sheet_copy._METADATA_TYPE,
            "worksheets/sheet2.xml": f"{_SML}.worksheet+xml", "worksheets/sheet3.xml": f"{_SML}.worksheet+xml",
            "drawings/drawing1.xml": f"{_DML}.drawing+xml", "charts/chart1.xml": f"{_DML}.drawingml.chart+xml",
            "comments1.xml": f"{_SML}.comments+xml", "tables/table1.xml": f"{_SML}.table+xml",
        }
        defaults = "".join(
            f'<Default Extension="{e}" ContentType="{c}"/>'
            for e, c in (("png", "image/png"), ("vml", f"{_DML}.vmlDrawing"))
        )
        types = m["[Content_Types].xml"].decode()
        first = types.index("<Default")
        overrides = "".join(f'<Override PartName="/xl/{n}" ContentType="{c}"/>' for n, c in parts.items())
        m["[Content_Types].xml"] = (types[:first] + defaults + types[first:]).replace("</Types>", overrides + "</Types>").encode()

    _rewrite(path, edit)
    with ExcelFile(path) as host:
        host._document_names.update({"sheet2", "sheet3"})
        for name in ("Sheet2", "Sheet3"):
            host.vba_project().add_module(name, _document_header(name), kind=VBAModuleKind.other)
        host.save()
    return path
