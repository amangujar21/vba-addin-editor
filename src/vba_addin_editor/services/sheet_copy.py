"""Copy worksheets and defined names from one Excel workbook package into another, as text.

An export from one add-in to another brings the sheets its code reads
(``ThisWorkbook.Worksheets("Data")``, a sheet's code name) and the names that
point into them. Everything here edits the target draft's XML text lexically,
so every byte it does not mean to change stays as it was:

* the new sheet part is the source sheet's XML with its cell formats
  re-indexed into the target's styles.xml, shared strings written inline,
  formulas following renamed sheets, names and worksheet functions;
* its pictures, shapes, charts, comments and tables come along as parts of
  their own (``sheet_parts``); embedded objects and form controls are left out;
* xl/workbook.xml gets a ``<sheet>`` entry and the copied ``<definedName>``s;
* xl/_rels/workbook.xml.rels a relationship, [Content_Types].xml an Override;
* xl/styles.xml the fonts, fills, borders, number formats, cell formats and
  differential formats the copied cells use that it lacks.

Between a workbook on the 1904 date system and one on the 1900 system, the
number in each date-formatted cell moves by 1462 days, so the cell shows
the same date it showed in the source.

A sheet an earlier export copied can be replaced where it is (``SheetCopy.replaces``):
its tab, place and code name stay, its content becomes the source's.

Nothing here decides names: the caller (port_service) says what each sheet,
code name and defined name is called in the target.
"""

from __future__ import annotations

import functools
import hashlib
import re
import uuid
from collections.abc import Callable
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from xml.sax.saxutils import escape

from vba_addin_editor.domain.document import DocumentDraft
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_parts as sp

_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
OFFICE_DOCUMENT_REL = _REL_NS + "/officeDocument"
WORKSHEET_REL = _REL_NS + "/worksheet"
STYLES_REL = _REL_NS + "/styles"
SHARED_STRINGS_REL = _REL_NS + "/sharedStrings"
HYPERLINK_REL = _REL_NS + "/hyperlink"
WORKSHEET_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
MAX_SHEET_NAME = 31
_BAD_SHEET_CHARS = set("[]:*?/\\")

# Elements of a sheet that link to parts of their own, which come along (``sheet_parts``).
_LINKED = {
    "drawing": "pictures, shapes and charts",
    "legacyDrawing": "comments (notes)",
    "legacyDrawingHF": "header/footer pictures",
    "picture": "the background picture",
    "tableParts": "tables (they become plain ranges)",
}
# Parts of a sheet a copy leaves out.
_DROPPED = {
    "oleObjects": "embedded objects",
    "controls": "ActiveX and form controls",
    "webPublishItems": "web publishing settings",
    "customProperties": "custom sheet properties",
}
_STYLE_ORDER = (
    "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs",
    "tableStyles", "colors", "extLst",
)


# Days between the 1900 and 1904 date systems: 1 January 1904 is 0 in one and 1462 in the other.
DATE_SYSTEM_DAYS = 1462
# Built-in number formats that show a date (the time-only ones, 18-21 and 45-47, do not).
_BUILTIN_DATE_FORMATS = frozenset({14, 15, 16, 17, 22, *range(27, 37), *range(50, 59)})


def is_date_format(code: str) -> bool:
    """True when number format ``code`` shows a date (a day, month or year), not only a time."""
    section = re.sub(r'"[^"]*"|\\.|_.|\*.', "", code).split(";", 1)[0]
    section = re.sub(r"\[[^\]]*\]", "", section)  # colours, locales, conditions, elapsed [h]
    section = re.sub(r"(?i)general", "", section)
    if re.search(r"(?i)[yd]|e(?![+-])|b[12]|g{1,3}", section):
        return True
    return bool(re.search(r"(?i)m{3,}", section))  # mmm, mmmm: a month name (m, mm may be minutes)


class SheetCopyError(Exception):
    """A sheet cannot be copied (its XML is not as Excel writes it)."""


# -- reading a workbook --------------------------------------------------------------------------


@dataclass(frozen=True)
class Sheet:
    name: str
    code_name: str
    part: str  # package member, "" when the relationship leads nowhere
    index: int  # position among the workbook's <sheet> entries
    state: str  # "" (visible), "hidden", "veryHidden"
    kind: str  # worksheet | chartsheet | dialogsheet | macrosheet | ...
    sheet_id: int
    rel_id: str


@dataclass(frozen=True)
class DefinedName:
    name: str
    local: int | None  # index of the sheet it belongs to; None for the workbook
    formula: str  # entities decoded
    attrs: tuple[tuple[str, str], ...]  # its other attributes, raw (hidden, comment ...)

    @property
    def builtin(self) -> bool:
        return self.name.casefold().startswith("_xlnm.")

    @property
    def placeholder(self) -> bool:
        """A hidden name Excel keeps for itself: for a function it does not know (_xlfn.*), or for a
        connection of the data model (_xlcn.*), which only that workbook has."""
        return self.name.casefold().startswith(("_xlfn.", "_xlpm.", "_xleta.", "_xlcn."))


def _is_defined_name(elements: list[rs.RibbonElement], element: rs.RibbonElement) -> bool:
    """Not so the <x14:definedName> of an extension, which describes a function's arguments."""
    if rs.local_name(element.name) != "definedName" or element.parent < 0:
        return False
    names = elements[element.parent]
    return names.parent >= 0 and rs.local_name(elements[names.parent].name) == "workbook"


class Book:
    """The workbook parts of a draft, read lexically. Build with ``book_of``."""

    def __init__(self, draft: DocumentDraft, path: str) -> None:
        self.draft = draft
        self.path = path
        self.rels_path = rs.relationships_path(path)
        rels = draft.xml_part_by_path(self.rels_path)
        self.rels = rs.relationships(rels.text or "") if rels is not None else []
        self.styles_path = self._related(STYLES_REL)
        self.strings_path = self._related(SHARED_STRINGS_REL)
        self.sheets = self._read_sheets()
        self.names = self._read_names()
        found = re.search(r"<(?:\w+:)?workbookPr\b[^>]*>", self.text())
        flag = _tag_attr(found.group(), "date1904") if found is not None else None
        self.date1904 = (flag or "").strip().casefold() in ("1", "true")

    def text(self) -> str:
        part = self.draft.xml_part_by_path(self.path)
        return (part.text or "") if part is not None else ""

    def part_text(self, path: str) -> str:
        part = self.draft.xml_part_by_path(path)
        return (part.text or "") if part is not None else ""

    def _related(self, rel_type: str) -> str:
        for _rid, kind, target in self.rels:
            if kind == rel_type:
                return rs.relationship_target_path(self.path, target) or ""
        return ""

    def _read_sheets(self) -> list[Sheet]:
        targets = {rid: (kind, target) for rid, kind, target in self.rels}
        out: list[Sheet] = []
        for element in rs.element_tree(self.text()):
            if rs.local_name(element.name) != "sheet":
                continue
            rid = next((rs.unescape(v) for k, v, _o in element.attrs if k.endswith(":id")), "")
            kind, target = targets.get(rid, ("", ""))
            part = rs.relationship_target_path(self.path, target) or "" if target else ""
            code = ""
            text = self.part_text(part) if part else ""
            found = re.search(r"<(?:\w+:)?sheetPr\b[^>]*>", text)
            if found is not None:
                match = re.search(r'\scodeName\s*=\s*"([^"]*)"', found.group())
                code = rs.unescape(match.group(1)) if match else ""
            try:
                sheet_id = int(element.attr("sheetId") or "0")
            except ValueError:
                sheet_id = 0
            out.append(
                Sheet(
                    name=rs.unescape(element.attr("name") or ""),
                    code_name=code,
                    part=part,
                    index=len(out),
                    state=element.attr("state") or "",
                    kind=kind.rsplit("/", 1)[-1],
                    sheet_id=sheet_id,
                    rel_id=rid,
                )
            )
        return out

    def _read_names(self) -> list[DefinedName]:
        text = self.text()
        out: list[DefinedName] = []
        elements = rs.element_tree(text)
        for element in elements:
            if not _is_defined_name(elements, element) or not element.complete:
                continue
            inner = "" if element.end == element.open_end else text[element.open_end : text.rfind("<", 0, element.end)]
            local = element.attr("localSheetId")
            try:
                local_index = int(local) if local is not None else None
            except ValueError:
                continue
            out.append(
                DefinedName(
                    name=rs.unescape(element.attr("name") or ""),
                    local=local_index,
                    formula=rs.unescape(inner),
                    attrs=tuple((k, v) for k, v, _o in element.attrs if k not in ("name", "localSheetId")),
                )
            )
        return out

    def sheet_named(self, name: str) -> Sheet | None:
        return next((s for s in self.sheets if s.name.casefold() == name.casefold()), None)

    def sheet_coded(self, code_name: str) -> Sheet | None:
        return next((s for s in self.sheets if s.code_name.casefold() == code_name.casefold()), None)

    def worksheets(self) -> list[Sheet]:
        return [s for s in self.sheets if s.kind == "worksheet" and s.part]

    def shared_strings(self) -> list[str]:
        """The inner XML of each <si>, in order."""
        text = self.part_text(self.strings_path) if self.strings_path else ""
        return [m.group(1) or "" for m in re.finditer(r"<si\b[^>]*?(?:/>|>(.*?)</si>)", text, re.DOTALL)]


def book_of(draft: DocumentDraft) -> Book | None:
    """The draft's workbook, or None when it is not an Excel package."""
    if draft.baseline.host_kind != "excel":
        return None
    root = draft.xml_part_by_path("_rels/.rels")
    if root is None or root.text is None:
        return None
    for _rid, kind, target in rs.relationships(root.text):
        if kind == OFFICE_DOCUMENT_REL:
            path = rs.relationship_target_path("", target)
            if path and draft.xml_part_by_path(path) is not None:
                return Book(draft, path)
    return None


# -- formulas -----------------------------------------------------------------------------------

_ERROR_RE = re.compile(
    r"#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!"
    r"|CONNECT!|BUSY!|UNKNOWN!)",
    re.IGNORECASE,
)
_WORD_RE = re.compile(r"[^\W\d][\w.\\?]*|\\[\w.\\?]*")
_NUMBER_RE = re.compile(r"\d+(?:\.\d*)?(?:[eE][+-]?\d+)?")
_PLAIN_SHEET_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")
_CELL_LIKE_RE = re.compile(r"(?i)[A-Z]{1,3}\d+|R\d*C\d*|R|C|TRUE|FALSE")


@dataclass
class FormulaToken:
    kind: str  # sheet | name | func
    start: int
    end: int
    values: tuple[str, ...]  # sheet: one or two (3-D) names; name/func: the word
    qualified: bool = False  # a name after a sheet prefix (Sheet1!Local)


@dataclass
class FormulaInfo:
    tokens: list[FormulaToken] = field(default_factory=list)
    external: bool = False  # refers to another workbook ([1]Sheet!A1)

    def sheets(self) -> set[str]:
        return {v.casefold() for t in self.tokens if t.kind == "sheet" for v in t.values}

    def names(self) -> set[str]:
        return {t.values[0].casefold() for t in self.tokens if t.kind == "name" and not t.qualified}

    def functions(self) -> set[str]:
        return {_udf(t.values[0]).casefold() for t in self.tokens if t.kind == "func"}


def _udf(word: str) -> str:
    return word[len("_xludf."):] if word.casefold().startswith("_xludf.") else word


def scan_formula(text: str) -> FormulaInfo:
    """The sheet prefixes, names and function calls in an Excel formula (no leading '=')."""
    info = FormulaInfo()
    i, n = 0, len(text)
    after_sheet = -1
    while i < n:
        c = text[i]
        if c == '"':
            i += 1
            while i < n:
                if text[i] == '"':
                    if i + 1 < n and text[i + 1] == '"':
                        i += 2
                        continue
                    break
                i += 1
            i += 1
            continue
        if c == "'":
            j = i + 1
            while j < n:
                if text[j] == "'":
                    if j + 1 < n and text[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            inner = text[i + 1 : j].replace("''", "'")
            if j + 1 < n and text[j + 1] == "!":
                if "[" in inner:
                    info.external = True
                else:
                    info.tokens.append(FormulaToken("sheet", i, j + 2, tuple(inner.split(":", 1))))
                after_sheet = j + 2
                i = j + 2
            else:
                i = j + 1
            continue
        if c == "[":
            prev = text[i - 1] if i else ""
            if prev and (prev.isalnum() or prev in "_.]"):
                depth = 0  # a structured reference: Table1[Column]
                while i < n:
                    if text[i] == "[":
                        depth += 1
                    elif text[i] == "]":
                        depth -= 1
                        if depth == 0:
                            break
                    i += 1
                i += 1
                continue
            close = text.find("]", i)
            if close < 0:
                break
            if text[i + 1 : close] != "0":
                info.external = True
            i = close + 1
            continue
        if c == "#":
            match = _ERROR_RE.match(text, i)
            i = match.end() if match else i + 1
            continue
        if c.isdigit():
            match = _NUMBER_RE.match(text, i)
            i = match.end() if match else i + 1
            continue
        match = _WORD_RE.match(text, i)
        if match is None:
            i += 1
            continue
        word, end = match.group(), match.end()
        sheet = re.compile(r":([^\W\d][\w.]*)!").match(text, end) if end < n and text[end] == ":" else None
        if end < n and text[end] == "!":
            info.tokens.append(FormulaToken("sheet", i, end + 1, (word,)))
            after_sheet = end + 1
            i = end + 1
            continue
        if sheet is not None:
            info.tokens.append(FormulaToken("sheet", i, sheet.end(), (word, sheet.group(1))))
            after_sheet = sheet.end()
            i = sheet.end()
            continue
        if end < n and text[end] == "(":
            info.tokens.append(FormulaToken("func", i, end, (word,)))
        else:
            info.tokens.append(FormulaToken("name", i, end, (word,), qualified=after_sheet == i))
        i = end
    return info


def sheet_reference(names: tuple[str, ...]) -> str:
    """``Name!`` / ``'Odd name'!`` / ``A:B!`` as a formula writes the sheet prefix."""
    plain = all(_PLAIN_SHEET_RE.fullmatch(v) and not _CELL_LIKE_RE.fullmatch(v) for v in names)
    joined = ":".join(names)
    return f"{joined}!" if plain else "'" + joined.replace("'", "''") + "'!"


def rewrite_formula(
    text: str,
    *,
    sheets: dict[str, str] | None = None,
    names: dict[str, str] | None = None,
    functions: dict[str, str] | None = None,
) -> str:
    """``text`` with sheet prefixes, workbook names and function calls renamed (keys casefolded)."""
    sheets, names, functions = sheets or {}, names or {}, functions or {}
    if not (sheets or names or functions):
        return text
    edits: list[tuple[int, int, str]] = []
    for tok in scan_formula(text).tokens:
        if tok.kind == "sheet":
            new = tuple(sheets.get(v.casefold(), v) for v in tok.values)
            if new != tok.values:
                edits.append((tok.start, tok.end, sheet_reference(new)))
        elif tok.kind == "name" and not tok.qualified:
            new_name = names.get(tok.values[0].casefold())
            if new_name is not None:
                edits.append((tok.start, tok.end, new_name))
        elif tok.kind == "func":
            word = tok.values[0]
            new_func = functions.get(_udf(word).casefold())
            if new_func is not None:
                edits.append((tok.start, tok.end, new_func))
    for start, end, new in sorted(edits, reverse=True):
        text = text[:start] + new + text[end:]
    return text


# Every element of a sheet that holds a formula, with the formula as its text.
_FORMULA_RE = re.compile(r"<((?:\w+:)?(?:formula1|formula2|formula|f))\b([^>]*?)(?:/>|>(.*?)</\1>)", re.DOTALL)


def _xml_text(value: str) -> str:
    return rs.unescape(value)


def sheet_formulas(text: str) -> list[str]:
    """Every formula in a sheet's XML: cells, data validation, conditional formatting."""
    return [_xml_text(m.group(3)) for m in _FORMULA_RE.finditer(text) if m.group(3)]


def sheet_dependencies(text: str, others: list[str] | tuple = ()) -> FormulaInfo:
    """What a sheet's formulas (and in-sheet hyperlinks) refer to, merged into one, with ``others``:
    those in the charts and tables on it."""
    merged = FormulaInfo()
    for formula in sheet_formulas(text) + list(others) + [
        rs.unescape(v) for v in re.findall(r'<(?:\w+:)?hyperlink\b[^>]*\slocation="([^"]*)"', text)
    ]:
        info = scan_formula(formula)
        merged.tokens += info.tokens
        merged.external |= info.external
    return merged


# -- styles -------------------------------------------------------------------------------------


def _children(text: str, elements: list[rs.RibbonElement], parent: rs.RibbonElement) -> list[str]:
    return [text[e.start : e.end] for e in elements if e.parent == parent.index and e.complete]


def _normal(xml: str) -> str:
    return re.sub(r">\s+<", "><", xml).strip()


def _tag_attr(tag: str, name: str) -> str | None:
    match = re.search(rf'\s{re.escape(name)}\s*=\s*"([^"]*)"', tag)
    return match.group(1) if match else None


def _set_attr(xml: str, name: str, value: str) -> str:
    """``xml`` (an element) with ``name`` set on its opening tag."""
    end = xml.index(">") + 1
    return rs.set_tag_attr(xml[:end], name, value) + xml[end:]


class _Styles:
    def __init__(self, text: str) -> None:
        self.text = text
        self.elements = rs.element_tree(text)
        root = next((e for e in self.elements if rs.local_name(e.name) == "styleSheet"), None)
        if root is None:
            raise SheetCopyError("styles.xml has no <styleSheet>.")
        self.root = root
        self.lists = {
            rs.local_name(e.name): e for e in self.elements if e.parent == root.index
        }

    def items(self, name: str) -> list[str]:
        element = self.lists.get(name)
        return _children(self.text, self.elements, element) if element is not None else []


class StyleMerger:
    """Brings source cell formats into the target's styles.xml, appending only what it lacks."""

    def __init__(self, source_text: str, target_text: str) -> None:
        self.src = _Styles(source_text)
        self.tgt = _Styles(target_text)
        self.added: dict[str, list[str]] = {}
        self.current: dict[str, list[str]] = {
            name: list(self.tgt.items(name)) for name in ("numFmts", "fonts", "fills", "borders", "cellXfs", "dxfs")
        }
        self._xf: dict[int, int] = {}
        self._dxf: dict[int, int] = {}
        self._font: dict[int, int] = {}
        self._fill: dict[int, int] = {}
        self._border: dict[int, int] = {}
        self._fmt: dict[int, int] = {}
        self._styles_src = self.src.items("cellXfs")
        src_names = {}
        for item in self.src.items("cellStyles"):
            xf = _tag_attr(item, "xfId")
            if xf is not None:
                src_names.setdefault(xf, rs.unescape(_tag_attr(item, "name") or ""))
        tgt_names = {
            rs.unescape(_tag_attr(item, "name") or "").casefold(): _tag_attr(item, "xfId") or "0"
            for item in self.tgt.items("cellStyles")
        }
        self._style_xf = {xf: tgt_names.get(name.casefold(), "0") for xf, name in src_names.items()}

    def _reuse_or_add(self, kind: str, xml: str) -> int:
        normal = _normal(xml)
        items = self.current[kind]
        for i, existing in enumerate(items):
            if _normal(existing) == normal:
                return i
        items.append(xml)
        self.added.setdefault(kind, []).append(xml)
        return len(items) - 1

    def _indexed(self, kind: str, cache: dict[int, int], index: int, convert=None) -> int:
        if index in cache:
            return cache[index]
        items = self.src.items(kind)
        if not 0 <= index < len(items):
            cache[index] = 0
            return 0
        xml = convert(items[index]) if convert else items[index]
        cache[index] = self._reuse_or_add(kind, xml)
        return cache[index]

    def number_format(self, fmt_id: int) -> int:
        if fmt_id < 164 or fmt_id in self._fmt:
            return self._fmt.get(fmt_id, fmt_id)
        codes = {
            int(_tag_attr(x, "numFmtId") or -1): _tag_attr(x, "formatCode") or "" for x in self.src.items("numFmts")
        }
        code = codes.get(fmt_id)
        if code is None:
            self._fmt[fmt_id] = 0
            return 0
        current = {(_tag_attr(x, "formatCode") or ""): int(_tag_attr(x, "numFmtId") or 0) for x in self.current["numFmts"]}
        if code in current:
            self._fmt[fmt_id] = current[code]
            return current[code]
        new_id = max([163, *(int(_tag_attr(x, "numFmtId") or 0) for x in self.current["numFmts"])]) + 1
        xml = f'<numFmt numFmtId="{new_id}" formatCode="{code}"/>'
        self.current["numFmts"].append(xml)
        self.added.setdefault("numFmts", []).append(xml)
        self._fmt[fmt_id] = new_id
        return new_id

    def font(self, index: int) -> int:
        return self._indexed("fonts", self._font, index)

    def shows_date(self, index: int) -> bool:
        """Source cellXfs ``index`` formats its cell as a date."""
        if not 0 <= index < len(self._styles_src):
            return False
        xf = self._styles_src[index]
        value = _tag_attr(xf[: xf.index(">") + 1], "numFmtId")
        if value is None or not value.isdigit():
            return False
        fmt_id = int(value)
        if fmt_id < 164:
            return fmt_id in _BUILTIN_DATE_FORMATS
        code = next(
            (_tag_attr(x, "formatCode") or "" for x in self.src.items("numFmts") if _tag_attr(x, "numFmtId") == value),
            "",
        )
        return is_date_format(rs.unescape(code))

    def cell_format(self, index: int) -> int:
        """The target cellXfs index for source cellXfs ``index``."""
        if index in self._xf:
            return self._xf[index]
        if not 0 <= index < len(self._styles_src):
            self._xf[index] = 0
            return 0
        xf = self._styles_src[index]
        opening = xf[: xf.index(">") + 1]
        for attr, convert in (
            ("numFmtId", self.number_format),
            ("fontId", self.font),
            ("fillId", lambda i: self._indexed("fills", self._fill, i)),
            ("borderId", lambda i: self._indexed("borders", self._border, i)),
        ):
            value = _tag_attr(opening, attr)
            if value is not None and value.isdigit():
                xf = _set_attr(xf, attr, str(convert(int(value))))
        style = _tag_attr(opening, "xfId")
        if style is not None:
            xf = _set_attr(xf, "xfId", self._style_xf.get(style, "0"))
        self._xf[index] = self._reuse_or_add("cellXfs", xf)
        return self._xf[index]

    def differential(self, index: int) -> int:
        return self._indexed("dxfs", self._dxf, index)

    def result(self) -> str:
        """The target styles.xml with every addition (unchanged text when there is none)."""
        if not self.added:
            return self.tgt.text
        text = self.tgt.text
        root = self.tgt.root
        edits: list[tuple[int, int, str]] = []
        for kind in ("numFmts", "fonts", "fills", "borders", "cellXfs", "dxfs"):
            new = self.added.get(kind)
            if not new:
                continue
            count = len(self.current[kind])
            element = self.tgt.lists.get(kind)
            if element is not None and element.complete:
                opening = text[element.start : element.open_end]
                if opening.endswith("/>"):
                    tag = re.sub(r"\s*/>$", ">", opening)
                    replacement = rs.set_tag_attr(tag, "count", str(count)) + "".join(new) + f"</{element.name}>"
                    edits.append((element.start, element.end, replacement))
                else:
                    close = text.rfind("<", element.start, element.end)
                    edits.append((element.start, element.open_end, rs.set_tag_attr(opening, "count", str(count))))
                    edits.append((close, close, "".join(new)))
                continue
            later = _STYLE_ORDER[_STYLE_ORDER.index(kind) + 1 :]
            anchor = next((self.tgt.lists[k] for k in later if k in self.tgt.lists), None)
            at = anchor.start if anchor is not None else text.rfind("<", root.start, root.end)
            prefix = root.name.rpartition(":")[0]
            tag = f"{prefix}:{kind}" if prefix else kind
            edits.append((at, at, f'<{tag} count="{count}">' + "".join(new) + f"</{tag}>"))
        for start, end, new_text in sorted(edits, key=lambda e: (e[0], e[1]), reverse=True):
            text = text[:start] + new_text + text[end:]
        return _with_namespaces(text, self.src.text, [x for items in self.added.values() for x in items])


def _root_tag(text: str) -> re.Match | None:
    return re.search(r"<(?![?!])[^>]*>", text)


def _with_namespaces(text: str, source: str, copied: list[str]) -> str:
    """``text`` with the namespace prefixes the ``copied`` elements use declared on its root."""
    used = set()
    for xml in copied:
        used |= set(re.findall(r"</?(\w+):\w", xml)) | set(re.findall(r"\s(\w+):\w+\s*=", xml))
    used -= {"xml", "xmlns"}
    root, src_root = _root_tag(text), _root_tag(source)
    if not used or root is None or src_root is None:
        return text
    tag = root.group()
    for prefix in sorted(used):
        if re.search(rf"\sxmlns:{prefix}\s*=", tag):
            continue
        found = re.search(rf'\sxmlns:{prefix}\s*=\s*"([^"]*)"', src_root.group())
        if found is None:
            raise SheetCopyError(f"The copied formats use the undeclared XML prefix {prefix}.")
        end = len(tag) - (2 if tag.endswith("/>") else 1)
        tag = tag[:end] + f' xmlns:{prefix}="{found.group(1)}"' + tag[end:]
    return text[: root.start()] + tag + text[root.end() :]


# -- one sheet ----------------------------------------------------------------------------------


def _remove_balanced(text: str, qualified: str, keep: Callable[[str], bool] | None = None) -> tuple[str, int]:
    """``text`` without each outermost ``<qualified>`` element (unless ``keep(span)``)."""
    pattern = re.compile(rf"<(/?){re.escape(qualified)}\b[^>]*?(/?)>")
    out: list[str] = []
    pos = depth = start = removed = 0
    for match in pattern.finditer(text):
        closing, empty = match.group(1) == "/", match.group(2) == "/"
        if not closing and depth == 0:
            start = match.start()
        if closing:
            depth -= 1
        elif not empty:
            depth += 1
        if depth == 0 and (closing or empty):
            span = text[start : match.end()]
            if keep is None or not keep(span):
                out.append(text[pos:start])
                pos = match.end()
                removed += 1
    out.append(text[pos:])
    return "".join(out), removed


def _rel_prefix(root_tag: str) -> str:
    match = re.search(rf'\sxmlns:(\w+)\s*=\s*"{re.escape(_REL_NS)}"', root_tag)
    return match.group(1) if match else "r"


@dataclass
class SheetCopy:
    sheet: Sheet
    name: str  # in the target
    code_name: str  # in the target
    replaces: Sheet | None = None  # the earlier copy in the target this one takes the place of


_METADATA_REL = f"{_REL_NS}/sheetMetadata"
_METADATA_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
# What Excel writes in a workbook whose only cell metadata is "this formula spills".
_SPILL_METADATA = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="{_MAIN_NS}" '
    'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1">'
    '<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" '
    'splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'
    '</metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
    '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'
)


def _spill_marks(book: Book) -> tuple[bool, list[str]]:
    """Has the workbook cell metadata, and which of its numbers (cm="1") mean a formula that spills?"""
    path = book._related(_METADATA_REL)
    text = book.part_text(path) if path else ""
    types = [_tag_attr(t, "name") for t in re.findall(r"<metadataType\b[^>]*>", text)]
    cells = re.search(r"<cellMetadata\b[^>]*>(.*?)</cellMetadata>", text, re.DOTALL)
    out = []
    for number, bk in enumerate(re.findall(r"<bk>(.*?)</bk>", cells.group(1), re.DOTALL) if cells else (), 1):
        kinds = re.findall(r"<rc\b[^>]*\st=\"(\d+)\"", bk)
        if kinds and all(0 < int(k) <= len(types) and types[int(k) - 1] == "XLDAPR" for k in kinds):
            out.append(str(number))
    return bool(text), out


@dataclass
class CopyContext:
    sheets: dict[str, str]  # source sheet name (casefold) -> target name
    names: dict[str, str]  # source workbook name (casefold) -> target name
    functions: dict[str, str]  # source worksheet function (casefold) -> target name
    strings: list[str]
    styles: StyleMerger
    notes: list[str] = field(default_factory=list)
    # Days added to a date serial: +1462 from a 1904 workbook into a 1900 one, -1462 back.
    date_shift: int = 0
    # Cell texts that name a renamed sheet (an index the code reads names from): casefold -> new.
    cells: dict[str, str] = field(default_factory=dict)
    # Cell metadata (cm="1") of formulas that spill: the source's numbers, the target's one.
    spills: list[str] = field(default_factory=list)
    spill_mark: str = ""
    spilled: bool = False

    def note(self, text: str) -> None:
        if text not in self.notes:
            self.notes.append(text)

    def formula(self, text: str) -> str:
        return rewrite_formula(text, sheets=self.sheets, names=self.names, functions=self.functions)

    def date(self, serial: str, label: str) -> str | None:
        """``serial`` (a date as a number) in the target's date system; None when it has no place there."""
        try:
            moved = Decimal(serial.strip()) + self.date_shift
        except InvalidOperation:
            return None
        if moved < 0:
            self.note(f"Sheet {label}: dates before 1904 cannot be shown in this workbook (1904 date system); "
                      "they were copied unchanged.")
            return None
        text = format(moved, "f")
        return text.rstrip("0").rstrip(".") if "." in text else text


def _bring_linked(
    source: Book, copy: SheetCopy, context: CopyContext, parts: sp.PartCopier, text: str, prefix: str, part_path: str
) -> tuple[str, list[str]]:
    """The sheet with the pictures, charts, comments and tables it links to brought along: its
    text (without the links that could not be) and the relationships for it."""
    links = {link.rid: link for link in sp.links_of(source.draft, copy.sheet.part)}
    kept: list[str] = []
    for element, what in _LINKED.items():
        spans = re.findall(rf"<{element}\b[^>]*?/>|<{element}\b[^>]*>.*?</{element}>", text, re.DOTALL)
        if not spans:
            continue
        ids = [rs.unescape(v) for span in spans for v in re.findall(rf'\s{prefix}:id="([^"]*)"', span)]
        state = parts.mark()
        made: list[str] = []
        try:
            wanted = [links[rid] for rid in ids]
            if element == "legacyDrawing":  # the comments' text is a part of its own
                wanted += [link for link in links.values() if link.tail == "comments"]
            for link in wanted:
                target = parts.bring(copy.sheet.part, link)
                made.append(sp.relationship(link.rid, link.kind, sp.relative(part_path, target)))
        except (sp.CannotBring, KeyError):
            parts.undo(state)
            text, _count = _remove_balanced(text, element)
            context.note(f"Sheet {copy.sheet.name}: its {what} were not copied.")
        else:
            kept += made
    return text, kept


def copy_sheet_xml(
    source: Book, copy: SheetCopy, context: CopyContext, parts: sp.PartCopier, part_path: str
) -> tuple[str, list[str]]:
    """The new sheet part's text, and the relationships (XML) it needs. ``part_path``: where it goes."""
    text = source.part_text(copy.sheet.part)
    root = re.search(r"<(\w+:)?worksheet\b[^>]*>", text)
    if root is None or root.group(1):
        raise SheetCopyError(f"Sheet {copy.sheet.name} is not a worksheet as Excel writes one.")
    if f'xmlns="{_MAIN_NS}"' not in root.group():
        raise SheetCopyError(f"Sheet {copy.sheet.name} does not use the usual spreadsheet namespace.")
    prefix = _rel_prefix(root.group())
    label = copy.sheet.name

    # Parts of their own the copy cannot bring. Office wraps controls and embedded
    # objects in mc:AlternateContent: the wrapper goes with them.
    text, count = _remove_balanced(
        text,
        "mc:AlternateContent",
        keep=lambda span: f" {prefix}:id=" not in span and "<controls" not in span and "<oleObjects" not in span,
    )
    if count:
        context.note(f"Sheet {label}: its ActiveX and form controls or embedded objects were not copied.")
    for element, what in _DROPPED.items():
        text, count = _remove_balanced(text, element)
        if count:
            context.note(f"Sheet {label}: its {what} were not copied.")
    text, kept = _bring_linked(source, copy, context, parts, text, prefix, part_path)
    if any(link.tail == "pivotTable" for link in sp.links_of(source.draft, copy.sheet.part)):
        context.note(f"Sheet {label}: its pivot tables were copied as plain cells.")

    # Hyperlinks: each keeps its relationship (a web address or a file); nothing else is linked.
    sheet_rels = {link.rid: (link.kind, link.target) for link in sp.links_of(source.draft, copy.sheet.part)}

    def hyperlink(match: re.Match) -> str:
        tag = match.group()
        rid = _tag_attr(tag, f"{prefix}:id")
        location = _tag_attr(tag, "location")
        if location is not None:
            tag = rs.set_tag_attr(tag, "location", escape(context.formula(rs.unescape(location)), {'"': "&quot;"}))
        if rid is None:
            return tag
        kind, target = sheet_rels.get(rs.unescape(rid), ("", ""))
        if kind == HYPERLINK_REL:
            kept.append(sp.relationship(rs.unescape(rid), kind, target, external=True))
            return tag
        context.note(f"Sheet {label}: a hyperlink to {target or 'another file'} was not copied.")
        return ""

    text = re.sub(r"<hyperlink\b[^>]*?/>", hyperlink, text)
    text = re.sub(r"<hyperlinks>\s*</hyperlinks>|<hyperlinks/>", "", text)

    # Printer settings and other parts referenced from attributes.
    text = re.sub(rf"(<pageSetup\b[^>]*?)\s{prefix}:id=\"[^\"]*\"", r"\1", text)

    def ext(span: str) -> bool:
        return f" {prefix}:id=" not in span

    text, count = _remove_balanced(text, "ext", keep=ext)
    if count:
        context.note(f"Sheet {label}: slicers, timelines or other linked extras were not copied.")
    text = re.sub(r"<extLst>\s*</extLst>", "", text)
    unlinked = re.sub(
        r"<(?:hyperlink|drawing|legacyDrawing|legacyDrawingHF|picture|tablePart)\b[^>]*?/>", "", text[root.end() :]
    )
    leftover = re.search(rf"\s{prefix}:\w+\s*=", unlinked)
    if leftover is not None:
        raise SheetCopyError(f"Sheet {label} links to parts this export cannot copy ({leftover.group().strip()}).")

    # Formulas: renamed sheets, names and functions; links to other workbooks become values.
    external_shared: set[str] = set()

    def formula(match: re.Match) -> str:
        tag_name, attrs, body = match.group(1), match.group(2), match.group(3)
        if body is None:
            si = _tag_attr(attrs, "si")
            return "" if tag_name == "f" and si is not None and si in external_shared else match.group()
        value = _xml_text(body)
        info = scan_formula(value)
        if info.external:
            if tag_name == "f":
                si = _tag_attr(attrs, "si")
                if si is not None and _tag_attr(attrs, "t") == "shared":
                    external_shared.add(si)
                context.note(f"Sheet {label}: formulas that read other workbooks were copied as values.")
                return ""
            context.note(f"Sheet {label}: a rule refers to another workbook and may not work.")
            return match.group()
        new = context.formula(value)
        if new == value:
            return match.group()
        return f"<{tag_name}{attrs}>{escape(new)}</{tag_name}>"

    text = _FORMULA_RE.sub(formula, text)
    if external_shared:  # followers of a dropped shared formula go too
        text = _FORMULA_RE.sub(formula, text)

    # Cell formats, shared strings.
    strings = context.strings
    styles = context.styles

    dates = [0]

    def cell(match: re.Match) -> str:
        attrs, body = match.group(1), match.group(3)
        style = _tag_attr(attrs, "s")
        if (
            context.date_shift
            and body is not None
            and style is not None
            and style.isdigit()
            and _tag_attr(attrs, "t") in (None, "n")
            and styles.shows_date(int(style))
        ):
            value = re.search(r"<v>([^<]*)</v>", body)
            moved = context.date(value.group(1), label) if value is not None else None
            if value is not None and moved is not None:
                body = body[: value.start(1)] + moved + body[value.end(1) :]
                dates[0] += 1
        if style is not None and style.isdigit():
            attrs = rs.set_tag_attr(attrs, "s", str(styles.cell_format(int(style))))
        mark = _tag_attr(attrs, "cm")
        if mark is not None or _tag_attr(attrs, "vm") is not None:
            attrs = re.sub(r'\s[cv]m="[^"]*"', "", attrs)
            if mark in context.spills and context.spill_mark:
                attrs += f' cm="{context.spill_mark}"'
                context.spilled = True
            else:
                context.note(f"Sheet {label}: linked data types or pictures in cells were copied as plain values.")
        if _tag_attr(attrs, "t") == "s" and body is not None:
            value = re.search(r"<v>\s*(\d+)\s*</v>", body)
            index = int(value.group(1)) if value else -1
            if 0 <= index < len(strings):
                attrs = rs.set_tag_attr(attrs, "t", "inlineStr")
                body = re.sub(r"<v>.*?</v>", "", body, flags=re.DOTALL)
                if context.cells:
                    renamed = context.cells.get(_plain_text(strings[index]).casefold())
                    if renamed is not None:
                        return f'<c{attrs}><is><t xml:space="preserve">{escape(renamed)}</t></is>{body}</c>'
                return f"<c{attrs}><is>{strings[index]}</is>{body}</c>"
        elif context.cells and body is not None and _tag_attr(attrs, "t") == "inlineStr":
            renamed = context.cells.get(_plain_text(body).casefold())
            if renamed is not None:
                body = f'<is><t xml:space="preserve">{escape(renamed)}</t></is>'
        return f"<c{attrs}/>" if body is None else f"<c{attrs}>{body}</c>"

    text = re.sub(r"<c\b([^>]*?)(/>|>(.*?)</c>)", lambda m: cell(m) if m.group(2) else m.group(), text, flags=re.DOTALL)

    def date_rule(match: re.Match) -> str:  # a date validation's limits, when written as numbers
        rule = match.group()
        if _tag_attr(rule[: rule.index(">") + 1], "type") != "date":
            return rule

        def limit(found: re.Match) -> str:
            moved = context.date(found.group(2), label) if re.fullmatch(r"\s*\d+(\.\d+)?\s*", found.group(2)) else None
            if moved is None:
                return found.group()
            dates[0] += 1
            return f"<{found.group(1)}>{moved}</{found.group(1)}>"

        return re.sub(r"<((?:\w+:)?formula[12])>([^<]*)</\1>", limit, rule)

    if context.date_shift:
        text = re.sub(r"<dataValidation\b[^>]*(?<!/)>.*?</dataValidation>", date_rule, text, flags=re.DOTALL)
        if dates[0]:
            systems = ("1904", "1900") if context.date_shift > 0 else ("1900", "1904")
            context.note(
                f"Sheet {label}: dates were moved from the {systems[0]} date system to this workbook's "
                f"{systems[1]} system; a date written as a number inside a formula was not."
            )

    def restyle(attr: str) -> Callable[[re.Match], str]:
        def fix(match: re.Match) -> str:
            tag = match.group()
            value = _tag_attr(tag, attr)
            if value is None or not value.isdigit():
                return tag
            return rs.set_tag_attr(tag, attr, str(styles.cell_format(int(value))))
        return fix

    text = re.sub(r"<row\b[^>]*>", restyle("s"), text)
    text = re.sub(r"<col\b[^>]*>", restyle("style"), text)

    def dxf(match: re.Match) -> str:
        tag = match.group()
        value = _tag_attr(tag, "dxfId")
        if value is None or not value.isdigit():
            return tag
        return rs.set_tag_attr(tag, "dxfId", str(styles.differential(int(value))))

    text = re.sub(r"<cfRule\b[^>]*>", dxf, text)

    def phonetic(match: re.Match) -> str:
        tag = match.group()
        value = _tag_attr(tag, "fontId")
        if value is None or not value.isdigit():
            return tag
        return rs.set_tag_attr(tag, "fontId", str(styles.font(int(value))))

    text = re.sub(r"<phoneticPr\b[^>]*>", phonetic, text)

    # Not the selected sheet of the target's window; its own code name.
    text = re.sub(r'(<sheetView\b[^>]*?)\s+tabSelected="(?:1|true)"', r"\1", text)
    root = re.search(r"<worksheet\b[^>]*>", text)
    assert root is not None
    if _tag_attr(root.group(), "xr:uid") is not None:  # a sheet's own revision id, as Excel's Copy gives
        tag = rs.set_tag_attr(root.group(), "xr:uid", "{" + str(uuid.uuid4()).upper() + "}")
        text = text[: root.start()] + tag + text[root.end() :]
        root = re.search(r"<worksheet\b[^>]*>", text)
        assert root is not None
    found = re.search(r"<sheetPr\b[^>]*>", text)
    if found is None:
        text = text[: root.end()] + f'<sheetPr codeName="{escape(copy.code_name)}"/>' + text[root.end() :]
    else:
        tag = rs.set_tag_attr(found.group(), "codeName", escape(copy.code_name, {'"': "&quot;"}))
        text = text[: found.start()] + tag + text[found.end() :]
    return text, kept


# -- into the target ----------------------------------------------------------------------------


def valid_sheet_name(name: str) -> str | None:
    """Why ``name`` cannot name a sheet, or None."""
    if not name.strip():
        return "A sheet name cannot be blank."
    if len(name) > MAX_SHEET_NAME:
        return f"A sheet name has at most {MAX_SHEET_NAME} characters."
    if any(c in _BAD_SHEET_CHARS for c in name) or name.startswith("'") or name.endswith("'"):
        return "A sheet name cannot contain [ ] : * ? / \\ or start or end with '."
    if name.casefold() == "history":
        return "Excel reserves the sheet name History."
    return None


def _insert_children(text: str, container: str, children: str, after: tuple[str, ...]) -> str:
    """``text`` (a workbook) with ``children`` appended to ``<container>``, made if missing."""
    elements = rs.element_tree(text)
    root = next((e for e in elements if e.parent == -1 and e.complete), None)
    if root is None:
        raise SheetCopyError("The workbook part has no root element.")
    found = next((e for e in elements if e.parent == root.index and rs.local_name(e.name) == container), None)
    if found is not None:
        opening = text[found.start : found.open_end]
        if opening.endswith("/>"):
            tag = re.sub(r"\s*/>$", ">", opening)
            return text[: found.start] + tag + children + f"</{found.name}>" + text[found.end :]
        close = text.rfind("<", found.start, found.end)
        return text[:close] + children + text[close:]
    anchor = None
    for e in elements:
        if e.parent == root.index and rs.local_name(e.name) in after:
            anchor = e
    if anchor is None:
        raise SheetCopyError(f"The workbook part has nowhere to put <{container}>.")
    prefix = root.name.rpartition(":")[0]
    tag = f"{prefix}:{container}" if prefix else container
    return text[: anchor.end] + f"<{tag}>{children}</{tag}>" + text[anchor.end :]


def _remove_names(text: str, unwanted: Callable[[str, int | None], bool]) -> str:
    """The workbook part without the defined names ``unwanted(name, local sheet)`` picks."""
    edits: list[tuple[int, int]] = []
    left = 0
    holder = None
    elements = rs.element_tree(text)
    for element in elements:
        if not _is_defined_name(elements, element) or not element.complete:
            continue
        holder = elements[element.parent]
        local = element.attr("localSheetId")
        index = int(local) if local is not None and local.isdigit() else None
        if unwanted(rs.unescape(element.attr("name") or ""), index):
            edits.append((element.start, element.end))
        else:
            left += 1
    if edits and not left and holder is not None and holder.complete:
        edits = [(holder.start, holder.end)]  # an empty <definedNames> is not allowed
    for start, end in reversed(edits):
        text = text[:start] + text[end:]
    return text


def copy_into(
    source: Book,
    target: Book,
    copies: list[SheetCopy],
    names: list[tuple[DefinedName, str]],
    *,
    functions: dict[str, str],
    known: dict[str, str] | None = None,
    macros: dict[str, str] | None = None,
    tables: dict[str, str] | None = None,
    cells: dict[str, str] | None = None,
) -> list[str]:
    """Add ``copies`` and ``names`` (each with its target name) to ``target``'s draft.

    A copy that ``replaces`` a sheet is written over it; a name the target
    already has under its target name gets the source's formula. ``known``:
    source sheets (casefolded) that are in the target already, under these
    names; ``macros``/``tables``: new names of macros shapes run and of tables;
    ``cells``: cell texts to change (see ``CopyContext``).

    Returns notes on what could not come along. Raises SheetCopyError, with
    the draft untouched, when a sheet's XML is not as Excel writes it.
    """
    draft = target.draft
    workbook = draft.xml_part_by_path(target.path)
    rels = draft.xml_part_by_path(target.rels_path)
    types = draft.xml_part_by_path("[Content_Types].xml")
    styles_part = draft.xml_part_by_path(target.styles_path) if target.styles_path else None
    src_styles = source.part_text(source.styles_path) if source.styles_path else ""
    if workbook is None or rels is None or types is None or styles_part is None or not src_styles:
        raise SheetCopyError("The workbook has no styles or relationships part to copy sheets into.")
    context = CopyContext(
        sheets={**(known or {}), **{c.sheet.name.casefold(): c.name for c in copies}},
        # A table is named like a defined name in a formula: Table1[Column].
        names={**(tables or {}), **{d.name.casefold(): new for d, new in names if d.local is None and new != d.name}},
        functions=functions,
        strings=source.shared_strings(),
        styles=StyleMerger(src_styles, styles_part.text or ""),
        date_shift=DATE_SYSTEM_DAYS * (int(source.date1904) - int(target.date1904)),
        cells=cells or {},
    )
    context.spills = _spill_marks(source)[1]
    has_metadata, marks = _spill_marks(target)
    context.spill_mark = marks[0] if marks else "" if has_metadata else "1"
    parts = sp.PartCopier(
        source.draft, draft, source.path, target.path,
        sp.PartRewrites(context.formula, context.styles.differential, macros or {}, tables or {}),
    )
    made: list[tuple[str, str, list[str]]] = []
    for copy in copies:
        old = copy.replaces.part if copy.replaces is not None else None
        path = old or parts.fresh_sheet()
        parts.start(old)
        text, kept = copy_sheet_xml(source, copy, context, parts, path)
        made.append((path, text, kept))

    workbook_text, rels_text, types_text = workbook.text or "", rels.text or "", types.text or ""
    folder = target.path.rpartition("/")[0] + "/"
    if copies or parts.externals:
        workbook_text, prefix = _with_rel_prefix(workbook_text)
    else:
        prefix = "r"
    sheet_id = max([0, *(s.sheet_id for s in target.sheets)])
    entries: list[str] = []
    places: dict[int, int] = {}  # source sheet index -> its place among the target's sheets
    like = draft.xml_part_by_path(target.sheets[0].part) if target.sheets and target.sheets[0].part else workbook
    newline = like.newline if like is not None else "\r\n"
    for (path, _text, _kept), copy in zip(made, copies, strict=True):
        if copy.replaces is not None:
            places[copy.sheet.index] = copy.replaces.index
            continue
        rels_text, rid = rs.add_relationship(rels_text, WORKSHEET_REL, path.removeprefix(folder), id_prefix="rId")
        types_text = rs.add_override_content_type(types_text, "/" + path, WORKSHEET_CONTENT_TYPE)
        sheet_id += 1
        places[copy.sheet.index] = len(target.sheets) + len(entries)
        state = f' state="{copy.sheet.state}"' if copy.sheet.state else ""
        entries.append(
            f'<sheet name="{escape(copy.name, {chr(34): "&quot;"})}" sheetId="{sheet_id}"{state} {prefix}:id="{rid}"/>'
        )
    if entries:
        workbook_text = _insert_children(workbook_text, "sheets", "".join(entries), ())
    if parts.externals:
        listed: list[str] = []
        for path in parts.externals:
            rels_text, rid = rs.add_relationship(rels_text, sp.EXTERNAL_LINK_REL, path.removeprefix(folder), id_prefix="rId")
            listed.append(f'<externalReference {prefix}:id="{rid}"/>')
        workbook_text = _insert_children(
            workbook_text, "externalReferences", "".join(listed), ("sheets", "functionGroups")
        )

    if context.spilled and not has_metadata:
        path = folder + "metadata.xml"
        rels_text, _rid = rs.add_relationship(rels_text, _METADATA_REL, "metadata.xml", id_prefix="rId")
        types_text = rs.add_override_content_type(types_text, "/" + path, _METADATA_TYPE)
        sp.write_part(draft, path, _SPILL_METADATA, newline)

    # Defined names: a sheet's own names point at its place among the sheets here.
    replaced = {c.replaces.index for c in copies if c.replaces is not None}
    have = {(n.name.casefold(), n.local): n.formula for n in target.names}
    defined: list[str] = []
    unwanted: set[tuple[str, int | None]] = {key for key in have if key[1] in replaced}
    for name, new in names:
        place = None
        if name.local is not None:
            if name.local not in places:
                continue
            place = places[name.local]
        formula = context.formula(name.formula)
        key = (new.casefold(), place)
        if have.get(key) == formula:
            unwanted.discard(key)
            continue
        if key in have:
            unwanted.add(key)
        attrs = "".join(f' {k}="{v}"' for k, v in name.attrs)
        local = f' localSheetId="{place}"' if place is not None else ""
        defined.append(
            f'<definedName name="{escape(new, {chr(34): "&quot;"})}"{local}{attrs}>{escape(formula)}</definedName>'
        )
    if unwanted:
        workbook_text = _remove_names(workbook_text, lambda name, local: (name.casefold(), local) in unwanted)
    if defined:
        workbook_text = _insert_children(
            workbook_text, "definedNames", "".join(defined), ("sheets", "functionGroups", "externalReferences")
        )

    styles_text = context.styles.result()
    types_text = parts.commit(types_text)
    for path, text, kept in made:
        rels_path = rs.relationships_path(path)
        sp.write_part(draft, path, text, newline)
        if kept or draft.xml_part_by_path(rels_path) is not None:
            sp.write_part(draft, rels_path, sp.relationships_text(kept))
    workbook.text, rels.text, types.text = workbook_text, rels_text, types_text
    if styles_text != styles_part.text:
        styles_part.text = styles_text
    return context.notes + parts.notes


def _with_rel_prefix(workbook_text: str) -> tuple[str, str]:
    """The workbook part with the relationships namespace declared, and its prefix."""
    root = _root_tag(workbook_text)
    prefix = _rel_prefix(root.group() if root else "")
    if root is not None and f'"{_REL_NS}"' not in root.group():
        tag = root.group()
        end = len(tag) - (2 if tag.endswith("/>") else 1)
        tag = tag[:end] + f' xmlns:{prefix}="{_REL_NS}"' + tag[end:]
        workbook_text = workbook_text[: root.start()] + tag + workbook_text[root.end() :]
    return workbook_text, prefix


# -- has a sheet changed? ------------------------------------------------------------------------


def _plain_text(si: str) -> str:
    """The text of a shared string's inner XML, without phonetic readings."""
    si = re.sub(r"<rPh\b.*?</rPh>", "", si, flags=re.DOTALL)
    return "".join(rs.unescape(t) for t in re.findall(r"<t\b[^>]*>([^<]*)</t>", si))


def cell_texts(book: Book, sheet: Sheet) -> set[str]:
    """Every text a sheet's cells hold (casefolded): what code may read a sheet's name from."""
    return _cell_texts(book.part_text(sheet.part), book.part_text(book.strings_path) if book.strings_path else "")


@functools.lru_cache(maxsize=64)
def _strings_of(text: str) -> tuple[str, ...]:
    return tuple(m.group(1) or "" for m in re.finditer(r"<si\b[^>]*?(?:/>|>(.*?)</si>)", text, re.DOTALL))


@functools.lru_cache(maxsize=256)
def _cell_texts(text: str, strings_text: str) -> set[str]:
    strings = _strings_of(strings_text)
    found: set[str] = set()
    for attrs, body in re.findall(r"<c\b([^>]*?)(?<!/)>(.*?)</c>", text, re.DOTALL):
        kind = _tag_attr(attrs, "t")
        if kind == "s":
            value = re.search(r"<v>\s*(\d+)\s*</v>", body)
            index = int(value.group(1)) if value else -1
            if 0 <= index < len(strings):
                found.add(_plain_text(strings[index]).casefold())
        elif kind == "inlineStr":
            found.add(_plain_text(body).casefold())
        elif kind == "str":
            value = re.search(r"<v>([^<]*)</v>", body)
            if value:
                found.add(rs.unescape(value.group(1)).casefold())
    return found


def sheet_digest(book: Book, sheet: Sheet, renames: str = "") -> str:
    """A short fingerprint of everything a copy of ``sheet`` is made from.

    The same for a file Excel wrote again without changing the sheet: texts and
    formats count by what they are, not by their number, and where the cursor
    was does not count. ``renames``: how the copy's formulas are rewritten.
    """
    parts: list[tuple[str, str | bytes]] = []
    for tail, member in sp.related_parts(book.draft, sheet.part):
        part = book.draft.xml_part_by_path(member)
        parts.append((tail, (part.text or "") if part is not None else sp.member_bytes(book.draft, member) or b""))
    return _sheet_digest(
        book.part_text(sheet.part),
        book.part_text(book.strings_path) if book.strings_path else "",
        book.part_text(book.styles_path) if book.styles_path else "",
        tuple(parts),
        f"{sheet.state}|{renames}",
    )


@functools.lru_cache(maxsize=256)
def _sheet_digest(text: str, strings_text: str, styles_text: str, parts: tuple, extra: str) -> str:
    digest = hashlib.sha256(extra.encode("utf-8", "replace"))
    strings = _strings_of(strings_text)
    formats = _format_texts(styles_text)

    def cell(match: re.Match) -> str:
        body = match.group(3)
        if body is not None and _tag_attr(match.group(1), "t") == "s":
            value = re.search(r"<v>\s*(\d+)\s*</v>", body)
            index = int(value.group(1)) if value else -1
            if 0 <= index < len(strings):
                attrs = re.sub(r'\st="s"', "", match.group(1))
                return f"<c{attrs}><is>{strings[index]}</is></c>"
        return match.group()

    text = re.sub(r"<c\b([^>]*?)(/>|>(.*?)</c>)", cell, text, flags=re.DOTALL)
    text = re.sub(
        r'(<(?:c|row|col)\b[^>]*?\s(?:s|style)=)"(\d+)"',
        lambda m: f'{m.group(1)}"{formats[int(m.group(2))] if int(m.group(2)) < len(formats) else ""}"',
        text,
    )
    text = re.sub(r"<selection\b[^>]*?/>|<dimension\b[^>]*?/>", "", text)
    text = re.sub(r'\s(?:tabSelected|topLeftCell|xr\d*:uid|spans|x14ac:dyDescent|r:id)="[^"]*"', "", text)
    digest.update(text.encode("utf-8", "replace"))
    for tail, content in parts:
        digest.update(tail.encode())
        digest.update(content if isinstance(content, bytes) else content.encode("utf-8", "replace"))
    return digest.hexdigest()[:12]


@functools.lru_cache(maxsize=16)
def _format_texts(styles_text: str) -> tuple[str, ...]:
    """What each cell format is, hashed: its font, fill, border and number format written out."""
    try:
        styles = _Styles(styles_text)
    except SheetCopyError:
        return ()
    lists = {"fontId": styles.items("fonts"), "fillId": styles.items("fills"), "borderId": styles.items("borders")}
    codes = {_tag_attr(x, "numFmtId"): _tag_attr(x, "formatCode") or "" for x in styles.items("numFmts")}
    out: list[str] = []
    for xf in styles.items("cellXfs"):
        opening = xf[: xf.index(">") + 1]
        pieces = [re.sub(r'\s(?:fontId|fillId|borderId|numFmtId|xfId)="\d+"', "", xf)]
        for attr, items in lists.items():
            value = _tag_attr(opening, attr)
            pieces.append(items[int(value)] if value and value.isdigit() and int(value) < len(items) else "")
        number = _tag_attr(opening, "numFmtId")
        pieces.append(codes.get(number, number or ""))
        out.append(hashlib.sha256("|".join(pieces).encode("utf-8", "replace")).hexdigest()[:10])
    return tuple(out)
