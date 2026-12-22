"""The parts a worksheet links to (pictures, charts, comments, tables), copied with it.

A template is more than cells: a logo, charts, notes and tables live in package
parts of their own, which link to further parts (a chart to its colours, to
shapes drawn on it). ``PartCopier`` walks those links from a source sheet and
makes each part in the target, following renamed sheets, names and macros in
the formulas the parts hold. Links to other workbooks a chart reads come along
as external links, so its lines stay.

When an earlier copy of the sheet is replaced, the parts that copy already has
are written over instead of adding a second set.
"""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import PurePosixPath
from xml.sax.saxutils import escape

from vba_addin_editor.adapters.ooxml_package_adapter import open_package, package_member_names
from vba_addin_editor.domain.document import BinaryPartDraft, DocumentDraft, XmlPartDraft
from vba_addin_editor.services import ribbon_service as rs

_OFFICE = "application/vnd.openxmlformats-officedocument."
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EXTERNAL_LINK_REL = _REL_NS + "/externalLink"
_EXTERNAL_LINK_TYPE = _OFFICE + "spreadsheetml.externalLink+xml"

# Relationship type (its last word) -> folder, name stem, content type.
_KINDS: dict[str, tuple[str, str, str]] = {
    "drawing": ("xl/drawings", "drawing", _OFFICE + "drawing+xml"),
    "vmlDrawing": ("xl/drawings", "vmlDrawing", _OFFICE + "vmlDrawing"),
    "chart": ("xl/charts", "chart", _OFFICE + "drawingml.chart+xml"),
    "chartEx": ("xl/charts", "chartEx", "application/vnd.ms-office.chartex+xml"),
    "chartStyle": ("xl/charts", "style", "application/vnd.ms-office.chartstyle+xml"),
    "chartColorStyle": ("xl/charts", "colors", "application/vnd.ms-office.chartcolorstyle+xml"),
    "chartUserShapes": ("xl/drawings", "drawing", _OFFICE + "drawingml.chartshapes+xml"),
    "themeOverride": ("xl/theme", "themeOverride", _OFFICE + "themeOverride+xml"),
    "diagramData": ("xl/diagrams", "data", _OFFICE + "drawingml.diagramData+xml"),
    "diagramLayout": ("xl/diagrams", "layout", _OFFICE + "drawingml.diagramLayout+xml"),
    "diagramQuickStyle": ("xl/diagrams", "quickStyle", _OFFICE + "drawingml.diagramStyle+xml"),
    "diagramColors": ("xl/diagrams", "colors", _OFFICE + "drawingml.diagramColors+xml"),
    "diagramDrawing": ("xl/diagrams", "drawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml"),
    "comments": ("xl", "comments", _OFFICE + "spreadsheetml.comments+xml"),
    "table": ("xl/tables", "table", _OFFICE + "spreadsheetml.table+xml"),
    "image": ("xl/media", "image", ""),
}
# Links a part works without: a chart's embedded workbook only matters for "Edit Data".
_OPTIONAL = frozenset({"package", "oleObject", "hdphoto"})
_IMAGE_TYPES = {
    "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp",
    "tif": "image/tiff", "tiff": "image/tiff", "emf": "image/x-emf", "wmf": "image/x-wmf", "svg": "image/svg+xml",
}
_THREADED_RE = re.compile(r"\[Threaded comment\].*?(?:Comment|Reply):(?:\s|&#10;|&#xA;)*", re.DOTALL)


class CannotBring(Exception):
    """A linked part this copier does not know, or that the source does not have."""


@dataclass(frozen=True)
class Link:
    rid: str
    kind: str  # the whole relationship type
    target: str
    external: bool

    @property
    def tail(self) -> str:
        return self.kind.rsplit("/", 1)[-1]


def tag_attr(tag: str, name: str) -> str | None:
    match = re.search(rf"""\s{re.escape(name)}\s*=\s*(?:"([^"]*)"|'([^']*)')""", tag)
    return None if match is None else match.group(1) if match.group(1) is not None else match.group(2)


def links_of(draft: DocumentDraft, part_path: str) -> list[Link]:
    """The relationships of ``part_path``, in file order."""
    rels = draft.xml_part_by_path(rs.relationships_path(part_path))
    out: list[Link] = []
    for match in re.finditer(r"<(?:\w+:)?Relationship\b[^>]*>", (rels.text or "") if rels is not None else ""):
        tag = match.group()
        out.append(
            Link(
                rs.unescape(tag_attr(tag, "Id") or ""),
                rs.unescape(tag_attr(tag, "Type") or ""),
                rs.unescape(tag_attr(tag, "Target") or ""),
                (tag_attr(tag, "TargetMode") or "").casefold() == "external",
            )
        )
    return out


def member_bytes(draft: DocumentDraft, member: str) -> bytes | None:
    """A binary member of the package, as the draft has it."""
    if member in draft.removed_parts:
        return None
    binary = draft.binary_part_by_path(member)
    if binary is not None:
        return binary.data
    data = draft.baseline.package_bytes
    try:
        with open_package(data if data is not None else draft.baseline.path) as package:
            return package.read(member)
    except (KeyError, OSError, ValueError):
        return None


def related_parts(draft: DocumentDraft, part_path: str) -> list[tuple[str, str]]:
    """(relationship tail, member) of everything ``part_path`` links to, and what that links to."""
    out: list[tuple[str, str]] = []
    seen = {part_path}

    def visit(path: str) -> None:
        for link in links_of(draft, path):
            member = None if link.external else rs.relationship_target_path(path, link.target)
            if member is None or member in seen or link.tail not in _KINDS:
                continue
            seen.add(member)
            out.append((link.tail, member))
            visit(member)

    visit(part_path)
    return out


def part_macros(draft: DocumentDraft, part_path: str) -> set[str]:
    """Macros the shapes on a sheet run (macro="[0]!Name"), casefolded."""
    found: set[str] = set()
    for tail, member in related_parts(draft, part_path):
        part = draft.xml_part_by_path(member) if tail in ("drawing", "chartUserShapes") else None
        for value in re.findall(r'\smacro="([^"]+)"', (part.text or "") if part is not None else ""):
            found.add(rs.unescape(value).rsplit("!", 1)[-1].rsplit(".", 1)[-1].casefold())
    return found


def part_formulas(draft: DocumentDraft, part_path: str) -> list[str]:
    """The formulas in the parts of a sheet: what its charts plot, shapes show and tables work out."""
    out: list[str] = []
    for _tail, member in related_parts(draft, part_path):
        part = draft.xml_part_by_path(member)
        text = (part.text or "") if part is not None else ""
        out += re.findall(r"<(?:c:f|cx:f|calculatedColumnFormula|totalsRowFormula)\b[^>]*>([^<]*)<", text)
        out += re.findall(r'\stextlink="([^"]+)"', text)
    return [rs.unescape(f) for f in out]


def sheet_tables(draft: DocumentDraft, part_path: str) -> list[str]:
    """The names of the tables on a sheet."""
    names: list[str] = []
    for tail, member in related_parts(draft, part_path):
        part = draft.xml_part_by_path(member) if tail == "table" else None
        root = re.search(r"<table\b[^>]*>", (part.text or "") if part is not None else "")
        name = tag_attr(root.group(), "displayName") if root is not None else None
        if name:
            names.append(rs.unescape(name))
    return names


@dataclass
class PartRewrites:
    """How formulas and macro names in a copied part change."""

    formula: Callable[[str], str]
    differential: Callable[[int], int]  # a table's dxf index in the target's styles
    macros: dict[str, str] = field(default_factory=dict)  # casefolded name -> name here
    tables: dict[str, str] = field(default_factory=dict)  # casefolded table name -> name here


class PartCopier:
    """Makes the parts sheets link to in the target; ``commit`` puts them in its draft."""

    def __init__(self, source: DocumentDraft, target: DocumentDraft, src_book: str, tgt_book: str,
                 rewrites: PartRewrites) -> None:
        self.source, self.target = source, target
        self.src_book, self.tgt_book = src_book, tgt_book  # the two workbook parts' paths
        self.rewrites = rewrites
        data = target.baseline.package_bytes
        names = set(package_member_names(data if data is not None else target.baseline.path))
        names |= {p.path for p in target.xml_parts} | {b.path for b in target.binary_parts}
        self.taken = {n.casefold() for n in names}
        types = source.xml_part_by_path("[Content_Types].xml")
        self._src_types = (types.text or "") if types is not None else ""
        self.texts: dict[str, str] = {}  # target part -> its text
        self.binaries: dict[str, tuple[bytes, str]] = {}
        self.content_types: dict[str, str] = {}
        self.made: dict[str, str] = {}  # source part -> target part
        self.externals: list[str] = []  # external link parts the workbook has to list
        self.notes: list[str] = []
        self._reuse: dict[str, list[str]] = {}
        self._external_index: dict[int, int] = {}
        self._table_ids = self._ids_of_tables()

    def _ids_of_tables(self) -> set[int]:
        ids = {0}
        for part in self.target.xml_parts:
            if part.path.startswith("xl/tables/"):
                root = re.search(r"<table\b[^>]*>", part.text or "")
                value = tag_attr(root.group(), "id") if root is not None else None
                if value and value.isdigit():
                    ids.add(int(value))
        return ids

    # -- one sheet -------------------------------------------------------------------------

    def start(self, old_part: str | None) -> None:
        """Begin a sheet; ``old_part`` is the earlier copy it replaces, whose parts are used again."""
        self._reuse = {}
        for tail, member in related_parts(self.target, old_part) if old_part else ():
            self._reuse.setdefault(tail, []).append(member)

    def fresh_sheet(self) -> str:
        """The path for one more worksheet part."""
        return self._fresh("xl/worksheets", "sheet", ".xml")

    def mark(self) -> tuple:
        """Where things stand, for ``undo`` when a part turns out not to be copyable."""
        return (dict(self.texts), dict(self.binaries), dict(self.content_types), dict(self.made),
                set(self.taken), {k: list(v) for k, v in self._reuse.items()}, set(self._table_ids),
                list(self.externals), dict(self._external_index))

    def undo(self, state: tuple) -> None:
        (self.texts, self.binaries, self.content_types, self.made, self.taken, self._reuse,
         self._table_ids, self.externals, self._external_index) = state

    def bring(self, src_path: str, link: Link) -> str:
        """The target's copy of the part ``link`` of ``src_path`` leads to."""
        member = None if link.external else rs.relationship_target_path(src_path, link.target)
        spec = _KINDS.get(link.tail)
        if member is None or spec is None:
            raise CannotBring(link.tail or "a link")
        if member in self.made:
            return self.made[member]
        extension = PurePosixPath(member).suffix.lower()
        if extension == ".xml":
            part = self.source.xml_part_by_path(member)
            if part is None or part.text is None:
                raise CannotBring(member)
            path = self._path_for(link.tail, spec, ".xml")
            self.made[member] = path
            self.content_types[path] = rs.override_content_type(self._src_types, "/" + member) or spec[2]
            self._bring_links(member, path)
            self.texts[path] = self._rewritten(link.tail, part.text)
            return path
        data = member_bytes(self.source, member)
        if data is None:
            raise CannotBring(member)
        if link.tail == "vmlDrawing":
            data = _notes_only(data, everything=bool(links_of(self.source, member)))
        for old in self._reuse.get(link.tail, []):
            if member_bytes(self.target, old) == data and not links_of(self.source, member):
                self.made[member] = old  # the earlier copy has it already
                return old
        path = self._fresh(spec[0], spec[1], extension)
        self.made[member] = path
        content = rs.default_content_type(self._src_types, extension[1:]) or _IMAGE_TYPES.get(extension[1:]) or spec[2]
        self.binaries[path] = (data, content)
        self._bring_links(member, path)
        return path

    def _path_for(self, tail: str, spec: tuple[str, str, str], extension: str) -> str:
        for old in self._reuse.get(tail, []):
            part = self.target.xml_part_by_path(old)
            if part is not None and part.editable and old not in self.texts:
                self._reuse[tail].remove(old)
                return old
        return self._fresh(spec[0], spec[1], extension)

    def _fresh(self, folder: str, stem: str, extension: str) -> str:
        n = 1
        while f"{folder}/{stem}{n}{extension}".casefold() in self.taken:
            n += 1
        path = f"{folder}/{stem}{n}{extension}"
        self.taken.add(path.casefold())
        return path

    def _bring_links(self, src_path: str, path: str) -> None:
        links = links_of(self.source, src_path)
        lines: list[str] = []
        for link in links:
            if link.external:
                lines.append(relationship(link.rid, link.kind, link.target, external=True))
                continue
            try:
                made = self.bring(src_path, link)
            except CannotBring:
                if link.tail in _OPTIONAL:
                    continue
                raise
            lines.append(relationship(link.rid, link.kind, relative(path, made)))
        rels_path = rs.relationships_path(path)
        if lines or self.target.xml_part_by_path(rels_path) is not None:
            self.texts[rels_path] = relationships_text(lines)

    # -- what changes inside a part ----------------------------------------------------------

    def _rewritten(self, tail: str, text: str) -> str:
        if tail in ("chart", "chartEx"):
            text = re.sub(r"<c:externalData\b.*?</c:externalData>|<c:externalData\b[^>]*/>", "", text, flags=re.DOTALL)
            return re.sub(
                r"<(c:f|cx:f)(\b[^>]*)>([^<]*)</\1>",
                lambda m: f"<{m.group(1)}{m.group(2)}>{escape(self._chart_formula(rs.unescape(m.group(3))))}</{m.group(1)}>",
                text,
            )
        if tail in ("drawing", "chartUserShapes"):
            text = re.sub(r'(\smacro=")([^"]+)(")', self._macro, text)
            return re.sub(
                r'(\stextlink=")([^"]+)(")',
                lambda m: m.group(1) + _attr(self.rewrites.formula(rs.unescape(m.group(2)))) + m.group(3),
                text,
            )
        if tail == "table":
            return self._table(text)
        if tail == "comments":
            plain = _THREADED_RE.sub("", text)
            if plain != text:
                self.note("Threaded comments became plain notes with the same text.")
            return re.sub(r"<author>tc=\{[^<]*\}</author>", "<author></author>", plain)
        return text

    def _macro(self, match: re.Match) -> str:
        value = rs.unescape(match.group(2))
        book, bang, name = value.rpartition("!")
        new = self.rewrites.macros.get(name.rpartition(".")[2].casefold())
        if new is None:
            return match.group()
        return match.group(1) + _attr(f"{book}{bang}{new}") + match.group(3)

    def _chart_formula(self, formula: str) -> str:
        def external(match: re.Match) -> str:
            return f"[{self._external(int(match.group(1)))}]"

        return self.rewrites.formula(re.sub(r"(?<![\w\]])\[(\d+)\]", external, formula))

    def _table(self, text: str) -> str:
        root = re.search(r"<table\b[^>]*>", text)
        if root is None:
            raise CannotBring("a table")
        tag = root.group()
        old = rs.unescape(tag_attr(tag, "displayName") or "")
        new_id = next(n for n in range(1, len(self._table_ids) + 2) if n not in self._table_ids)
        self._table_ids.add(new_id)
        tag = rs.set_tag_attr(tag, "id", str(new_id))
        new = self.rewrites.tables.get(old.casefold())
        if new is not None:
            tag = rs.set_tag_attr(rs.set_tag_attr(tag, "name", new), "displayName", new)
        text = text[: root.start()] + tag + text[root.end():]

        def dxf(match: re.Match) -> str:
            return f'{match.group(1)}"{self.rewrites.differential(int(match.group(2)))}"'

        text = re.sub(r'(\s\w*[dD]xfId=)"(\d+)"', dxf, text)
        return re.sub(
            r"<(calculatedColumnFormula|totalsRowFormula)(\b[^>]*)>([^<]*)</\1>",
            lambda m: f"<{m.group(1)}{m.group(2)}>{escape(self.rewrites.formula(rs.unescape(m.group(3))))}</{m.group(1)}>",
            text,
        )

    # -- other workbooks a chart reads --------------------------------------------------------

    def _external(self, index: int) -> int:
        """The target's number for the source's external workbook ``[index]``, brought along."""
        if index in self._external_index or index < 1:
            return self._external_index.get(index, index)
        listed = _external_links(self.source, self.src_book)
        if index > len(listed):
            raise CannotBring("another workbook")
        part = self.source.xml_part_by_path(listed[index - 1])
        here = _external_links(self.target, self.tgt_book)
        if part is None or part.text is None:
            raise CannotBring("another workbook")
        targets = [link.target for link in links_of(self.source, listed[index - 1])]
        for n, path in enumerate(here, 1):
            if [link.target for link in links_of(self.target, path)] == targets:
                self._external_index[index] = n
                return n
        path = self._fresh("xl/externalLinks", "externalLink", ".xml")
        self.texts[path] = part.text
        self.texts[rs.relationships_path(path)] = relationships_text(
            [relationship(link.rid, link.kind, link.target, external=True) for link in links_of(self.source, part.path)
             if link.external]
        )
        self.content_types[path] = _EXTERNAL_LINK_TYPE
        self.externals.append(path)
        self._external_index[index] = len(here) + len(self.externals)
        return self._external_index[index]

    def note(self, text: str) -> None:
        if text not in self.notes:
            self.notes.append(text)

    # -- into the draft --------------------------------------------------------------------------

    def commit(self, types_text: str) -> str:
        """Put every part in the target's draft; returns [Content_Types].xml's new text."""
        for path, text in self.texts.items():
            write_part(self.target, path, text)
        for path, (data, content) in self.binaries.items():
            self.target.binary_parts.append(BinaryPartDraft(path, data, content))
            extension = PurePosixPath(path).suffix[1:]
            types_text = rs.ensure_default_content_type(types_text, extension, content)
            if (rs.default_content_type(types_text, extension) or "").casefold() != content.casefold():
                types_text = rs.add_override_content_type(types_text, "/" + path, content)
        for path, content in self.content_types.items():
            if path in self.texts and rs.override_content_type(types_text, "/" + path) is None:
                types_text = rs.add_override_content_type(types_text, "/" + path, content)
        return types_text


def _external_links(draft: DocumentDraft, book_path: str) -> list[str]:
    """The external link parts of a workbook in the order formulas number them."""
    book = draft.xml_part_by_path(book_path)
    by_id = {link.rid: rs.relationship_target_path(book_path, link.target) for link in links_of(draft, book_path)}
    out: list[str] = []
    for match in re.finditer(r"<(?:\w+:)?externalReference\b[^>]*>", (book.text or "") if book is not None else ""):
        rid = re.search(r'\s\w+:id="([^"]*)"', match.group())
        out.append(by_id.get(rs.unescape(rid.group(1)) if rid else "") or "")
    return out


def _notes_only(data: bytes, *, everything: bool) -> bytes:
    """A VML drawing without the shapes of form controls, which are not copied."""
    if everything:
        return data  # header and footer pictures
    text = data.decode("utf-8", errors="surrogateescape")

    def keep(match: re.Match) -> str:
        kind = re.search(r'ObjectType="(\w+)"', match.group())
        return match.group() if kind is None or kind.group(1) == "Note" else ""

    return re.sub(r"<v:shape\b.*?</v:shape>", keep, text, flags=re.DOTALL).encode("utf-8", errors="surrogateescape")


def _attr(value: str) -> str:
    return escape(value, {'"': "&quot;"})


def relationship(rid: str, kind: str, target: str, *, external: bool = False) -> str:
    mode = ' TargetMode="External"' if external else ""
    return f'<Relationship Id="{_attr(rid)}" Type="{_attr(kind)}" Target="{_attr(target)}"{mode}/>'


def relationships_text(lines: list[str]) -> str:
    return rs.new_relationships_text().replace("</Relationships>", "".join(lines) + "</Relationships>")


def relative(part_path: str, member: str) -> str:
    """``member`` as a relationship of ``part_path`` names it."""
    here, there = part_path.split("/")[:-1], member.split("/")
    common = 0
    while common < min(len(here), len(there) - 1) and here[common] == there[common]:
        common += 1
    return "/".join([".."] * (len(here) - common) + there[common:])


def write_part(draft: DocumentDraft, path: str, text: str, newline: str = "\r\n") -> XmlPartDraft:
    """Give the draft's XML part ``path`` this text, adding the part when it is not there."""
    part = draft.xml_part_by_path(path)
    if part is not None:
        if part.text != text:
            part.text = text
        return part
    part = XmlPartDraft(
        path=path, text=text, original_text=None, encoding="utf-8", bom=b"", newline=newline,
        is_relationships_part=path.endswith(".rels"), is_content_types_part=False, is_new=True,
    )
    draft.xml_parts.append(part)
    return part
