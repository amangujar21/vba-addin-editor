"""Worksheets of a save, for the add-in Excel has loaded.

Excel cannot be told to read a sheet from the saved file into a workbook that
is open, but it copies sheets between open workbooks with all that is on them.
``plan_sheets`` therefore packs the saved workbook, without its code and
ribbon, as a plain ``.xlsx`` (the *carrier*), which ``platform.office_live``
opens for a moment to copy the changed sheets from.

Sheets that refer to one another go together: a formula stays inside the
add-in when the sheet it names is copied with it, and breaks when that sheet is
replaced without it. Pure like ``live_patch``; None for whatever is not certain.
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass
from io import BytesIO
from types import SimpleNamespace
from typing import Any

from vba_addin_editor.adapters import xml_codec
from vba_addin_editor.domain.document import DocumentDraft
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc
from vba_addin_editor.services import sheet_parts as sp

_TYPES = "[Content_Types].xml"
_ROOT_RELS = "_rels/.rels"
_ADDIN_TYPE = "application/vnd.ms-excel.addin.macroEnabled.main+xml"
_BOOK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
_LISTS_RE = re.compile(
    r"<(sheets|definedNames|externalReferences)\b[^>]*?(?:/>|>.*?</\1>)",
    re.DOTALL,
)
_CONTROLS_RE = re.compile(r"<(?:\w+:)?(?:controls|oleObjects)\b")
_DRAWING_RE = re.compile(r"xl/drawings/[^/]+\.xml", re.IGNORECASE)
_MACRO_RE = re.compile(r'(\s)macro="[^"]+"')


@dataclass(frozen=True)
class SheetState:
    """A sheet to copy from the carrier, and what makes it the one in the file."""

    name: str
    code_name: str
    visible: int  # XlSheetVisibility
    replaces: bool  # Excel has a sheet of this name, which goes
    tables: tuple[str, ...] = ()
    macros: tuple[tuple[str, str], ...] = ()  # shapes that run one: name, macro; in Excel's order


@dataclass(frozen=True)
class BookName:
    name: str
    refers_to: str  # with "="
    hidden: bool = False


@dataclass(frozen=True)
class SheetPatch:
    carrier: bytes
    sheets: tuple[SheetState, ...]
    order: tuple[str, ...]  # every sheet of the file
    names: tuple[BookName, ...] = ()  # the workbook's names that are new, changed or refer to a sheet that goes
    old_names: tuple[str, ...] = ()  # of these, those Excel has


class CannotCarry(Exception):
    """The change cannot be made by copying sheets."""


_VISIBLE = {"": -1, "visible": -1, "hidden": 0, "veryhidden": 2}


def _original(draft: DocumentDraft) -> Any:
    """The draft as its file is, as far as ``Book`` and ``sheet_parts`` read it."""

    def part(path: str) -> Any:
        found = draft.xml_part_by_path(path)
        return None if found is None or found.is_new else SimpleNamespace(text=found.original_text)

    return SimpleNamespace(baseline=draft.baseline, xml_part_by_path=part)


def _only_grew(before: str, after: str) -> bool:
    """Are all formats of ``before`` still there under their numbers?"""
    old, new = sc._Styles(before), sc._Styles(after)
    lists = ("numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs")
    return all(new.items(n)[: len(old.items(n))] == old.items(n) for n in lists)


def changed_sheets(draft: DocumentDraft, paths: set[str]) -> list[sc.Sheet]:
    """The sheets the changed package parts ``paths`` belong to; raises when there is more to them."""
    book = sc.book_of(draft)
    if book is None:
        raise CannotCarry
    old = sc.Book(_original(draft), book.path)
    if [(s.name, s.part, s.state, s.sheet_id) for s in book.sheets[: len(old.sheets)]] != [
        (s.name, s.part, s.state, s.sheet_id) for s in old.sheets
    ]:
        raise CannotCarry  # sheets renamed, moved or removed
    left = set(paths) - {book.path, book.rels_path, _TYPES}
    left -= {p for p in left if p.startswith("xl/externalLinks/") and p not in {q.path for q in draft.modified_xml_parts()}}
    left -= {p.path for p in draft.new_xml_parts() if p.path.endswith("/metadata.xml")}
    sheets: list[sc.Sheet] = []
    for sheet in book.sheets:
        members = {sheet.part, *(m for _tail, m in sp.related_parts(draft, sheet.part))}
        members |= {rs.relationships_path(m) for m in members}
        if members & paths or sheet.index >= len(old.sheets):
            if sheet.kind != "worksheet":
                raise CannotCarry
            sheets.append(sheet)
            left -= members
    if book.styles_path in left and _only_grew(old.part_text(old.styles_path), book.part_text(book.styles_path)):
        left.discard(book.styles_path)
    left -= {p for p in left if p in draft.removed_parts and p.startswith("xl/")}  # a picture of a replaced sheet
    text, original = (_LISTS_RE.sub("", sc._with_rel_prefix(b.text())[0]) for b in (book, old))
    if left or text != original or "workbookProtection" in text:
        raise CannotCarry
    return sheets


def plan_sheets(draft: DocumentDraft, built: bytes, paths: set[str]) -> SheetPatch | None:
    """How to bring the changed sheets into the loaded add-in; None when only names of parts changed."""
    changed = changed_sheets(draft, paths)
    book = sc.book_of(draft)
    assert book is not None
    old = sc.Book(_original(draft), book.path)
    before = {n.name.casefold(): n for n in old.names if n.local is None}
    after = {n.name.casefold(): n for n in book.names if n.local is None}
    if before.keys() - after.keys():
        raise CannotCarry
    fresh = {n for n, d in after.items() if n not in before or before[n] != d}
    if not changed and not fresh:
        return None

    together = _together(draft, book, after, {s.name.casefold() for s in changed})
    # A name of one sheet that changed alone: its sheet is copied for it.
    for index, sheet in enumerate(book.sheets):
        have = [n for n in old.names if n.local == index]
        if sheet.name.casefold() not in together and have != [n for n in book.names if n.local == index]:
            raise CannotCarry
    names: list[BookName] = []
    for key, name in after.items():
        info = sc.scan_formula(name.formula)
        if name.builtin or name.placeholder:
            continue
        if key in fresh or info.sheets() & together:
            attrs = dict(name.attrs)
            if attrs.keys() & {"function", "vbProcedure", "xlm", "macro"}:
                raise CannotCarry
            names.append(BookName(name.name, "=" + name.formula, attrs.get("hidden") in ("1", "true")))
    sheets: list[SheetState] = []
    for sheet in book.sheets:
        if sheet.name.casefold() not in together:
            continue
        if sheet.kind != "worksheet" or not sheet.code_name or _CONTROLS_RE.search(book.part_text(sheet.part)):
            raise CannotCarry
        sheets.append(
            SheetState(
                sheet.name, sheet.code_name, _VISIBLE[sheet.state.casefold()], sheet.index < len(old.sheets),
                tuple(sp.sheet_tables(draft, sheet.part)), tuple(_shape_macros(draft, sheet.part)),
            )
        )
    return SheetPatch(
        _carrier(built, book.path), tuple(sheets), tuple(s.name for s in book.sheets), tuple(names),
        tuple(n.name for n in names if n.name.casefold() in before),
    )


def _shape_macros(draft: DocumentDraft, sheet_part: str) -> list[tuple[str, str]]:
    out = []
    for tail, member in sp.related_parts(draft, sheet_part):
        part = draft.xml_part_by_path(member) if tail == "drawing" else None
        for macro, name in re.findall(
            r'<xdr:\w+\b[^>]*?\smacro="([^"]+)"[^>]*>\s*<xdr:nv\w+>\s*<xdr:cNvPr\b[^>]*?\sname="([^"]*)"',
            (part.text or "") if part is not None else "",
        ):
            out.append((rs.unescape(name), rs.unescape(macro).rpartition("!")[2]))
    return out


def _together(
    draft: DocumentDraft, book: sc.Book, names: dict[str, sc.DefinedName], changed: set[str]
) -> set[str]:
    """``changed`` (casefolded) and every sheet that refers to one of them or is referred to, and so on."""
    reach = {key: sc.scan_formula(n.formula).sheets() for key, n in names.items()}
    tables = {
        t.casefold(): s.name.casefold() for s in book.sheets if s.part for t in sp.sheet_tables(draft, s.part)
    }
    links: dict[str, set[str]] = {}
    for sheet in book.sheets:
        own = sheet.name.casefold()
        links.setdefault(own, set())
        if not sheet.part:
            continue
        info = sc.sheet_dependencies(
            book.part_text(sheet.part),
            sp.part_formulas(draft, sheet.part) + [n.formula for n in book.names if n.local == sheet.index],
        )
        words = info.names()
        others = info.sheets().union(*(reach[w] for w in words if w in reach))
        others |= {tables[w] for w in words if w in tables}
        for other in others - {own}:
            links[own].add(other)
            links.setdefault(other, set()).add(own)
    known = {s.name.casefold() for s in book.sheets}
    todo, together = list(changed), set()
    while todo:
        sheet = todo.pop()
        if sheet in known and sheet not in together:
            together.add(sheet)
            todo += links.get(sheet, ())
    return together


def _carrier(built: bytes, book_path: str) -> bytes:
    """``built`` as a workbook without code and ribbon whose sheets all show (Excel copies no very hidden one)."""
    out = BytesIO()
    with zipfile.ZipFile(BytesIO(built)) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as made:

        def text_of(path: str) -> str:
            return xml_codec.decode_xml(source.read(path)).text

        def unlinked(path: str, *kinds: str) -> str:
            text = text_of(path)
            for rid, kind, _target in rs.relationships(text):
                if kind.endswith(kinds):
                    text = rs.remove_relationship(text, rid)
            return text

        types = text_of(_TYPES)
        if _ADDIN_TYPE not in types:
            raise CannotCarry
        book_rels = rs.relationships_path(book_path)
        book = re.sub(r"(<(?:\w+:)?sheet\b[^>]*?)\sstate=\"\w+\"", r"\1", text_of(book_path))
        edited = {
            _TYPES: re.sub(r'<Override\b[^>]*"/xl/vba[^>]*/>', "", types.replace(_ADDIN_TYPE, _BOOK_TYPE)),
            _ROOT_RELS: unlinked(_ROOT_RELS, "/relationships/ui/extensibility"),
            book_rels: unlinked(book_rels, "/vbaProject"),
            book_path: re.sub(r"\s(?:firstSheet|activeTab)=\"\d+\"", "", book),
        }
        for info in source.infolist():
            name = info.filename
            if name.lower().startswith(("customui/", "xl/vba", "xl/_rels/vba")):
                continue
            text = edited.get(name)
            if text is None and _DRAWING_RE.fullmatch(name):
                # A link to the carrier would stay in the add-in, whatever macro the shape is given.
                text = _MACRO_RE.sub(r'\1macro=""', text_of(name))
            data = source.read(name) if text is None else re.sub(r"^\s*<\?xml.*?\?>", "", text).encode("utf-8")
            made.writestr(name, data)
    return out.getvalue()
