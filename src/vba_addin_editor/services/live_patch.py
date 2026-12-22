"""Plan an instant update of an add-in Excel has loaded: no close, no reopen.

Reopening an add-in costs Excel most of a second at best, so a save is applied
to the add-in Excel has open:

- code (macros, classes, UserForms, renames, deletions, references) changes in
  the loaded VBA project, through the VBA object model;
- the whole ribbon comes from a tiny ribbon-only add-in, the *overlay*, whose
  callbacks name the add-in's workbook. Any ribbon change is a new overlay;
- worksheets that came with an export are copied from a workbook opened for a
  moment (``live_sheets``).

All need the add-in loaded in a special way once (*primed*): read-only, so
Excel does not lock the file, and from a copy whose own ribbon is hidden:
buttons pinned to Excel's Quick Access Toolbar are found only there.
The file on disk is never changed for this.

This module is pure: it decides and builds. ``platform.office_live`` carries it
out, ``SaveService`` drives it. Anything not certain to work in place gives
None here, and the save reloads the add-in as before.
"""

from __future__ import annotations

import io
import os
import re
import zipfile
from dataclasses import dataclass, replace
from xml.sax.saxutils import quoteattr

from vba_addin_editor.adapters import pyopenvba_adapter as pa
from vba_addin_editor.adapters import xml_codec
from vba_addin_editor.adapters.ooxml_package_adapter import OoxmlPackageAdapter, PackageError
from vba_addin_editor.domain.changes import ChangeSet
from vba_addin_editor.domain.document import (
    DocumentDraft,
    LibraryReference,
    ModuleDisplayKind,
    ModuleDraft,
    XmlPartDraft,
)
from vba_addin_editor.services import live_sheets
from vba_addin_editor.services import ribbon_service as rs

PREFIX = "vbaaelive"
HIDDEN = "urn:vbaae:live:hidden"  # declared by the hidden ribbon of a primed copy
_ROOT_RELS = "_rels/.rels"
_TYPES = "[Content_Types].xml"
_RIBBON_REL = "/relationships/ui/extensibility"
_REL_2010 = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
_OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

_SUB = r"^[ \t]*(?:(?:Public|Private|Friend|Static)[ \t]+)*Sub[ \t]+"
_OPEN_RE = re.compile(_SUB + r"Workbook_Open\b", re.IGNORECASE | re.MULTILINE)
_AUTO_OPEN_RE = re.compile(_SUB + r"Auto_Open\b", re.IGNORECASE | re.MULTILINE)
_BEFORE_CLOSE_RE = re.compile(_SUB + r"Workbook_BeforeClose\b", re.IGNORECASE | re.MULTILINE)
_ACTIVATE_TAB_RE = re.compile(r"\bActivateTab\b", re.IGNORECASE)
# The VBA editor writes this one itself, for every WithEvents variable.
_HELP_ID_RE = re.compile(r"^[ \t]*Attribute[ \t]+\w+\.VB_VarHelpID\b.*\n?", re.IGNORECASE | re.MULTILINE)
_ATTRIBUTE_RE = re.compile(r"^[ \t]*Attribute[ \t]+\w.*\n?", re.IGNORECASE | re.MULTILINE)
_HEADER_RE = re.compile(r"^[ \t]*Attribute[ \t]+(VB_\w+)[ \t]*=[ \t]*(.*?)[ \t]*$", re.IGNORECASE | re.MULTILINE)


class _NeedsReload(Exception):
    """This cannot be done in the loaded add-in."""


@dataclass(frozen=True)
class LiveSession:
    """What Excel has loaded for a primed add-in, and has been given since."""

    token: str
    sha256: str  # the saved file Excel's copy corresponds to
    overlay: int = 0  # number of the overlay it has open, 0 for none
    own_ribbon: bool = False  # loaded with its own ribbon: only code changes in place
    stale_pins: bool = False  # a pinned button changed: Excel's toolbar has it as it was


@dataclass(frozen=True)
class PrimePlan:
    token: str
    package: bytes | None  # what Excel loads instead of the saved file; None: the file itself
    overlay: bytes | None  # its ribbon, as overlay number 1
    own_ribbon: bool = False


@dataclass(frozen=True)
class ModulePatch:
    """New code for the module ``name``: a line edit, or with ``source`` an import of the whole module."""

    name: str
    old: str | None  # None: a new module
    new: str
    source: bytes | None = None  # the .bas, .cls or .frm file
    suffix: str = ""
    binary: bytes | None = None  # the .frx file of a form


@dataclass(frozen=True)
class LivePatch:
    token: str
    modules: tuple[ModulePatch, ...] = ()
    removed: tuple[str, ...] = ()
    renamed: tuple[tuple[str, str], ...] = ()  # old name, new name
    references: tuple[LibraryReference, ...] = ()
    # Document modules with a Workbook_BeforeClose before, a Workbook_Open after.
    before_close: frozenset[str] = frozenset()
    open: frozenset[str] = frozenset()
    overlay: bytes | None = None  # the overlay add-in to show; None for none
    overlay_number: int = 0  # 0 without an overlay
    keep_overlay: bool = False  # the one that is open already shows this
    stale_pins: bool = False  # see LiveSession
    sheets: live_sheets.SheetPatch | None = None
    sheet_modules: tuple[ModulePatch, ...] = ()  # the code of those sheets, once they are there

    @property
    def changes_code(self) -> bool:
        return bool(self.modules or self.removed or self.renamed or self.references or self.sheets)


def overlay_name(token: str, number: int) -> str:
    # Excel opens no two workbooks of one name: consecutive overlays differ.
    return f"vbaae-live-{token}-{number}.xlam"


def effective_ribbon(draft: DocumentDraft) -> XmlPartDraft | None:
    """The customUI part Excel reads: ``customUI14`` wins over ``customUI``."""
    parts = rs.ribbon_parts(draft)
    return next((p for p in parts if "customui14" in p.path.lower()), parts[0] if parts else None)


def _saves_itself(body: str) -> bool:
    """Does this code save its own workbook? Loaded read-only, it could not."""
    lowered = body.casefold()
    if "save" not in lowered and "changefileaccess" not in lowered:
        return False
    own = {"thisworkbook", "workbooks(thisworkbook.name)"}
    own |= {m.casefold() for m in re.findall(r"\bSet[ \t]+(\w+)[ \t]*=[ \t]*ThisWorkbook[ \t]*(?:$|['\n:])",
                                             body, re.IGNORECASE | re.MULTILINE)}
    saving = re.compile(r"([\w.()]*)\.(?:save|saveas|changefileaccess)(?!\w)")
    blocks: list[str] = []
    for line in lowered.splitlines():
        code = line.strip()
        if code.startswith("with "):
            blocks.append("".join(code[5:].split("'", 1)[0].split()))
        elif code.startswith("end with") and blocks:
            blocks.pop()
        for target in saving.findall(re.sub(r"\s*([.()])\s*", r"\1", code.split("'", 1)[0])):
            if (target or (blocks[-1] if blocks else "")) in own:
                return True
    return False


def _can_live_in_place(draft: DocumentDraft) -> bool:
    if draft.baseline.extension.lower() != ".xlam":
        return False
    if draft.baseline.safety.signature_present or draft.baseline.package_safety.opc_signature_present:
        return False
    return not any(
        _saves_itself(m.body)
        or (m.project_item_kind == "document" and re.search(r"\bMe[ \t]*\.[ \t]*Save(?:As)?\b", m.body, re.IGNORECASE))
        for m in draft.final_module_state()
    )


def runs_code_at_load(draft: DocumentDraft) -> bool:
    """Does loading the add-in do something of its own (``Auto_Open``, ``Workbook_Open``, ``onLoad``)?"""
    ribbon = effective_ribbon(draft)
    root = rs.root_element(ribbon.text or "") if ribbon is not None else None
    return (root is not None and root.attr("onLoad") is not None) or any(
        _OPEN_RE.search(m.body) or _AUTO_OPEN_RE.search(m.body) for m in draft.final_module_state()
    )


# -- the ribbon ------------------------------------------------------------------


def _local(name: str) -> str:
    return name.rpartition(":")[2]


def overlay_ribbon(text: str, book: str, namespace: str, *, own_tab_ids: bool = False) -> str:
    """The add-in's ribbon XML for another file: every callback names ``book``.

    Tabs get ids the next overlay shares. It opens before the last one closes,
    so the tab the user is on is never gone and stays selected. ``own_tab_ids``
    leaves them alone, for code that calls ``ActivateTab`` with them.
    """
    root = rs.root_element(text)
    if root is None or _local(root.name) != "customUI":
        raise _NeedsReload
    elements = rs.element_tree(text)
    at = root.start + 1 + len(root.name)
    edits = [(at, at, f" xmlns:{PREFIX}={quoteattr(namespace)}")]
    for e in elements:
        for name, value, offset in e.attrs:
            macro = rs.unescape(value)
            if rs.is_callback_attribute(name) and macro.strip() and "!" not in macro:
                target = "'" + book.replace("'", "''") + "'!" + macro
                # quoteattr picks the quotes; the value's own are replaced with it.
                edits.append((offset - 1, offset + len(value) + 1, quoteattr(target)))
            elif name == "id" and _local(e.name) == "tab" and not own_tab_ids:
                parent = elements[e.parent] if e.parent >= 0 else None
                if parent is None or _local(parent.name) != "tabs" or _local(elements[parent.parent].name) != "ribbon":
                    continue  # a contextual tab, or one in the File menu
                found = re.search(r"id\s*=\s*[\"']$", text[e.start : offset])
                if found is None:
                    raise _NeedsReload
                edits.append((e.start + found.start(), offset, f"idQ={text[offset - 1]}{PREFIX}:"))
    out: list[str] = []
    at = 0
    for first, past, new in sorted(edits):
        out += [text[at:first], new]
        at = past
    return "".join([*out, text[at:]])


def _ribbon_link(source: zipfile.ZipFile) -> tuple[str, str] | None:
    """(relationship type, part) of the ribbon Excel reads from this package."""
    links = [
        (kind, rs.relationship_target_path("", target))
        for _id, kind, target in rs.relationships(xml_codec.decode_xml(source.read(_ROOT_RELS)).text)
        if kind.endswith(_RIBBON_REL)
    ]
    if not links:
        return None
    kind, path = next((link for link in links if link[0] == _REL_2010), links[0])
    if path is None or path not in source.namelist():
        raise _NeedsReload
    return kind, path


def _ribbon_text(source: zipfile.ZipFile, path: str) -> str:
    """The ribbon XML without its declaration (what is made from it is UTF-8)."""
    text = re.sub(r"^\s*<\?xml.*?\?>", "", xml_codec.decode_xml(source.read(path)).text, flags=re.DOTALL)
    if "<!DOCTYPE" in text:
        raise _NeedsReload
    return text


def overlay_package(package: bytes, book: str, namespace: str, *, own_tab_ids: bool = False) -> bytes | None:
    """An add-in of one empty sheet and no code that shows the ribbon (and images) of ``package``.

    None when ``package`` has no ribbon.
    """
    with zipfile.ZipFile(io.BytesIO(package)) as source:
        names = set(source.namelist())

        def text_of(path: str) -> str:
            return xml_codec.decode_xml(source.read(path)).text

        link = _ribbon_link(source)
        if link is None:
            return None
        kind, path = link
        text = _ribbon_text(source, path)
        parts: dict[str, bytes] = {
            path: (_XML + overlay_ribbon(text, book, namespace, own_tab_ids=own_tab_ids)).encode("utf-8")
        }
        types: dict[str, str] = {}
        own_rels = rs.relationships_path(path)
        if own_rels in names:
            parts[own_rels] = source.read(own_rels)
            declared = text_of(_TYPES)
            for _id, _kind, target in rs.relationships(text_of(own_rels)):
                image = rs.relationship_target_path(path, target)
                if image is None or image not in names:
                    continue
                parts[image] = source.read(image)
                extension = image.rpartition(".")[2]
                types[f"/{image}"] = (
                    rs.override_content_type(declared, f"/{image}")
                    or rs.default_content_type(declared, extension)
                    or f"image/{extension.lower()}"
                )
    images = "".join(
        f"<Override PartName={quoteattr(name)} ContentType={quoteattr(content)}/>" for name, content in types.items()
    )
    frame = {
        _TYPES: (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" '
            'ContentType="application/vnd.ms-excel.addin.macroEnabled.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/'
            f'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>{images}</Types>'
        ),
        _ROOT_RELS: (
            f'<Relationships xmlns="{_PACKAGE_REL}">'
            f'<Relationship Id="rId1" Type="{_OFFICE_REL}/officeDocument" Target="xl/workbook.xml"/>'
            f'<Relationship Id="rId2" Type="{kind}" Target={quoteattr(path)}/></Relationships>'
        ),
        "xl/workbook.xml": (
            f'<workbook xmlns="{_SHEET_NS}" xmlns:r="{_OFFICE_REL}">'
            '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{_PACKAGE_REL}">'
            f'<Relationship Id="rId1" Type="{_OFFICE_REL}/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>"
        ),
        "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{_SHEET_NS}"><sheetData/></worksheet>',
    }
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in frame.items():
            zf.writestr(name, _XML + content)
        for name, data in parts.items():
            zf.writestr(name, data)
    return out.getvalue()


def hidden_ribbon(text: str) -> str | None:
    """The add-in's own ribbon with nothing of it to see; None when nothing is left.

    Excel finds a pinned button by the add-in's path and the button's id, also
    in a hidden tab. Only tabs stay, without ``onLoad``: the ribbon object the
    add-in gets has to be the overlay's, which shows.
    """
    elements = rs.element_tree(text)
    root = rs.root_element(text)
    if root is None:
        raise _NeedsReload
    edits: list[tuple[int, int, str]] = []
    gone: list[tuple[int, int]] = []
    tabs = 0

    def drop_attributes(e: rs.RibbonElement, names: set[str]) -> None:
        for name, value, offset in e.attrs:
            if name in names:
                found = re.search(rf"\s+{re.escape(name)}\s*=\s*[\"']$", text[e.start : offset])
                if found is None:
                    raise _NeedsReload
                edits.append((e.start + found.start(), offset + len(value) + 1, ""))

    def hide(e: rs.RibbonElement) -> None:
        drop_attributes(e, {"visible", "getVisible"})
        at = e.start + 1 + len(e.name)
        edits.append((at, at, ' visible="false"'))

    drop_attributes(root, {"onLoad"})
    at = root.start + 1 + len(root.name)
    edits.append((at, at, f' xmlns:{PREFIX}="{HIDDEN}"'))
    for e in elements:
        if e.index == root.index or any(start <= e.start < end for start, end in gone):
            continue
        parent = elements[e.parent] if e.parent >= 0 else root
        name, above = _local(e.name), _local(parent.name)
        remove = (above == "customUI" and name != "ribbon") or (above == "ribbon" and name != "tabs")
        if above == "tabs":
            # A tab shared by its idQ would hide the overlay's as well.
            if e.attr("id") is not None:
                hide(e)
            elif e.attr("idMso") is not None:
                drop_attributes(e, {"visible", "getVisible", "label", "getLabel"})
            else:
                remove = True
            tabs += not remove
        elif above == "tab" and parent.attr("idMso") is not None:
            if e.attr("id") is not None:
                hide(e)
            else:
                remove = True
        if remove:
            gone.append((e.start, e.end))
            edits.append((e.start, e.end, ""))
    if not tabs:
        return None
    out: list[str] = []
    at = 0
    for first, past, new in sorted(edits):
        out += [text[at:first], new]
        at = past
    return "".join([*out, text[at:]])


def control_ids(text: str) -> dict[str, str]:
    """The markup of every control with an id of its own."""
    return {rs.unescape(e.attr("id") or ""): text[e.start : e.end] for e in rs.element_tree(text) if e.attr("id")}


def _primed_package(package: bytes, adapter: OoxmlPackageAdapter, pins: frozenset[str]) -> bytes | None:
    """``package`` with its own ribbon hidden; None when that would lose a pinned button."""
    with zipfile.ZipFile(io.BytesIO(package)) as source:
        link = _ribbon_link(source)
        if link is None:
            return package
        text = _ribbon_text(source, link[1])
        hidden = hidden_ribbon(text)
        if pins & control_ids(text).keys() - control_ids(hidden or "").keys():
            return None
        if hidden is not None:
            return adapter.build_package(package, {link[1]: (_XML + hidden).encode("utf-8")})
        decoded = xml_codec.decode_xml(source.read(_ROOT_RELS))
    rels = decoded.text
    for rid, kind, _target in rs.relationships(rels):
        if kind.endswith(_RIBBON_REL):
            rels = rs.remove_relationship(rels, rid)
    raw = xml_codec.encode_xml(rels, encoding=decoded.encoding, bom=decoded.bom, newline=decoded.newline)
    return adapter.build_package(package, {_ROOT_RELS: raw})


def _namespace(token: str) -> str:
    return f"urn:vbaae:live:{token}"


def _overlay_of(draft: DocumentDraft, package: bytes, token: str) -> bytes | None:
    own_tab_ids = any(_ACTIVATE_TAB_RE.search(m.body) for m in draft.final_module_state())
    try:
        return overlay_package(package, draft.baseline.path.name, _namespace(token), own_tab_ids=own_tab_ids)
    except (KeyError, zipfile.BadZipFile, xml_codec.XmlCodecError) as exc:
        raise _NeedsReload from exc


def _package_changes(draft: DocumentDraft, changes: ChangeSet) -> tuple[bool, set[str]]:
    """Does this save change the ribbon, and which other parts of the package?"""
    paths = {p.path for p in draft.changed_xml_parts()} | {p.path for p in draft.binary_parts}
    paths |= {p.path for p in changes.parts_removed}
    ribbon = {p for p in paths if p.lower().startswith("customui/") or rs.is_ribbon_part(p)}
    return bool(ribbon), paths - ribbon - ({_ROOT_RELS, _TYPES} if ribbon else set())


def _sheet_patch(draft: DocumentDraft, built: bytes, paths: set[str]) -> live_sheets.SheetPatch | None:
    if not paths:
        return None
    try:
        return live_sheets.plan_sheets(draft, built, paths)
    except (live_sheets.CannotCarry, KeyError, zipfile.BadZipFile) as exc:
        raise _NeedsReload from exc


# -- the code --------------------------------------------------------------------


def _header(draft: DocumentDraft, module: ModuleDraft) -> dict[str, str]:
    text = module.hidden_header
    if not text:
        text = next((m.hidden_header for m in draft.baseline.modules if m.id == module.id), "")
    return {name: value for name, value in _HEADER_RE.findall(text)}


def _imported(draft: DocumentDraft, module: ModuleDraft, old: str | None) -> ModulePatch:
    """``module`` as the file the VBA editor's Import takes, hidden attributes and all."""
    name = module.current_name
    storage = draft.form_storage_of(module) if draft.is_form(module) else None
    standard = module.kind == ModuleDisplayKind.STANDARD
    if draft.is_form(module) and storage is None:
        raise _NeedsReload
    if storage is None and not standard and (
        module.project_item_kind != "class" and module.kind != ModuleDisplayKind.CLASS
    ):
        raise _NeedsReload  # a sheet's or the workbook's own module cannot be imported
    header = {"VB_Name": f'"{name}"'}
    if not standard:
        header |= {
            "VB_GlobalNameSpace": "False",
            "VB_Creatable": "False",
            "VB_PredeclaredId": "True" if storage is not None else "False",
            "VB_Exposed": "False",
        }
    own = _header(draft, module)
    # The others (VB_Base, VB_Customizable, ...) are only written inside a project.
    header |= {k: own[k] for k in (*header, "VB_Description", "VB_HelpID") if k in own and k != "VB_Name"}
    text = "".join(f"Attribute {k} = {v}\n" for k, v in header.items()) + module.body
    binary = None
    if storage is not None:
        suffix = ".frm"
        try:
            designer, binary = pa.export_form_files(storage, name, draft.baseline.code_page)
        except pa.AdapterError as exc:
            raise _NeedsReload from exc
        text = designer + text
    elif standard:
        suffix = ".bas"
    else:
        suffix = ".cls"
        text = "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n" + text
    try:
        source = text.replace("\r\n", "\n").replace("\n", "\r\n").encode("mbcs", "strict")
    except (UnicodeEncodeError, LookupError) as exc:
        raise _NeedsReload from exc
    return ModulePatch(name, old, _ATTRIBUTE_RE.sub("", module.body), source, suffix, binary)


def _module_patches(draft: DocumentDraft, apart: frozenset[str] = frozenset()) -> tuple[ModulePatch, ...]:
    """Every changed or new module but those named in ``apart`` (casefolded)."""
    out: list[ModulePatch] = []
    layouts = {m.id for m in draft.changed_form_layouts()}
    edited = {m.id: m for m in [*draft.changed_existing_modules(), *draft.changed_form_layouts()]}
    for m in edited.values():
        if m.current_name.casefold() in apart:
            continue
        old = _HELP_ID_RE.sub("", m.original_body or "")
        new = _HELP_ID_RE.sub("", m.body)
        # The object model neither shows nor takes hidden Attribute lines; an import does.
        if m.id in layouts or _ATTRIBUTE_RE.search(old) or _ATTRIBUTE_RE.search(new):
            out.append(_imported(draft, m, old))
        else:
            out.append(ModulePatch(m.current_name, old, new))
    out += [_imported(draft, m, None) for m in draft.new_modules() if m.current_name.casefold() not in apart]
    return tuple(out)


def _sheet_module(draft: DocumentDraft, code_name: str) -> ModulePatch:
    """The whole code of a sheet Excel gets as a new one, with an empty module."""
    module = draft.find_current(code_name)
    if module is None or module.is_deleted or module.project_item_kind != "document":
        raise _NeedsReload
    body = _HELP_ID_RE.sub("", module.body)
    if _ATTRIBUTE_RE.search(body):
        raise _NeedsReload
    return ModulePatch(module.current_name, "", body)


def _code_patch(draft: DocumentDraft, token: str, sheets: live_sheets.SheetPatch | None = None) -> LivePatch:
    sheet_modules = tuple(_sheet_module(draft, s.code_name) for s in sheets.sheets) if sheets is not None else ()
    documents = {m.id for m in draft.modules if m.project_item_kind == "document"}
    return LivePatch(
        token,
        modules=_module_patches(draft, frozenset(m.name.casefold() for m in sheet_modules)),
        removed=tuple(m.origin_name or m.current_name for m in draft.deleted_original_modules()),
        renamed=tuple((m.origin_name or "", m.current_name) for m in draft.changed_names()),
        references=tuple(draft.added_references),
        before_close=frozenset(
            m.current_name.casefold()
            for m in draft.modules
            if m.id in documents and _BEFORE_CLOSE_RE.search(m.original_body or "")
        ),
        open=frozenset(
            m.current_name.casefold() for m in draft.modules if m.id in documents and _OPEN_RE.search(m.body)
        ),
        sheets=sheets,
        sheet_modules=sheet_modules,
    )


# -- a save ------------------------------------------------------------------------


def plan_prime(
    draft: DocumentDraft,
    changes: ChangeSet,
    built: bytes,
    adapter: OoxmlPackageAdapter,
    *,
    pins: frozenset[str] = frozenset(),
) -> PrimePlan | None:
    """How to load the file ``built`` so later saves need no reload; None: load it plainly.

    Only worth it when this save is of a kind that goes in place: a primed load
    takes Excel longer than a plain one. ``pins``: ids of its buttons on Excel's
    own toolbar. When the hidden ribbon cannot have one of them, the add-in
    keeps its ribbon and only its code changes in place.
    """
    token = os.urandom(4).hex()
    try:
        if not _can_live_in_place(draft):
            return None
        ribbon_changes, others = _package_changes(draft, changes)
        _code_patch(draft, token, _sheet_patch(draft, built, others))
        overlay = _overlay_of(draft, built, token)
        if overlay is None:
            return PrimePlan(token, None, None)
        package = _primed_package(built, adapter, pins)
        if package is None:
            return None if ribbon_changes else PrimePlan(token, None, None, own_ribbon=True)
        return PrimePlan(token, package, overlay)
    except (_NeedsReload, PackageError, KeyError, xml_codec.XmlCodecError):
        return None


def plan_patch(
    draft: DocumentDraft,
    changes: ChangeSet,
    session: LiveSession | None,
    built: bytes,
    pins: frozenset[str] = frozenset(),
) -> LivePatch | None:
    """What to change in the primed add-in for this save of ``built``, or None when it needs a reload."""
    if session is None or session.sha256 != draft.baseline.file_fingerprint.sha256:
        return None
    try:
        if not _can_live_in_place(draft):
            return None
        ribbon_changes, others = _package_changes(draft, changes)
        sheets = _sheet_patch(draft, built, others)
        patch = replace(_code_patch(draft, session.token, sheets), stale_pins=session.stale_pins)
        ribbon = effective_ribbon(draft)
        # Changed code loses its variables, the ribbon object onLoad gave it among
        # them, and may give other labels: such a ribbon is loaded again.
        stale = patch.changes_code and ribbon is not None and any(
            rs.is_callback_attribute(name) and not name.startswith("on") or name == "onLoad"
            for e in rs.element_tree(ribbon.text or "")
            for name, _v, _o in e.attrs
        )
        if not ribbon_changes and not stale:
            return replace(patch, overlay_number=session.overlay, keep_overlay=True)
        if session.own_ribbon:
            return None
        if ribbon is not None and pins:
            before, after = control_ids(ribbon.original_text or ""), control_ids(ribbon.text or "")
            patch = replace(patch, stale_pins=patch.stale_pins or any(before.get(i) != after.get(i) for i in pins))
        overlay = _overlay_of(draft, built, session.token)
        return replace(patch, overlay=overlay, overlay_number=session.overlay + 1 if overlay is not None else 0)
    except _NeedsReload:
        return None

