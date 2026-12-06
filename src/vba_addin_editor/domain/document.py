"""Core domain models: snapshot (immutable open-time state) and draft (editable)."""

from __future__ import annotations

import copy
import uuid
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Literal

HostKind = Literal["excel", "powerpoint"]
Extension = Literal[".xlam", ".ppam", ".pptm"]


class ModuleDisplayKind:
    """UI-facing module classification (plan section 3.6)."""

    STANDARD = "standard"
    CLASS = "class"
    AMBIGUOUS = "ambiguous"  # existing kind=other with unproven subtype


@dataclass(frozen=True)
class FileFingerprint:
    """SHA-256 plus size are the authority; mtime is diagnostic only."""

    sha256: str
    size: int
    mtime_ns: int
    # Set only for a file this process wrote and read back: (volume, file id,
    # size, mtime_ns). While the path still has that identity its content is
    # known without re-reading it.
    written_identity: tuple[int, int, int, int] | None = field(default=None, compare=False)

    def content_equal(self, other: FileFingerprint) -> bool:
        return self.sha256 == other.sha256 and self.size == other.size


@dataclass(frozen=True)
class ProjectSafetyInfo:
    signature_present: bool
    signature_kinds: tuple[str, ...]
    writable: bool
    # Open-time advisory only. Never use as a live Save/close gate.
    host_process_running: bool
    host_process_probe_failed: bool = False


@dataclass(frozen=True)
class PackageSafetyInfo:
    """OPC/package-level signature state (separate from the VBA signature)."""

    opc_signature_present: bool = False
    signature_part_names: tuple[str, ...] = ()


@dataclass(frozen=True)
class ModuleSnapshot:
    id: str
    original_name: str
    kind: str  # ModuleDisplayKind value
    pyopenvba_kind: str  # "standard" | "other"
    full_source: str
    hidden_header: str
    body: str
    is_read_only: bool
    is_private: bool
    destructive_ops_safe: bool
    ends_with_newline: bool
    can_delete: bool = False
    can_rename: bool = False
    restriction_reason: str | None = None
    stream_name: str = ""
    project_item_kind: str = "unknown"


class _XmlPartHealth:
    """Health derived from the single baseline diagnostic source of truth."""

    open_problem: str | None

    @property
    def editable(self) -> bool:
        return self.open_problem is None

    @property
    def well_formed_on_open(self) -> bool:
        return self.open_problem is None


@dataclass(frozen=True)
class XmlPartSnapshot(_XmlPartHealth):
    """Immutable open-time state of one editable XML package part."""

    path: str  # exact ZIP member name, no leading "/"
    text: str | None  # LF-normalized; None when the baseline cannot be decoded
    encoding: str | None  # canonical payload codec; None when decoding failed
    bom: bytes
    newline: str  # dominant original newline: "\n" or "\r\n"
    original_sha256: str
    original_size: int
    is_relationships_part: bool
    is_content_types_part: bool
    open_problem: str | None = None


@dataclass(frozen=True)
class FormStorage:
    """A UserForm's designer storage, byte for byte.

    ``streams`` holds every stream under the form's storage by its path
    relative to that storage (``f``, ``o``, ``\\x03VBFrame``, ``i05/f`` ...);
    ``storages`` the 16-byte class id of the form's own storage (path ``""``)
    and of each storage under it, since a container is bound by its CLSID.
    Copying both copies the whole layout, pictures and fonts included: nothing
    is re-encoded, which an ``.frm``/``.frx`` export and import cannot promise.
    """

    streams: tuple[tuple[str, bytes], ...]
    storages: tuple[tuple[str, bytes], ...] = (("", bytes(16)),)

    def stream(self, path: str) -> bytes | None:
        return next((data for name, data in self.streams if name == path), None)

    @property
    def nbytes(self) -> int:
        return sum(len(data) for _name, data in self.streams)


@dataclass(frozen=True)
class FormControlSnapshot:
    """One UserForm control as read from its designer storage."""

    name: str
    kind: str  # "MSForms.TextBox", ...
    properties: tuple[tuple[str, str], ...]  # stored (non-default) properties
    children: tuple[FormControlSnapshot, ...] = ()
    # Geometry in points, relative to the container.
    left: float = 0.0
    top: float = 0.0
    width: float | None = None
    height: float | None = None
    caption: str | None = None
    tip: str | None = None
    # (face, points, bold) when the control keeps a font of its own.
    font: tuple[str, float, bool] | None = None
    # True when a font can be set on it (its record keeps a TextProps); a Frame,
    # an Image, a SpinButton... keep none, and pyOpenVBA refuses set_font.
    can_set_font: bool = False
    # False for parts a designer edit must leave alone (a MultiPage's TabStrip, its pages).
    editable: bool = True

    @property
    def short_kind(self) -> str:
        return self.kind.rsplit(".", 1)[-1]


@dataclass(frozen=True)
class FormDesignSnapshot:
    """One UserForm's layout as stored in its designer storage."""

    name: str
    properties: tuple[tuple[str, str], ...] = ()
    controls: tuple[FormControlSnapshot, ...] = ()
    problem: str | None = None  # set when the designer streams could not be read
    # The exact designer storage; None when it could not be read.
    storage: FormStorage | None = field(default=None, compare=False, repr=False)
    caption: str = ""
    width: float | None = None  # inside size, in points
    height: float | None = None

    def control_count(self) -> int:
        def count(items: tuple[FormControlSnapshot, ...]) -> int:
            return sum(1 + count(c.children) for c in items)

        return count(self.controls)

    def walk(self) -> list[FormControlSnapshot]:
        out: list[FormControlSnapshot] = []

        def visit(items: tuple[FormControlSnapshot, ...]) -> None:
            for item in items:
                out.append(item)
                visit(item.children)

        visit(self.controls)
        return out

    def control(self, name: str) -> FormControlSnapshot | None:
        needle = name.casefold()
        return next((c for c in self.walk() if c.name and c.name.casefold() == needle), None)


@dataclass(frozen=True)
class DocumentSnapshot:
    path: Path
    host_kind: HostKind
    extension: Extension
    file_fingerprint: FileFingerprint
    project_name: str
    code_page: int
    safety: ProjectSafetyInfo
    modules: tuple[ModuleSnapshot, ...]
    xml_parts: tuple[XmlPartSnapshot, ...] = ()
    package_safety: PackageSafetyInfo = PackageSafetyInfo()
    forms: tuple[FormDesignSnapshot, ...] = ()
    # The exact package bytes file_fingerprint describes. Saves build and
    # verify from these instead of re-reading the file.
    package_bytes: bytes | None = field(default=None, compare=False, repr=False)

    def form(self, name: str) -> FormDesignSnapshot | None:
        needle = name.casefold()
        return next((f for f in self.forms if f.name.casefold() == needle), None)

    def orphan_form_names(self) -> frozenset[str]:
        """Case-folded names of UserForm layouts with no code module.

        Such a layout is left behind by other tools; saves keep it
        byte-identical, and no module may take its name (pyOpenVBA would
        bind the new module to the stale layout).
        """
        modules = {m.original_name.casefold() for m in self.modules}
        return frozenset(
            f.name.casefold() for f in self.forms if f.name.casefold() not in modules
        )


@dataclass
class ModuleDraft:
    id: str
    origin_name: str | None  # None => newly created
    current_name: str
    body: str
    kind: str
    pyopenvba_kind: str  # "standard" | "other"
    is_new: bool
    is_deleted: bool
    destructive_ops_safe: bool
    original_body: str | None = None  # for revert of existing modules
    can_delete: bool = False
    can_rename: bool = False
    restriction_reason: str | None = None
    stream_name: str = ""
    hidden_header: str = ""
    project_item_kind: str = "unknown"
    # A UserForm's designer storage when this draft adds the form or edits its
    # layout; None leaves an existing form's layout byte-identical.
    form_storage: FormStorage | None = None


@dataclass
class XmlPartDraft(_XmlPartHealth):
    """Editable state of one XML package part."""

    path: str
    text: str | None
    original_text: str | None
    encoding: str | None
    bom: bytes
    newline: str
    is_relationships_part: bool
    is_content_types_part: bool
    open_problem: str | None = None
    # Created by this draft: not in the package yet, added by the next save.
    is_new: bool = False

    def is_dirty(self) -> bool:
        return self.editable and (self.is_new or self.text != self.original_text)


@dataclass
class BinaryPartDraft:
    """A non-XML package member this draft adds (a ribbon icon image).

    Only new members are modelled: existing binary members are never edited
    and stay byte-identical.
    """

    path: str  # exact ZIP member name, no leading "/"
    data: bytes
    content_type: str


@dataclass(frozen=True)
class LibraryReference:
    """A registered type library the next save adds to the VBA project (Tools → References).

    Only additions are modelled, and only of registered libraries: the
    project's existing references are never edited.
    """

    name: str
    guid: str  # "{...}", as the libid has it
    major: int = 1
    minor: int = 0
    lcid: int = 0
    path: str = ""
    description: str = ""

    @property
    def libid(self) -> str:
        return f"*\\G{self.guid}#{self.major:x}.{self.minor:x}#{self.lcid}#{self.path}#{self.description}"

    def display(self) -> str:
        return self.description or self.name


@dataclass
class DocumentDraft:
    baseline: DocumentSnapshot
    modules: list[ModuleDraft] = field(default_factory=list)
    xml_parts: list[XmlPartDraft] = field(default_factory=list)
    signed_save_confirmed: bool = False
    binary_parts: list[BinaryPartDraft] = field(default_factory=list)
    # Existing package members the next save drops: today only ribbon images
    # nothing links to any more (icon_service decides; it never lists others).
    removed_parts: list[str] = field(default_factory=list)
    # Library references the next save adds (an export brings the ones its code needs).
    added_references: list[LibraryReference] = field(default_factory=list)

    # -- queries -------------------------------------------------------

    def module_by_id(self, module_id: str) -> ModuleDraft | None:
        return next((m for m in self.modules if m.id == module_id), None)

    def find_current(self, name: str) -> ModuleDraft | None:
        needle = name.casefold()
        return next(
            (m for m in self.modules if not m.is_deleted and m.current_name.casefold() == needle),
            None,
        )

    def deleted_original_modules(self) -> list[ModuleDraft]:
        return [m for m in self.modules if m.is_deleted and not m.is_new]

    def surviving_originals(self) -> list[ModuleDraft]:
        return [m for m in self.modules if not m.is_deleted and not m.is_new]

    def changed_names(self) -> list[ModuleDraft]:
        return [
            m
            for m in self.surviving_originals()
            if m.origin_name is not None and m.current_name.casefold() != m.origin_name.casefold()
        ]

    def new_modules(self) -> list[ModuleDraft]:
        return [m for m in self.modules if m.is_new and not m.is_deleted]

    def changed_existing_modules(self) -> list[ModuleDraft]:
        return [m for m in self.surviving_originals() if m.body != m.original_body]

    def baseline_form(self, module: ModuleDraft) -> FormDesignSnapshot | None:
        """The layout an existing UserForm module had when the file was opened."""
        if module.is_new or module.project_item_kind != "userform":
            return None
        return self.baseline.form(module.origin_name or module.current_name)

    def form_storage_of(self, module: ModuleDraft) -> FormStorage | None:
        """The designer storage a save leaves for ``module``; None when it is no form."""
        if module.form_storage is not None:
            return module.form_storage
        form = self.baseline_form(module)
        return form.storage if form is not None else None

    def is_form(self, module: ModuleDraft) -> bool:
        return module.project_item_kind == "userform" or module.form_storage is not None

    def new_forms(self) -> list[ModuleDraft]:
        return [m for m in self.new_modules() if m.form_storage is not None]

    def changed_form_layouts(self) -> list[ModuleDraft]:
        """Existing UserForms whose layout this draft edits."""
        out: list[ModuleDraft] = []
        for m in self.surviving_originals():
            if m.form_storage is None:
                continue
            form = self.baseline_form(m)
            if form is None or form.storage != m.form_storage:
                out.append(m)
        return out

    def xml_part_by_path(self, path: str) -> XmlPartDraft | None:
        return next((p for p in self.xml_parts if p.path == path), None)

    def changed_xml_parts(self) -> list[XmlPartDraft]:
        """Every XML part a save writes: edited existing parts and new parts."""
        return [p for p in self.xml_parts if p.is_dirty()]

    def modified_xml_parts(self) -> list[XmlPartDraft]:
        """Edited XML parts that already exist in the package."""
        return [p for p in self.xml_parts if p.is_dirty() and not p.is_new]

    def new_xml_parts(self) -> list[XmlPartDraft]:
        return [p for p in self.xml_parts if p.is_new]

    def binary_part_by_path(self, path: str) -> BinaryPartDraft | None:
        return next((p for p in self.binary_parts if p.path == path), None)

    def added_member_paths(self) -> list[str]:
        """Package members a save adds, in a stable order."""
        return sorted(
            [p.path for p in self.new_xml_parts()] + [p.path for p in self.binary_parts],
            key=str.lower,
        )

    def removed_member_paths(self) -> list[str]:
        """Existing package members a save drops, in a stable order."""
        return sorted(set(self.removed_parts), key=str.lower)

    def final_module_state(self) -> list[ModuleDraft]:
        return [
            m for m in self.modules if not m.is_deleted
        ]

    def is_dirty(self) -> bool:
        return bool(
            self.deleted_original_modules()
            or self.changed_names()
            or self.new_modules()
            or self.changed_existing_modules()
            or self.changed_form_layouts()
            or self.changed_xml_parts()
            or self.binary_parts
            or self.removed_parts
            or self.added_references
        )


def draft_from_snapshot(snapshot: DocumentSnapshot) -> DocumentDraft:
    modules = [
        ModuleDraft(
            id=m.id,
            origin_name=m.original_name,
            current_name=m.original_name,
            body=m.body,
            kind=m.kind,
            pyopenvba_kind=m.pyopenvba_kind,
            is_new=False,
            is_deleted=False,
            destructive_ops_safe=m.destructive_ops_safe,
            original_body=m.body,
            can_delete=m.can_delete,
            can_rename=m.can_rename,
            restriction_reason=m.restriction_reason,
            stream_name=m.stream_name,
            hidden_header=m.hidden_header,
            project_item_kind=m.project_item_kind,
        )
        for m in snapshot.modules
    ]
    xml_parts = [
        XmlPartDraft(
            path=p.path,
            text=p.text,
            original_text=p.text,
            encoding=p.encoding,
            bom=p.bom,
            newline=p.newline,
            is_relationships_part=p.is_relationships_part,
            is_content_types_part=p.is_content_types_part,
            open_problem=p.open_problem,
        )
        for p in snapshot.xml_parts
    ]
    return DocumentDraft(baseline=snapshot, modules=modules, xml_parts=xml_parts)


def new_module_id() -> str:
    return uuid.uuid4().hex[:12]


def clone_draft(draft: DocumentDraft) -> DocumentDraft:
    """Deep copy of draft state for atomic batch mutation."""
    return copy.deepcopy(draft)


def revert_all(draft: DocumentDraft) -> DocumentDraft:
    return draft_from_snapshot(draft.baseline)


def snapshot_with_fingerprint(snapshot: DocumentSnapshot, fp: FileFingerprint) -> DocumentSnapshot:
    return replace(snapshot, file_fingerprint=fp)
