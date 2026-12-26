"""Single seam between the application and pyOpenVBA.

All pyopenvba imports (public and internal) live here. GUI and services
must never import pyopenvba directly (plan sections 2.9, 5.3, 24).

Internals used and why (pinned pyopenvba==6.6.0):
- ``_encoding_for_codepage``: maps the project's dir-stream code page to a
  Python codec for strict save-time validation; no public equivalent exists.
- ``CFB`` (and its directory entries' CLSIDs): reads streams and designer
  storages, and writes a UserForm's designer storage byte for byte.
- ``_package_signature.without_signature``: the exact package edits
  ``host.save()`` makes when it drops a signature kept in parts beside
  ``vbaProject.bin``; verification allows those edits and nothing else.
- ``forms.form_names`` / ``read_form`` / ``create_form`` and the parsed
  form's levels and sites: UserForm layouts. ``host.forms()`` is never called
  on a host that saves. A layout is edited on a scratch copy of its storage
  (``edit_form_storage``), and a save only copies the finished storage into
  the project, so what is verified is exactly what the draft holds.
- ``VBAHostFile._ensure_forms_reference`` / ``_pending_mutation`` /
  ``_project_root``: a form added by storage copy gets the Microsoft Forms
  reference ``add_form`` gives a first form, and a layout-only save still
  invalidates the compiled cache (Excel refuses an edited form otherwise).
- ``VBAHostFile._document_names``: a worksheet an export copies gets a code
  module; naming it here makes pyOpenVBA declare it ``Document=``, as its own
  Excel writer (and Excel) declares a sheet's module.
- ``VBAHostFile._open_zip`` / ``_write_container``: overridden so a host opens
  from bytes already in memory and returns what ``save()`` produced instead of
  writing a file. Antivirus scans a freshly written package the first time it
  is opened for read, which takes seconds for a large project, so the save
  pipeline never reads back a file it wrote.
- ``PowerPointFile._read_only_formats``: emptied for ``.ppam`` (6.3.5 made it
  read only in pyOpenVBA; the add-in is the pptm container with another main
  content type).
- ``VBAHostFile._project_formats`` / ``_project_added`` / ``_serialized_container``:
  ``with_new_project`` gives an add-in without macros its first project, which
  pyOpenVBA itself does for documents only.
"""

from __future__ import annotations

import hashlib
import io
import os
import re
import struct
import threading
import warnings
import zipfile
import zlib
from collections import OrderedDict
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from pyopenvba import ExcelFile, PowerPointFile, WordFile
from pyopenvba._host import VBAHostFile
from pyopenvba._oforms_records import Size, StoredString
from pyopenvba._package_signature import without_signature
from pyopenvba._references import is_msforms, reference_spans
from pyopenvba.cfb import CFB
from pyopenvba.exceptions import FormParseError, UnsupportedFormatError, VBAProjectError
from pyopenvba.forms import create_form, form_names, read_form
from pyopenvba.vba import (
    VBAModuleKind,
    VBAReference,
    _encoding_for_codepage,
    decompress,
    parse_project_stream,
    parse_projectwm,
    serialize_project_stream,
    synthesize_class_header,
    synthesize_standard_header,
)
from pyopenvba.vba import split_attribute_header as _split_header

from vba_addin_editor.adapters.ooxml_package_adapter import (
    OoxmlPackageAdapter,
    PackageError,
    PackageSource,
    open_package,
)
from vba_addin_editor.adapters.source_codec import (
    join_header_body,
    needs_separator,
    replace_vb_name,
    split_attribute_header,
    to_editor_text,
    to_vba_crlf,
)
from vba_addin_editor.domain.capabilities import (
    ComponentCapabilities,
    build_project_index,
    classify_component,
    empty_project_index,
)
from vba_addin_editor.domain.changes import compute_changes
from vba_addin_editor.domain.document import (
    DocumentDraft,
    DocumentSnapshot,
    FileFingerprint,
    FormControlSnapshot,
    FormDesignSnapshot,
    FormStorage,
    LibraryReference,
    ModuleDisplayKind,
    ModuleDraft,
    ModuleSnapshot,
    ProjectSafetyInfo,
)
from vba_addin_editor.domain.file_types import (
    SUPPORTED_EXTENSIONS,
    UNSUPPORTED_MESSAGE,
    FileType,
    HostKind,
    file_type,
)
from vba_addin_editor.domain.results import CandidateVerificationResult


class AdapterError(Exception):
    """Plain-language adapter failure; .details carries technical info."""

    def __init__(self, message: str, details: dict[str, Any] | None = None) -> None:
        super().__init__(message)
        self.details = details or {}


class NoProjectError(AdapterError):
    """The file is sound but holds no macros yet: Office writes no VBA project until the first one."""


class PPAMPowerPointFile(PowerPointFile):
    """Application-local PPAM compatibility subclass (plan 4.2, 24.2).

    PPAM is a ZIP OOXML package with ``ppt/vbaProject.bin``, same as PPTM;
    only the extension dispatch whitelist differs. Proven against authentic
    Office fixtures by tests/test_ppam_live.py (release gate).
    """

    _zip_formats = frozenset({".pptm", ".potm", ".ppam"})
    # pyOpenVBA 6.3.5 opens .ppam read only ("no writer measured"). The
    # editor's own verification and the live gate are what qualify it here.
    _read_only_formats = frozenset()
    _no_vba_hint = "Make sure the PowerPoint add-in contains a VBA project."


def _host_class(path: Path) -> type[VBAHostFile]:
    host = host_kind_for(path)
    if host == "excel":
        return ExcelFile
    if host == "word":
        return WordFile
    return PPAMPowerPointFile if path.suffix.lower() == ".ppam" else PowerPointFile


def blank_template_bytes(extension: str) -> bytes:
    """The Office-authored empty package a new file of ``extension`` starts from.

    pyOpenVBA ships none for .ppam and .dotm: those start from the .pptm and
    .docm, which the caller turns into an add-in by the main part's content type.
    """
    from pyopenvba import _templates

    templates = {
        ".xlam": _templates.EMPTY_XLAM_BYTES,
        ".xlsm": _templates.EMPTY_XLSM_BYTES,
        ".ppam": _templates.EMPTY_PPTM_BYTES,
        ".pptm": _templates.EMPTY_PPTM_BYTES,
        ".dotm": _templates.EMPTY_DOCM_BYTES,
        ".docm": _templates.EMPTY_DOCM_BYTES,
    }
    try:
        return templates[extension.lower()]
    except KeyError:
        raise AdapterError(UNSUPPORTED_MESSAGE) from None


def with_new_project(path: Path, data: bytes) -> bytes:
    """The package ``data`` with the VBA project its application gives a first macro, and an empty Module1.

    ``path`` only says what kind of file it is.
    """
    base = _host_class(path)
    # pyOpenVBA does this for documents; an add-in is the same package under another main content type.
    cls = type(f"FirstMacro{base.__name__}", (_InMemoryHost, base), {"_project_formats": base._zip_formats})
    try:
        with cls(path, data) as host:
            host.add_vba_project().add_module("Module1", 'Attribute VB_Name = "Module1"\r\n')
            host.save(_CAPTURE_ONLY)
            assert host.saved_container is not None
            return host.saved_container
    except (VBAProjectError, UnsupportedFormatError, ValueError, KeyError) as exc:
        raise AdapterError(
            f"A VBA project could not be added to {path.name}. The file has not been changed.",
            {"exception": repr(exc)},
        ) from exc


def write_code_addin(path: Path, code: str) -> None:
    """Write a new Excel add-in whose only module holds ``code``."""
    with ExcelFile.create_new(path) as host:
        host.set_module("Module1", code)
        host.save()


def has_macro(path: Path, module: str, macro: str) -> bool:
    """Does the Word file at ``path`` hold a Sub ``macro`` in ``module``? True when it cannot be read.

    Reads a file of the user's that Word has loaded, never one the editor wrote.
    """
    try:
        with WordFile(path) as host:
            if not host.has_vba_project():
                return False
            found = next((m for m in host.vba_project().modules if m.name.casefold() == module.casefold()), None)
            return found is not None and bool(
                re.search(rf"(?im)^[ \t]*(?:public[ \t]+)?(?:static[ \t]+)?sub[ \t]+{re.escape(macro)}\b", found.source)
            )
    except Exception:  # noqa: BLE001 - then it is not known to be free of it
        return True


# A destination save() can never write: its folder does not exist. The
# in-memory host recognises it and returns the saved parts instead.
_CAPTURE_ONLY = Path("vbaae-capture-only") / "never-written"


class _InMemoryHost:
    """Mixin for the pyOpenVBA hosts: open from bytes, and capture a save."""

    def __init__(self, path: Path, data: bytes | None = None) -> None:
        self._preloaded = data
        self.saved_project: bytes | None = None
        self.saved_package_edits: dict[str, bytes | None] = {}
        self.saved_container: bytes | None = None  # only when the save adds a project
        super().__init__(path)  # type: ignore[call-arg]

    def _open_zip(self) -> None:
        if self._preloaded is None:
            super()._open_zip()  # type: ignore[misc]
            return
        self._container_raw = self._preloaded
        self._zip = zipfile.ZipFile(io.BytesIO(self._preloaded), mode="r")
        self._has_project = self._vba_entry in self._zip.namelist()  # type: ignore[attr-defined]

    def _write_container(self, dest, new_cfb_bytes, package_edits, **kwargs) -> None:
        if dest != _CAPTURE_ONLY:
            super()._write_container(dest, new_cfb_bytes, package_edits, **kwargs)  # type: ignore[misc]
            return
        self.saved_project = new_cfb_bytes
        self.saved_package_edits = dict(package_edits)
        if self._project_added:  # type: ignore[attr-defined]
            self.saved_container = self._serialized_container(new_cfb_bytes, package_edits)  # type: ignore[attr-defined]


_MEMORY_HOSTS: dict[type, type] = {}


def _open_host(path: Path, data: bytes | None = None) -> Any:
    """Open the host for ``path``; with ``data``, parse those bytes and read no file."""
    base = _host_class(path)
    cls = _MEMORY_HOSTS.get(base)
    if cls is None:
        cls = _MEMORY_HOSTS[base] = type(f"InMemory{base.__name__}", (_InMemoryHost, base), {})
    return cls(path, data)


def _package_bytes(source: PackageSource) -> bytes:
    return source if isinstance(source, bytes) else Path(source).read_bytes()


class _SourceCache:
    """Decoded module sources, keyed by their compressed stream bytes.

    pyOpenVBA's decompressor is pure Python (seconds for a large project), and
    a save used to run it over every module three times. Decompression depends
    on nothing but the stream, so each distinct stream is decoded once: per
    run in memory, and across runs when a disk folder is set, which is what
    makes reopening an add-in fast.
    """

    def __init__(self, max_chars: int = 64_000_000) -> None:
        self._items: OrderedDict[tuple[bytes, str], str] = OrderedDict()
        self._chars = 0
        self._max_chars = max_chars
        self._lock = threading.Lock()
        self._disk: Path | None = None

    def use_disk(self, root: Path | None) -> None:
        self._disk = root

    def get(self, key: tuple[bytes, str]) -> str | None:
        with self._lock:
            text = self._items.get(key)
            if text is not None:
                self._items.move_to_end(key)
                return text
        if self._disk is None:
            return None
        text = _read_cached_source(self._disk_path(key))
        if text is not None:
            self._remember(key, text)
        return text

    def put(self, key: tuple[bytes, str], text: str) -> None:
        if self._remember(key, text) and self._disk is not None:
            _write_cached_source(self._disk_path(key), text)

    def _remember(self, key: tuple[bytes, str], text: str) -> bool:
        with self._lock:
            if key in self._items:
                return False
            self._items[key] = text
            self._chars += len(text)
            while self._chars > self._max_chars and len(self._items) > 1:
                _old, dropped = self._items.popitem(last=False)
                self._chars -= len(dropped)
            return True

    def _disk_path(self, key: tuple[bytes, str]) -> Path:
        assert self._disk is not None
        name = key[0].hex()
        return self._disk / name[:2] / f"{name}.{key[1]}.z"


def _read_cached_source(path: Path) -> str | None:
    """A cached source, or None when absent or not exactly what was stored."""
    try:
        blob = path.read_bytes()
        encoded = zlib.decompress(blob[32:])
        if hashlib.sha256(encoded).digest() != blob[:32]:
            return None
        return encoded.decode("utf-8", errors="surrogatepass")
    except (OSError, zlib.error, UnicodeError):
        return None


def _write_cached_source(path: Path, text: str) -> None:
    try:
        encoded = text.encode("utf-8", errors="surrogatepass")
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_name(f"{path.name}.{threading.get_ident()}.tmp")
        tmp.write_bytes(hashlib.sha256(encoded).digest() + zlib.compress(encoded, 1))
        os.replace(tmp, path)
    except (OSError, UnicodeError):
        pass  # a cache that cannot be written only costs time


def _prune_source_cache(root: Path, max_bytes: int) -> None:
    """Drop the oldest cached sources once the folder outgrows ``max_bytes``."""
    try:
        stats = [(f, f.stat()) for f in root.glob("*/*.z")]
    except OSError:
        return
    files = sorted((st.st_mtime, st.st_size, f) for f, st in stats)
    total = sum(size for _mtime, size, _f in files)
    for _mtime, size, file in files:
        if total <= max_bytes * 3 // 4:
            break
        try:
            file.unlink()
            total -= size
        except OSError:
            pass


_SOURCES = _SourceCache()


def enable_source_disk_cache(root: Path, max_bytes: int = 200 * 1024 * 1024) -> None:
    """Keep decoded module sources under ``root`` between runs."""
    _SOURCES.use_disk(Path(root))
    threading.Thread(
        target=_prune_source_cache, args=(Path(root), max_bytes), name="vbaae-cache-prune", daemon=True
    ).start()


def _module_source(cfb: CFB, module: Any, encoding: str, *, load: bool = True) -> str | None:
    """Full source of a parsed module; ``load=False`` answers only from the cache."""
    if module.source_loaded:
        return module.source
    stream_name = module.stream_name or module.name
    try:
        try:
            stream = cfb.get_stream_in_storage("VBA", stream_name)
        except KeyError:
            stream = cfb.get_stream(stream_name)
    except KeyError:
        return module.source if load else None
    key = (hashlib.sha256(stream[module.text_offset:]).digest(), encoding)
    text = _SOURCES.get(key)
    if text is not None:
        module.source = text  # spares pyOpenVBA its own decompression
        return text
    if not load:
        return None
    text = module.source
    _SOURCES.put(key, text)
    return text


def vba_entry_for(path: Path) -> str:
    return _type_of(path).vba_entry


def host_process_for(path: Path) -> str:
    return _type_of(path).exe


def host_kind_for(path: Path) -> HostKind:
    return _type_of(path).host


def _type_of(path: Path) -> FileType:
    found = file_type(path)
    if found is None:
        raise AdapterError(UNSUPPORTED_MESSAGE)
    return found


def make_display_kind(pyopenvba_kind: str, *, is_new_app_class: bool = False) -> str:
    if pyopenvba_kind == "standard":
        return ModuleDisplayKind.STANDARD
    return ModuleDisplayKind.CLASS if is_new_app_class else ModuleDisplayKind.AMBIGUOUS


def _project_bytes_lossy(raw: bytes, code_page: int) -> tuple[object | None, bool]:
    """Parse PROJECT and report whether decoding required replacement characters."""
    encoding = _encoding_for_codepage(code_page)
    lossy = False
    try:
        raw.decode(encoding, errors="strict")
    except UnicodeDecodeError:
        lossy = True
    try:
        parsed = parse_project_stream(raw, code_page=code_page)
    except Exception:  # noqa: BLE001 - fail closed at the classifier
        return None, True
    return parsed, lossy


def _designer_storage_names(cfb: CFB) -> frozenset[str]:
    try:
        storages = cfb.list_storages()
    except Exception:  # noqa: BLE001
        return frozenset()
    return frozenset(name.casefold() for name in storages if name.upper() != "VBA")


def _form_storage_names(cfb: CFB) -> list[str]:
    """Top-level designer storages holding a UserForm ``f`` stream."""
    try:
        return form_names(cfb)
    except Exception:  # noqa: BLE001 - unreadable => no deletable forms
        return []


def _display_value(value: object) -> str:
    size = getattr(value, "width", None), getattr(value, "height", None)
    if None not in size:
        return f"{size[0]} x {size[1]} (HIMETRIC)"
    return str(value)


def _display_properties(props: dict[str, object]) -> tuple[tuple[str, str], ...]:
    return tuple((name, _display_value(value)) for name, value in props.items())


def _read_form_designs(cfb: CFB, names: list[str], code_page: int) -> tuple[FormDesignSnapshot, ...]:
    """Each form's layout and exact storage; a form that fails to parse reports why."""
    designs: list[FormDesignSnapshot] = []
    for name in names:
        try:
            storage: FormStorage | None = _read_storage(cfb, [name])
        except Exception:  # noqa: BLE001 - an unreadable storage cannot be copied
            storage = None
        try:
            form = read_form(cfb, name, code_page=code_page)
            designs.append(_design_of(form, storage))
        except Exception as exc:  # noqa: BLE001 - shown to the user, never fatal
            designs.append(
                FormDesignSnapshot(name=name, problem=f"{type(exc).__name__}: {exc}", storage=storage)
            )
    return tuple(designs)


def _storage_tree(cfb: CFB, path: list[str]) -> dict[str, bytes]:
    """Every stream under the storage at ``path``, keyed by relative path."""
    out: dict[str, bytes] = {}
    for stream in cfb.list_streams_at(path):
        out["/".join([*path, stream])] = cfb.get_stream_at(path, stream)
    for storage in cfb.list_storages_at(path):
        out.update(_storage_tree(cfb, [*path, storage]))
    return out


def _index_from_project(parsed: object | None, *, lossy: bool, missing: bool) -> object:
    if parsed is None:
        return empty_project_index(missing=missing, lossy=lossy)
    documents = [name for name, _hid in getattr(parsed, "document_modules", [])]
    return build_project_index(
        standard_modules=list(getattr(parsed, "standard_modules", [])),
        class_modules=list(getattr(parsed, "class_modules", [])),
        document_modules=documents,
        base_classes=list(getattr(parsed, "base_classes", [])),
        lossy=lossy,
        missing=missing,
    )


def classify_host_module(
    module: object,
    *,
    index,
    designer_storages: frozenset[str],
    form_storages: frozenset[str] = frozenset(),
) -> ComponentCapabilities:
    return classify_component(
        logical_name=module.name,
        stream_name=module.stream_name or module.name,
        dir_kind=module.kind.name,
        is_read_only=bool(module.is_read_only),
        index=index,
        designer_storages=designer_storages,
        form_storages=form_storages,
    )


class PyOpenVBAAdapter:
    def __init__(self, package_adapter: OoxmlPackageAdapter | None = None) -> None:
        self.package_adapter = package_adapter or OoxmlPackageAdapter()

    # -- safety inspection ------------------------------------------------

    def inspect_signature(self, host: VBAHostFile) -> tuple[bool, tuple[str, ...]]:
        # Streams inside the project plus the package parts beside it, which
        # is where Office itself keeps a VBA signature.
        info = host.vba_signature()
        return info.present, tuple(info.kinds)

    # -- snapshot ---------------------------------------------------------

    def open_snapshot(
        self,
        path: Path,
        fingerprint: FileFingerprint,
        host_process_running: bool = False,
        *,
        data: bytes | None = None,
    ) -> DocumentSnapshot:
        """Parse the package at ``path``, or ``data`` when the caller already
        holds the bytes ``fingerprint`` describes (nothing is read from disk)."""
        path = Path(path)
        suffix = path.suffix.lower()
        if suffix not in SUPPORTED_EXTENSIONS:
            raise AdapterError(UNSUPPORTED_MESSAGE)
        try:
            host = _open_host(path, data)
        except UnsupportedFormatError as exc:
            raise AdapterError(UNSUPPORTED_MESSAGE, {"exception": repr(exc)}) from exc
        except VBAProjectError as exc:
            raise AdapterError(
                "This file does not contain a readable VBA project. The file has not been changed.",
                {"exception": repr(exc)},
            ) from exc
        except Exception as exc:
            raise AdapterError(
                "The Office package appears damaged or is not a valid Office file.",
                {"exception": repr(exc)},
            ) from exc
        with host:
            if not host.has_vba_project():
                raise NoProjectError(f"{path.name} has no macros yet. The file has not been changed.")
            try:
                project = host.vba_project()
            except Exception as exc:
                raise AdapterError(
                    "The VBA project inside this file could not be read.",
                    {"exception": repr(exc)},
                ) from exc
            sig_present, sig_kinds = self.inspect_signature(host)
            cfb = CFB.from_bytes(host.vba_project_bytes())
            try:
                project_raw = cfb.get_stream("PROJECT")
                parsed_project, lossy = _project_bytes_lossy(project_raw, project.code_page)
                missing_project = parsed_project is None
            except KeyError:
                parsed_project, lossy, missing_project = None, False, True
            type_index = _index_from_project(
                parsed_project, lossy=lossy, missing=missing_project
            )
            designer_storages = _designer_storage_names(cfb)
            form_storage_list = _form_storage_names(cfb)
            form_storages = frozenset(name.casefold() for name in form_storage_list)
            forms = _read_form_designs(cfb, form_storage_list, project.code_page)
            safety = ProjectSafetyInfo(
                signature_present=sig_present,
                signature_kinds=sig_kinds,
                writable=True,  # refined by save service preflight
                host_process_running=host_process_running,
            )
            modules: list[ModuleSnapshot] = []
            encoding = _encoding_for_codepage(project.code_page)
            for m in project.modules:
                source = to_editor_text(_module_source(cfb, m, encoding) or "")
                header, body = split_attribute_header(source)
                caps = classify_host_module(
                    m,
                    index=type_index,
                    designer_storages=designer_storages,
                    form_storages=form_storages,
                )
                modules.append(
                    ModuleSnapshot(
                        id=f"{m.stream_name}:{len(modules)}",
                        original_name=m.name,
                        kind=caps.display_kind,
                        pyopenvba_kind=m.kind.name,
                        full_source=source,
                        hidden_header=header,
                        body=body,
                        is_read_only=m.is_read_only,
                        is_private=m.is_private,
                        destructive_ops_safe=caps.destructive_ops_safe,
                        ends_with_newline=body.endswith("\n"),
                        can_delete=caps.can_delete,
                        can_rename=caps.can_rename,
                        restriction_reason=caps.restriction_reason,
                        stream_name=m.stream_name or m.name,
                        project_item_kind=caps.project_item_kind,
                    )
                )
            return DocumentSnapshot(
                path=path,
                host_kind=host_kind_for(path),
                extension=suffix,  # type: ignore[arg-type]
                file_fingerprint=fingerprint,
                project_name=project.name,
                code_page=project.code_page,
                safety=safety,
                modules=tuple(modules),
                forms=forms,
                package_bytes=data,
            )

    def codepage_encoding(self, code_page: int) -> str:
        return _encoding_for_codepage(code_page)

    # -- candidate build (plan 14 Stage G/H/I, replay algorithm 25) -------

    def build_candidate(
        self,
        original_path: Path,
        draft: DocumentDraft,
        candidate_path: Path,
        *,
        allow_signature_removal: bool,
    ) -> None:
        """Open the ORIGINAL fresh, replay the draft onto it, serialize to candidate."""
        built = self.build_candidate_bytes(
            Path(original_path), draft, allow_signature_removal=allow_signature_removal
        )
        Path(candidate_path).write_bytes(built)

    def build_candidate_bytes(
        self,
        source: PackageSource,
        draft: DocumentDraft,
        *,
        allow_signature_removal: bool,
        xml_replacements: dict[str, bytes | None] | None = None,
        added_members: dict[str, bytes] | None = None,
    ) -> bytes:
        """Replay the draft onto a fresh parse of ``source``; return the new package.

        ``xml_replacements`` (member name -> encoded bytes) and ``added_members``
        (new member name -> bytes) are written in the same pass; a None
        replacement drops that member. Nothing is written to disk.
        """
        _assert_destructive_ops_against_snapshot(draft)
        host_path = draft.baseline.path if isinstance(source, bytes) else Path(source)
        data = _package_bytes(source)
        host = _open_host(host_path, data)
        with host:
            project = host.vba_project()
            encoding = _encoding_for_codepage(project.code_page)
            for module in project.modules:
                _module_source(host._get_cfb(), module, encoding, load=False)
            try:
                # 1. Delete permitted original modules gone in final state.
                for mod in draft.deleted_original_modules():
                    project.delete_module(mod.origin_name or mod.current_name)

                # 2. Renames via unique temporary names to avoid collisions.
                rename_items = draft.changed_names()
                temp_map: dict[str, str] = {}
                for item in rename_items:
                    temp = _make_unique_temp_name(project)
                    project.rename_module(item.origin_name or item.current_name, temp)
                    temp_map[item.id] = temp
                for item in rename_items:
                    project.rename_module(temp_map[item.id], item.current_name)

                # 3. Add new modules. A new UserForm's designer storage goes in
                # first: pyOpenVBA declares a module whose name is a form
                # storage BaseClass (a form), not Class.
                cfb = host._get_cfb()
                root = list(host._project_root())
                added_form = False
                for item in draft.new_modules():
                    kind = (
                        VBAModuleKind.standard
                        if item.pyopenvba_kind == "standard"
                        else VBAModuleKind.other
                    )
                    if item.project_item_kind == "document":
                        host._document_names.add(item.current_name.casefold())
                    if item.form_storage is not None:
                        _write_storage(
                            cfb,
                            root,
                            item.current_name,
                            form_storage_named(item.form_storage, item.current_name, project.code_page),
                        )
                        added_form = True
                    project.add_module(item.current_name, _new_module_source(item), kind=kind)
                if added_form:
                    # Code naming MSForms types needs the library, as the VBE
                    # adds it with a project's first form.
                    host._ensure_forms_reference()
                _add_references(host, draft.added_references)

                # 3b. Edited layouts of existing forms: the storage is replaced
                # whole. The compiled cache must go too, as for any edit.
                if _replace_form_storages(host, draft):
                    host._pending_mutation = True

                # 4. Body changes on surviving originals.
                for item in draft.changed_existing_modules():
                    _set_body(host, item.current_name, to_vba_crlf(item.body))

                with warnings.catch_warnings(record=True) as caught:
                    warnings.simplefilter("always")
                    host.save(
                        _CAPTURE_ONLY,
                        allow_invalidate_signature=allow_signature_removal,
                        # pyOpenVBA's protection gate infers ``has_password``
                        # from raw DPB string length, which produces false
                        # positives on legitimate files. All files are editable;
                        # a separate authentication layer will gate this later.
                        allow_protected=True,
                    )
                unexpected = [str(w.message) for w in caught if not allow_signature_removal]
                if unexpected:
                    raise AdapterError(
                        "The VBA project signature was dropped without confirmation; save aborted.",
                        {"warnings": unexpected},
                    )
            except (ValueError, KeyError, FormParseError) as exc:
                raise AdapterError(str(exc)) from exc
        project_bytes = host.saved_project
        if project_bytes is None:
            raise AdapterError("pyOpenVBA did not return a VBA project to save.")
        surviving = {mod.current_name.casefold() for mod in draft.final_module_state()}
        logical_deletes = [
            mod.origin_name or mod.current_name
            for mod in draft.deleted_original_modules()
            if (mod.origin_name or mod.current_name).casefold() not in surviving
        ]
        if logical_deletes:
            project_bytes = _scrub_project_declarations(
                project_bytes, logical_deletes, draft.baseline.code_page
            )
        replacements: dict[str, bytes | None] = {
            **host.saved_package_edits,
            vba_entry_for(host_path): project_bytes,
            **(xml_replacements or {}),
        }
        try:
            return self.package_adapter.build_package(data, replacements, added_members)
        except PackageError as exc:
            raise AdapterError(str(exc), getattr(exc, "details", None)) from exc

    # -- candidate verification (plan 14 Stage J, 77) ----------------------

    def verify_candidate(
        self,
        reference_path: PackageSource,
        candidate_path: PackageSource,
        expected: DocumentDraft,
        *,
        allowed_non_vba_changes: frozenset[str] = frozenset(),
        added_members: frozenset[str] = frozenset(),
        removed_members: frozenset[str] = frozenset(),
        vba_unchanged: bool = False,
    ) -> CandidateVerificationResult:
        """Verify the candidate against a reference package.

        ``added_members`` may exist only in the candidate; their content is
        checked by the package adapter's XML verification. ``removed_members``
        exist only in the reference.

        Either may be a path or the package bytes; the save pipeline passes
        bytes so nothing it wrote is read back from disk.
        """
        problems: list[str] = []
        details: dict[str, Any] = {}
        host_path = expected.baseline.path
        if isinstance(candidate_path, Path):
            if not candidate_path.exists() or candidate_path.stat().st_size == 0:
                return CandidateVerificationResult(False, ("Candidate file missing or empty.",))
            host_path = candidate_path
            if (
                isinstance(reference_path, Path)
                and candidate_path.suffix.lower() != reference_path.suffix.lower()
            ):
                problems.append("Candidate extension does not match original.")
        entry = vba_entry_for(reference_path if isinstance(reference_path, Path) else host_path)
        cand_data = _package_bytes(candidate_path)
        ref_data = _package_bytes(reference_path)
        if not cand_data:
            return CandidateVerificationResult(False, ("Candidate file missing or empty.",))
        ref_vba: bytes | None = None
        try:
            with open_package(cand_data) as cand, open_package(ref_data) as ref:
                if cand.testzip() is not None:
                    problems.append("Candidate ZIP has a corrupt entry.")
                cand_names = set(cand.namelist())
                ref_names = set(ref.namelist())
                ref_vba = ref.read(entry) if entry in ref_names else None
                # An approved signature drop removes the signature parts and
                # rewrites their relationships / content-type overrides, as
                # Office does. Exactly those edits are allowed; nothing else.
                sig_edits = _signature_removal_edits(ref, entry, expected)
                removed = {name for name, data in sig_edits.items() if data is None}
                expected_names = (ref_names - removed - removed_members) | added_members
                if (
                    cand_names != expected_names
                    or ref_names & added_members
                    or not removed_members <= ref_names
                ):
                    problems.append(
                        f"ZIP entry set changed: only-in-original={sorted(expected_names - cand_names)} "
                        f"only-in-candidate={sorted(cand_names - expected_names)}"
                    )
                for name, data in sig_edits.items():
                    if data is None or name not in cand_names:
                        continue
                    if name in allowed_non_vba_changes:
                        problems.append(
                            f"{name} was edited and is also rewritten by removing the VBA "
                            "signature; save the XML and VBA changes separately."
                        )
                    elif cand.read(name) != data:
                        problems.append(f"Signature removal changed {name} unexpectedly.")
                differing: list[str] = []
                for name in sorted(ref_names & cand_names):
                    if name == entry or name in allowed_non_vba_changes or name in sig_edits:
                        continue
                    if ref.read(name) != cand.read(name):
                        differing.append(name)
                if differing:
                    problems.append(f"Non-VBA package payload changed: {differing}")
                if vba_unchanged:
                    cand_vba = cand.read(entry) if entry in cand_names else None
                    if cand_vba != ref_vba:
                        problems.append("VBA payload changed during an XML-only save.")
        except zipfile.BadZipFile as exc:
            return CandidateVerificationResult(
                False, ("Candidate is not a valid Office package.",), {"exception": repr(exc)}
            )

        if vba_unchanged:
            details["module_count"] = len(expected.baseline.modules)
            details["vba_unchanged_fast_path"] = True
            return CandidateVerificationResult(not problems, tuple(problems), details)

        expected_final = {m.current_name.casefold(): m for m in expected.final_module_state()}
        try:
            cand_host = _open_host(host_path, cand_data)
        except Exception as exc:  # noqa: BLE001 - translated below
            return CandidateVerificationResult(
                False, ("Candidate could not be reopened.",), {"exception": repr(exc)}
            )
        with cand_host:
            project = cand_host.vba_project()
            cand_cfb = cand_host._get_cfb()
            encoding = _encoding_for_codepage(project.code_page)
            structural = project.validate(cand_cfb)
            if structural:
                problems.extend(f"Structural validation: {s}" for s in structural)
            if project.code_page != expected.baseline.code_page:
                problems.append(
                    f"Code page changed: {expected.baseline.code_page} -> {project.code_page}"
                )
            actual = {m.name.casefold(): m for m in project.modules}
            for name in sorted(set(actual) - set(expected_final)):
                problems.append(f"Unexpected module in candidate: {name!r}")
            for name, mod in expected_final.items():
                if name not in actual:
                    problems.append(f"Expected module missing in candidate: {mod.current_name!r}")
                    continue
                got = _module_source(cand_cfb, actual[name], encoding) or ""
                got_body = to_vba_crlf(split_attribute_header(to_editor_text(got))[1])
                want = to_vba_crlf(mod.body)
                if got_body != want:
                    problems.append(f"Body mismatch for module {mod.current_name!r}.")
                expected_kind = (
                    "standard" if mod.pyopenvba_kind == "standard" else "other"
                )
                if actual[name].kind.name != expected_kind:
                    problems.append(
                        f"Module kind mismatch for {mod.current_name!r}: "
                        f"{actual[name].kind.name} != {expected_kind}."
                    )
            problems.extend(_verify_project_cleanup(cand_host, expected))
            problems.extend(_verify_new_forms_declared(cand_host, expected))
            problems.extend(_verify_new_documents_declared(cand_host, expected))
            if ref_vba is not None:
                problems.extend(_verify_references(ref_vba, cand_host, expected))
                problems.extend(
                    _verify_form_storages(
                        CFB.from_bytes(ref_vba),
                        CFB.from_bytes(cand_host.vba_project_bytes()),
                        expected,
                    )
                )
            sig_present, kinds = self.inspect_signature(cand_host)
            if expected.baseline.safety.signature_present:
                if sig_present and allow_removal_expected(expected):
                    problems.append("Signature still present after approved removal.")
                details["candidate_signature_kinds"] = list(kinds)
            else:
                if sig_present:
                    problems.append("Candidate unexpectedly gained a signature.")
        return CandidateVerificationResult(not problems, tuple(problems), details)

    def signature_removal_edits(
        self, reference_path: PackageSource, draft: DocumentDraft
    ) -> dict[str, bytes | None]:
        """Package edits an approved signature drop makes (None = part removed)."""
        entry_path = reference_path if isinstance(reference_path, Path) else draft.baseline.path
        try:
            with open_package(reference_path) as ref:
                return _signature_removal_edits(ref, vba_entry_for(entry_path), draft)
        except (zipfile.BadZipFile, OSError):
            return {}

    # -- project references ---------------------------------------------------

    def project_references(self, path: Path, data: bytes | None = None) -> list[tuple[str, str]]:
        """(name, GUID or libid) of each library the VBA project references.

        Read-only; returns [] when the project cannot be read.
        """
        out: list[tuple[str, str]] = []
        for ref in self.declared_references(path, data):
            out.append((ref.name, ref.guid or ref.libid or ref.name))
        return out

    def declared_references(self, path: Path, data: bytes | None = None) -> list[DeclaredReference]:
        """Every reference the VBA project declares, in priority order.

        Read-only; returns [] when the project cannot be read.
        """
        try:
            host = _open_host(Path(path), data)
            with host:
                references = list(host.vba_project().references)
        except Exception:  # noqa: BLE001 - advisory only
            return []
        return [DeclaredReference.of(ref) for ref in references]

    # -- import/export -----------------------------------------------------

    def export_module_source(self, snapshot: DocumentSnapshot, module_name: str) -> str:
        mod = next(
            (m for m in snapshot.modules if m.original_name.casefold() == module_name.casefold()),
            None,
        )
        if mod is None:
            raise KeyError(module_name)
        return to_vba_crlf(mod.body if mod.kind == ModuleDisplayKind.STANDARD else mod.full_source)

    def parse_import_file(self, path: Path) -> tuple[str, str, bool]:
        """Return (suggested_name, body_or_full_source, is_class_form)."""
        raw = path.read_bytes()
        if len(raw) > 8 * 1024 * 1024:
            raise AdapterError("Import file is unreasonably large.")
        text = to_editor_text(raw.decode("utf-8", errors="strict"))
        header, _ = split_attribute_header(text)
        is_class = "VERSION 1.0 CLASS" in header
        name = path.stem
        return name, text, is_class


@dataclass(frozen=True)
class DeclaredReference:
    """One reference a VBA project declares (Tools → References), as an export sees it."""

    name: str
    kind: str  # "registered" | "project" | "control"
    libid: str

    @classmethod
    def of(cls, ref: VBAReference) -> DeclaredReference:
        return cls(ref.name_unicode or ref.name, ref.kind, ref.libid)

    def _parts(self) -> list[str]:
        return self.libid.split("#")

    @property
    def guid(self) -> str:
        head = self._parts()[0]
        return head[3:] if head.startswith("*\\G") else ""

    @property
    def description(self) -> str:
        parts = self._parts()
        return parts[4] if len(parts) > 4 else ""

    def library(self) -> LibraryReference | None:
        """The same library as one a save can add; None for a project or control reference."""
        if self.kind != "registered" or not self.guid:
            return None
        parts = self._parts()
        try:
            major, minor = (int(v, 16) for v in parts[1].split(".", 1))
            # pyOpenVBA writes the locale back as decimal digits: only a locale
            # spelt that way comes out as it went in (nearly always "0").
            lcid = int(parts[2] or "0", 10) if len(parts) > 2 else 0
        except (IndexError, ValueError):
            return None
        return LibraryReference(
            name=self.name,
            guid=self.guid.upper(),
            major=major,
            minor=minor,
            lcid=lcid,
            path=parts[3] if len(parts) > 3 else "",
            description=parts[4] if len(parts) > 4 else "",
        )


def _add_references(host: VBAHostFile, references: list[LibraryReference]) -> None:
    """Declare each library ``references`` names that the project does not declare yet."""
    for ref in references:
        declared = host.references()
        if any(d.guid.casefold() == ref.guid.casefold() for d in declared):
            continue
        clash = next(
            (d for d in declared if (d.name_unicode or d.name).casefold() == ref.name.casefold()), None
        )
        if clash is not None:
            raise AdapterError(
                f"The VBA project already references a library named {ref.name} "
                f"({clash.description or clash.libid}), so {ref.display()} cannot be added."
            )
        try:
            host.add_reference(
                ref.name, ref.guid, ref.major, ref.minor,
                path=ref.path, description=ref.description, lcid=ref.lcid,
            )
        except VBAProjectError as exc:
            raise AdapterError(f"The reference to {ref.display()} cannot be added: {exc}") from exc


def _declared_in(vba_bin: bytes) -> list[VBAReference]:
    raw = decompress(CFB.from_bytes(vba_bin).get_stream_in_storage("VBA", "dir"))
    return [span.reference for span in reference_spans(raw)]


def _verify_references(ref_vba: bytes, cand_host: VBAHostFile, expected: DocumentDraft) -> list[str]:
    """The candidate declares the original's references, plus exactly the ones the save adds."""
    def key(ref: VBAReference) -> tuple[str, str]:
        return (ref.kind, ref.libid.casefold())

    try:
        before = _declared_in(ref_vba)
    except (KeyError, VBAProjectError, ValueError) as exc:
        return [f"The original's library references could not be read: {exc}"]
    after = list(cand_host.references())
    have = {key(r) for r in after}
    problems = [
        f"Library reference {r.name_unicode or r.name} is missing from the candidate."
        for r in before
        if key(r) not in have
    ]
    known = {key(r) for r in before}
    added = {r.guid.casefold() for r in expected.added_references}
    for ref in after:
        if key(ref) in known:
            continue
        if ref.kind == "registered" and ref.guid.casefold() in added:
            continue
        if is_msforms(ref) and expected.new_forms():
            continue
        problems.append(f"Unexpected library reference in the candidate: {ref.name_unicode or ref.name}.")
    declared = {r.guid.casefold() for r in after}
    problems.extend(
        f"Library reference {ref.display()} was not added."
        for ref in expected.added_references
        if ref.guid.casefold() not in declared
    )
    return problems


def _set_body(host: Any, name: str, body: str) -> None:
    """Replace a module's visible code. ``host.set_module`` takes code that starts with an
    ``Attribute`` line for a whole source and drops the module's own header."""
    module = next((m for m in host.vba_project().modules if m.name.casefold() == name.casefold()), None)
    if module is None:
        raise KeyError(f"Module not found: {name!r}")
    if not needs_separator(body):
        host.set_module(name, body)
        return
    header = module.attribute_header or _split_header(module.source)[0]
    header = header.rstrip("\r\n") + "\r\n\r\n" if header else ""
    module.attribute_header = header
    module.source = header + body
    module.dirty = True


def _new_module_source(item: ModuleDraft) -> str:
    """Source handed to pyOpenVBA for a module the draft adds.

    A class copied from another project (its stream-form header, recognised by
    ``VB_Base``) keeps its attributes such as ``VB_PredeclaredId``; everything
    else is the bare body and pyOpenVBA writes the default header.
    """
    header = item.hidden_header or ""
    if item.pyopenvba_kind != "standard" and "attribute vb_base" in header.casefold():
        separator = "\n" if needs_separator(item.body) else ""
        return to_vba_crlf(join_header_body(replace_vb_name(header, item.current_name), separator + item.body))
    if needs_separator(item.body):
        make = synthesize_standard_header if item.pyopenvba_kind == "standard" else synthesize_class_header
        return make(item.current_name).rstrip("\r\n") + "\r\n\r\n" + to_vba_crlf(item.body)
    return to_vba_crlf(item.body)


def allow_removal_expected(draft: DocumentDraft) -> bool:
    return draft.signed_save_confirmed


def _signature_removal_edits(
    ref: zipfile.ZipFile, entry: str, draft: DocumentDraft
) -> dict[str, bytes | None]:
    """What host.save() does to the package when it drops a signature kept in
    parts beside vbaProject.bin, as Office does; empty unless approved."""
    if not (draft.baseline.safety.signature_present and allow_removal_expected(draft)):
        return {}
    if not compute_changes(draft).has_vba_changes:
        return {}  # XML-only saves never rewrite the VBA project
    return without_signature(ref.namelist(), ref.read, entry)


def _assert_destructive_ops_against_snapshot(draft: DocumentDraft) -> None:
    trusted = {module.id: module for module in draft.baseline.modules}
    for mod in draft.deleted_original_modules():
        snap = trusted.get(mod.id)
        if snap is None or not snap.can_delete:
            reason = getattr(snap, "restriction_reason", None) if snap is not None else "unknown"
            raise AdapterError(
                f"Deleting {mod.origin_name or mod.current_name!r} is not permitted "
                f"({reason or 'unverified component'}).",
                {"module_id": mod.id, "reason": reason},
            )
    # pyOpenVBA recycles a deleted stream when a module of the same name is
    # added in the same save, which would leave a deleted form's layout
    # storage in place under the new module.
    final_names = {m.current_name.casefold() for m in draft.final_module_state()}
    for mod in draft.deleted_original_modules():
        snap = trusted.get(mod.id)
        name = mod.origin_name or mod.current_name
        if snap is not None and snap.project_item_kind == "userform" and name.casefold() in final_names:
            raise AdapterError(
                f"The UserForm {name!r} is deleted in this draft and its name is reused. "
                "Save the deletion before reusing the name.",
                {"module_id": mod.id},
            )
    # A layout with no code module: pyOpenVBA would declare a new module of
    # that name BaseClass and bind it to the stale layout.
    orphans = draft.baseline.orphan_form_names()
    for mod in [*draft.new_modules(), *draft.changed_names()]:
        if mod.current_name.casefold() in orphans:
            raise AdapterError(
                f"The name {mod.current_name!r} belongs to a UserForm layout with no "
                "code module. Choose another name.",
                {"module_id": mod.id},
            )
    for mod in draft.changed_names():
        snap = trusted.get(mod.id)
        if snap is None or not snap.can_rename:
            reason = getattr(snap, "restriction_reason", None) if snap is not None else "unknown"
            raise AdapterError(
                f"Renaming {mod.origin_name or mod.current_name!r} is not permitted "
                f"({reason or 'unverified component'}).",
                {"module_id": mod.id, "reason": reason},
            )


def _scrub_project_declarations(
    project_bytes: bytes, logical_names: list[str], code_page: int
) -> bytes:
    """Shim pyOpenVBA 3.4.0: save() deletes PROJECT lines by stream name.

    serialize_project_stream expects logical names. When they differ, Class=
    declarations leak. Rewrite PROJECT with the logical names after save.
    """
    cfb = CFB.from_bytes(project_bytes)
    try:
        project_raw = cfb.get_stream("PROJECT")
    except KeyError:
        return project_bytes
    rewritten = serialize_project_stream(
        project_raw,
        {},
        delete_names=set(logical_names),
        code_page=code_page,
    )
    cfb.write_stream("PROJECT", rewritten)
    return cfb.to_bytes()


def _verify_project_cleanup(host: VBAHostFile, expected: DocumentDraft) -> list[str]:
    problems: list[str] = []
    cfb = CFB.from_bytes(host.vba_project_bytes())
    expected_names = {
        module.current_name.casefold() for module in expected.final_module_state()
    }
    surviving_streams = set(expected_names)
    for module in expected.final_module_state():
        if module.stream_name:
            surviving_streams.add(module.stream_name.casefold())
    deleted_names = {
        (module.origin_name or module.current_name).casefold()
        for module in expected.deleted_original_modules()
        if (module.origin_name or module.current_name).casefold() not in expected_names
    }
    deleted_streams = {
        (module.stream_name or module.origin_name or module.current_name)
        for module in expected.deleted_original_modules()
        if (module.stream_name or module.origin_name or module.current_name).casefold()
        not in surviving_streams
    }
    try:
        parsed, lossy = _project_bytes_lossy(cfb.get_stream("PROJECT"), expected.baseline.code_page)
    except KeyError:
        problems.append("Candidate PROJECT stream is missing.")
        return problems
    if parsed is None:
        problems.append("Candidate PROJECT stream could not be parsed.")
        return problems
    if lossy:
        problems.append("Candidate PROJECT stream decoded with replacement characters.")
    declared = {name.casefold() for name in parsed.standard_modules}
    declared.update(name.casefold() for name in parsed.class_modules)
    declared.update(name.casefold() for name, _hid in parsed.document_modules)
    declared.update(name.casefold() for name in parsed.base_classes)
    for name in sorted(deleted_names):
        if name in declared:
            problems.append(f"Deleted module still declared in PROJECT: {name!r}")
    dir_names = {module.name.casefold() for module in host.vba_project().modules}
    for name in sorted(deleted_names):
        if name in dir_names:
            problems.append(f"Deleted module still listed in dir: {name!r}")
    try:
        vba_streams = {item.casefold() for item in cfb.list_streams_in_storage("VBA")}
    except Exception as exc:  # noqa: BLE001 - inability to verify is failure
        problems.append(f"Could not enumerate VBA streams ({type(exc).__name__}).")
        return problems
    for stream in deleted_streams:
        if stream and stream.casefold() in vba_streams:
            problems.append(f"Deleted module stream still present: {stream!r}")
    try:
        wm_raw = cfb.get_stream("PROJECTwm")
    except KeyError:
        if deleted_names:
            problems.append("Candidate PROJECTwm stream is missing.")
        return problems
    try:
        wm = parse_projectwm(wm_raw, code_page=expected.baseline.code_page)
    except (OSError, UnicodeError, ValueError, TypeError) as exc:
        problems.append(f"Candidate PROJECTwm stream could not be parsed ({type(exc).__name__}).")
        return problems
    wm_names = {item[0].casefold() for item in wm} if wm else set()
    for name in sorted(deleted_names):
        if name in wm_names:
            problems.append(f"Deleted module still listed in PROJECTwm: {name!r}")
    return problems


def _verify_form_storages(ref_cfb: CFB, cand_cfb: CFB, expected: DocumentDraft) -> list[str]:
    """Every form layout in the candidate is exactly what the draft says.

    Deleted forms leave no storage. A form the draft adds, or whose layout it
    edits, holds exactly the draft's storage (streams and CLSIDs); every other
    layout is byte-identical to the original. "Deleted" means deleted in this
    draft: a layout that had no code module at open (left behind by another
    tool) is kept like any other.
    """
    problems: list[str] = []
    surviving = {m.current_name.casefold() for m in expected.final_module_state()}
    deleted = {
        (m.origin_name or m.current_name).casefold() for m in expected.deleted_original_modules()
    } - surviving
    written = _expected_layouts(expected)
    ref_forms = {name.casefold(): name for name in _form_storage_names(ref_cfb)}
    try:
        cand_storages = {name.casefold(): name for name in cand_cfb.list_storages_at(())}
    except Exception as exc:  # noqa: BLE001 - inability to verify is failure
        return [f"Could not enumerate candidate designer storages ({type(exc).__name__})."]
    for folded, name in sorted(ref_forms.items()):
        if folded in deleted:
            if folded in cand_storages:
                problems.append(f"Deleted UserForm layout still present: {name!r}")
            continue
        if folded not in cand_storages:
            problems.append(f"UserForm layout missing in candidate: {name!r}")
            continue
        try:
            after = _read_storage(cand_cfb, [cand_storages[folded]])
            before = written.get(folded) or _read_storage(ref_cfb, [name])
        except Exception as exc:  # noqa: BLE001
            problems.append(f"Could not read UserForm layout {name!r} ({type(exc).__name__}).")
            continue
        if before != after:
            problems.append(f"UserForm layout changed: {name!r}")
    for folded in sorted(set(_form_storage_names_folded(cand_cfb)) - set(ref_forms)):
        want = written.get(folded)
        if want is None:
            problems.append(f"Unexpected UserForm layout in candidate: {folded!r}")
            continue
        try:
            got = _read_storage(cand_cfb, [cand_storages[folded]])
        except Exception as exc:  # noqa: BLE001
            problems.append(f"Could not read new UserForm layout {folded!r} ({type(exc).__name__}).")
            continue
        if got != want:
            problems.append(f"New UserForm layout differs from the draft: {folded!r}")
    for folded in sorted(set(written) - set(cand_storages)):
        problems.append(f"New UserForm layout missing in candidate: {folded!r}")
    return problems


def _verify_new_documents_declared(host: Any, expected: DocumentDraft) -> list[str]:
    """A sheet module the draft adds is declared Document=, and only those are new documents."""
    new = [m for m in expected.new_modules() if m.pyopenvba_kind != "standard"]
    if not new:
        return []
    cfb = CFB.from_bytes(host.vba_project_bytes())
    try:
        parsed, _lossy = _project_bytes_lossy(cfb.get_stream("PROJECT"), expected.baseline.code_page)
    except KeyError:
        return ["Candidate PROJECT stream is missing."]
    documents = {name.casefold() for name, _id in getattr(parsed, "document_modules", [])}
    problems: list[str] = []
    for module in new:
        declared = module.current_name.casefold() in documents
        if module.project_item_kind == "document" and not declared:
            problems.append(f"New sheet module {module.current_name!r} is not declared as a document module.")
        elif module.project_item_kind != "document" and declared:
            problems.append(f"New module {module.current_name!r} is declared as a document module.")
    return problems


def _verify_new_forms_declared(host: Any, expected: DocumentDraft) -> list[str]:
    """A form the draft adds is declared BaseClass, and Microsoft Forms is referenced."""
    new_forms = expected.new_forms()
    if not new_forms:
        return []
    problems: list[str] = []
    cfb = CFB.from_bytes(host.vba_project_bytes())
    try:
        parsed, _lossy = _project_bytes_lossy(cfb.get_stream("PROJECT"), expected.baseline.code_page)
    except KeyError:
        return ["Candidate PROJECT stream is missing."]
    base_classes = {name.casefold() for name in getattr(parsed, "base_classes", [])}
    for module in new_forms:
        if module.current_name.casefold() not in base_classes:
            problems.append(f"New UserForm {module.current_name!r} is not declared as a form.")
    # The same test pyOpenVBA uses to decide the reference is already there
    # (name or GUID). A GUID-only check misses the control reference the VBA
    # editor writes: its libid names the per-user MSForms.exd cache under the
    # cache's own GUID, not Microsoft Forms' {0D452EE1-...}.
    if not any(is_msforms(ref) for ref in host.vba_project().references):
        problems.append("The project has UserForms but no Microsoft Forms 2.0 reference.")
    return problems


def _form_storage_names_folded(cfb: CFB) -> list[str]:
    return [name.casefold() for name in _form_storage_names(cfb)]


# -- UserForm designer storages ----------------------------------------------------------
#
# A UserForm is two things in vbaProject.bin: its code module under VBA/, and a
# storage named after it beside VBA/ holding the layout (f, o, \x03VBFrame,
# \x01CompObj, a child storage per Frame/MultiPage/Page). The draft carries the
# storage as bytes (``FormStorage``); a save copies it in unchanged, so a form
# moved between add-ins keeps every byte Office wrote, pictures and fonts too.

_NO_CLSID = bytes(16)
_VBFRAME = "\x03VBFrame"
_TWIPS_PER_POINT = 20
_HIMETRIC_PER_POINT = 2540 / 72
_TYPEINFO_RE = re.compile(r"^[ \t]*TypeInfoVer[ \t]*=[^\r\n]*\r?\n", re.MULTILINE)
_BEGIN_RE = re.compile(r"^(Begin\s+\{[0-9A-Fa-f-]+\}\s+)(\S+)", re.MULTILINE)

# Controls the designer can add (pyOpenVBA's add_control kinds), in toolbox order.
FORM_CONTROL_KINDS = (
    "Label",
    "TextBox",
    "ComboBox",
    "ListBox",
    "CheckBox",
    "OptionButton",
    "ToggleButton",
    "Frame",
    "CommandButton",
    "TabStrip",
    "MultiPage",
    "ScrollBar",
    "SpinButton",
    "Image",
)
# Kinds whose size the designer will not change: their pages are laid out
# for the size they were made at.
_FIXED_SIZE_KINDS = frozenset({"MultiPage", "TabStrip"})


def _entry_clsid(cfb: CFB, path: list[str]) -> bytes:
    raw = cfb._directory[cfb._resolve_path(path)].raw
    clsid = bytes(raw[80:96]) if len(raw) >= 96 else b""
    return clsid if len(clsid) == 16 else _NO_CLSID


def _read_storage(cfb: CFB, path: list[str]) -> FormStorage:
    """Every stream and storage CLSID under ``path``, by relative path."""
    streams: list[tuple[str, bytes]] = []
    storages: list[tuple[str, bytes]] = [("", _entry_clsid(cfb, path))]

    def visit(rel: list[str]) -> None:
        full = [*path, *rel]
        for name in cfb.list_streams_at(full):
            streams.append(("/".join([*rel, name]), cfb.get_stream_at(full, name)))
        for name in cfb.list_storages_at(full):
            sub = [*rel, name]
            storages.append(("/".join(sub), _entry_clsid(cfb, [*path, *sub])))
            visit(sub)

    visit([])
    return FormStorage(streams=tuple(sorted(streams)), storages=tuple(sorted(storages)))


def _write_storage(cfb: CFB, root: list[str], name: str, storage: FormStorage) -> None:
    """Create storage ``name`` under ``root`` holding exactly ``storage``."""
    clsids = dict(storage.storages)
    top = clsids.get("", _NO_CLSID)
    cfb.add_substorage_at(root, name, b"" if top == _NO_CLSID else top)
    _write_streams(cfb, [*root, name], storage)


def _write_streams(cfb: CFB, base: list[str], storage: FormStorage) -> None:
    clsids = dict(storage.storages)
    for rel in sorted((p for p in clsids if p), key=lambda p: (p.count("/"), p)):
        parts = rel.split("/")
        clsid = clsids[rel]
        cfb.add_substorage_at([*base, *parts[:-1]], parts[-1], b"" if clsid == _NO_CLSID else clsid)
    for rel, data in storage.streams:
        parts = rel.split("/")
        cfb.add_stream_at([*base, *parts[:-1]], parts[-1], data)


_SCRATCH_PROJECT: bytes | None = None


def _scratch_cfb() -> CFB:
    """A small real project to parse and edit a lone form storage in."""
    global _SCRATCH_PROJECT
    if _SCRATCH_PROJECT is None:
        with zipfile.ZipFile(io.BytesIO(blank_template_bytes(".xlam"))) as package:
            _SCRATCH_PROJECT = package.read(vba_entry_for(Path("scratch.xlam")))
    return CFB.from_bytes(_SCRATCH_PROJECT)


def _scratch_with(storage: FormStorage, name: str) -> CFB:
    cfb = _scratch_cfb()
    _write_storage(cfb, [], name, storage)
    return CFB.from_bytes(cfb.to_bytes())


def _points(himetric: float) -> float:
    return round(himetric / _HIMETRIC_PER_POINT, 1)


def _himetric(points: float) -> int:
    return round(points * _HIMETRIC_PER_POINT)


def _vbframe_value(text: str, key: str) -> str | None:
    match = re.search(rf"^\s*{key}\s*=\s*(.*?)\s*$", text, re.MULTILINE)
    if match is None:
        return None
    value = match.group(1)
    if value.startswith('"'):
        end = value.rfind('"')
        return value[1:end].replace('""', '"') if end > 0 else value[1:]
    return value.split("'", 1)[0].strip()


def _sites(form: Any) -> dict[int, Any]:
    """id(FormControl) -> its site record, over every level of the form."""
    out: dict[int, Any] = {}
    for level in form._levels:
        for control, site in zip(level.controls, level.stream.sites, strict=False):
            out[id(control)] = site
    return out


def _font_of(control: Any) -> tuple[str, float, bool] | None:
    props = control.properties()
    face = props.get("Font.FontName")
    height = props.get("Font.FontHeight")
    if not isinstance(face, str) or not isinstance(height, int):
        return None
    effects = props.get("Font.FontEffects")
    weight = props.get("Font.FontWeight")
    bold = (isinstance(effects, int) and bool(effects & 1)) or (isinstance(weight, int) and weight >= 600)
    return face, round(height / _TWIPS_PER_POINT, 2), bold


def _designed_control(control: Any, sites: dict[int, Any], in_multipage: bool = False) -> FormControlSnapshot:
    site = sites.get(id(control))
    left, top = (site.position or (0, 0)) if site is not None else (0, 0)
    props = control.properties()
    size = props.get("Size") or props.get("DisplayedSize")
    if size is None:
        default = _DEFAULT_SIZES.get(control.kind.rsplit(".", 1)[-1])
        size_w, size_h = default if default else (None, None)
    else:
        size_w, size_h = size.width, size.height
    caption = props.get("Caption")
    tip = site.strings.get("ControlTipText") if site is not None else None
    kind = control.kind.rsplit(".", 1)[-1]
    is_multipage = kind == "MultiPage"
    return FormControlSnapshot(
        name=control.name,
        kind=control.kind,
        properties=_display_properties(props),
        children=tuple(_designed_control(c, sites, is_multipage) for c in control.children),
        left=_points(left),
        top=_points(top),
        width=None if size_w is None else _points(size_w),
        height=None if size_h is None else _points(size_h),
        caption=caption if isinstance(caption, str) else None,
        tip=tip.text if tip is not None else None,
        font=_font_of(control),
        # pyOpenVBA's set_font needs a TextProps on the record.
        can_set_font=control.record is not None and getattr(control.record, "text_props", None) is not None,
        # A MultiPage's TabStrip and its pages are laid out by the MultiPage.
        editable=not in_multipage and bool(control.name) and control.record is not None,
    )


def _design_of(form: Any, storage: FormStorage | None) -> FormDesignSnapshot:
    sites = _sites(form)
    props = form.properties()
    size = props.get("DisplayedSize")
    caption = _vbframe_value(form.designer_source, "Caption")
    if caption is None:
        stored = props.get("Caption")
        caption = stored if isinstance(stored, str) else form.name
    return FormDesignSnapshot(
        name=form.name,
        properties=_display_properties(props),
        controls=tuple(_designed_control(c, sites) for c in form.controls),
        storage=storage,
        caption=caption,
        width=_points(size.width) if size is not None else None,
        height=_points(size.height) if size is not None else None,
    )


try:  # pyOpenVBA's own default control sizes (HIMETRIC), for controls that store none
    from pyopenvba.forms import _DEFAULT_SIZE as _DEFAULT_SIZES  # type: ignore[attr-defined]
except ImportError:  # pragma: no cover - a later pyOpenVBA may move it
    _DEFAULT_SIZES = {}


def read_form_design(storage: FormStorage, name: str, code_page: int) -> FormDesignSnapshot:
    """The layout a designer storage holds; ``problem`` set when it cannot be read."""
    try:
        cfb = _scratch_with(storage, name)
        return _design_of(read_form(cfb, name, code_page=code_page), storage)
    except Exception as exc:  # noqa: BLE001 - shown to the user, never fatal
        return FormDesignSnapshot(name=name, problem=f"{type(exc).__name__}: {exc}", storage=storage)


def describe_form_storage(storage: FormStorage | None, name: str, code_page: int) -> str:
    """A plain-text listing of a layout, for the save review's diff."""
    if storage is None:
        return ""
    design = read_form_design(storage, name, code_page)
    if design.problem:
        return f"UserForm {name}: layout could not be read ({design.problem})\n"
    lines = [f'UserForm {name}  caption="{design.caption}"  size={design.width} x {design.height}']

    def visit(items: tuple[FormControlSnapshot, ...], depth: int) -> None:
        for c in items:
            pad = "  " * depth
            label = c.name or "(tabs)"
            text = f'{pad}{c.short_kind} {label}  at {c.left},{c.top}  size {c.width} x {c.height}'
            if c.caption:
                text += f'  caption="{c.caption}"'
            if c.tip:
                text += f'  tip="{c.tip}"'
            if c.font is not None:
                text += f"  font={c.font[0]} {c.font[1]}{' bold' if c.font[2] else ''}"
            lines.append(text)
            visit(c.children, depth + 1)

    visit(design.controls, 1)
    lines.append(f"({storage.nbytes} bytes of designer data)")
    return "\n".join(lines) + "\n"


def form_storage_named(storage: FormStorage, name: str, code_page: int) -> FormStorage:
    """``storage`` with its designer header naming the form ``name``.

    The ``\\x03VBFrame`` text opens ``Begin {GUID} <form name>``; a form copied
    or renamed under another name gets that line rewritten and nothing else.
    """
    raw = storage.stream(_VBFRAME)
    if raw is None:
        return storage
    encoding = _encoding_for_codepage(code_page)
    text = raw.decode(encoding, errors="replace")
    renamed = _BEGIN_RE.sub(lambda m: m.group(1) + name, text, count=1)
    if renamed == text:
        return storage
    data = renamed.encode(encoding, errors="replace")
    return FormStorage(
        streams=tuple((p, data if p == _VBFRAME else d) for p, d in storage.streams),
        storages=storage.storages,
    )


def export_form_files(storage: FormStorage, name: str, code_page: int) -> tuple[str, bytes]:
    """The designer text a ``.frm`` file opens with and its ``.frx``, as the VBA editor exports a form.

    The ``.frx`` is a 24-byte header and the form's storage as a compound file
    of its own. The VBA editor takes the form's size from the ``.frm``; the
    header's sizes only have to be there.
    """
    raw = storage.stream(_VBFRAME)
    if raw is None:
        raise AdapterError(f"The layout of {name} has no designer header.")
    text = form_storage_named(storage, name, code_page).stream(_VBFRAME)
    assert text is not None
    header = _TYPEINFO_RE.sub("", text.decode(_encoding_for_codepage(code_page), errors="replace"))
    header = header.replace("\r\n", "\n")
    end = header.rfind("\nEnd")
    if end < 0:
        raise AdapterError(f"The designer header of {name} is incomplete.")
    header = f'{header[:end]}\n   OleObjectBlob   =   "{name}.frx":0000{header[end:].rstrip()}\n'
    cfb = _scratch_cfb()
    for item in list(cfb.list_storages_at([])):
        cfb.remove_storage_at([], item)
    for item in list(cfb.list_streams_at([])):
        cfb.remove_stream(item)
    _write_streams(cfb, [], storage)
    data = cfb.to_bytes()
    return header, struct.pack("<2sHI8xII", b"LB", 8, len(data), 6396, 5196) + data


def same_layout(a: FormStorage | None, b: FormStorage | None) -> bool:
    """Equal storages, or equal but for the TypeInfoVer line an edit drops."""
    if a == b:
        return True
    if a is None or b is None:
        return False

    def plain(storage: FormStorage) -> FormStorage:
        raw = storage.stream(_VBFRAME)
        if raw is None:
            return storage
        stripped = _TYPEINFO_RE.sub("", raw.decode("latin-1")).encode("latin-1")
        return FormStorage(
            streams=tuple((p, stripped if p == _VBFRAME else d) for p, d in storage.streams),
            storages=storage.storages,
        )

    return plain(a) == plain(b)


def new_form_storage(name: str, caption: str, code_page: int, *, width: float | None = None,
                     height: float | None = None) -> tuple[FormStorage, str]:
    """An empty UserForm as Excel makes one: its storage and its module header."""
    cfb = _scratch_cfb()
    header = create_form(cfb, name, caption=caption, width=width, height=height, code_page=code_page)
    cfb = CFB.from_bytes(cfb.to_bytes())
    # create_form also puts the caption on the form's own record, which Excel
    # draws as a line of text at the top of the form: an edit drops it.
    storage = edit_form_storage(_read_storage(cfb, [name]), name, code_page, lambda _editor: None)
    return storage, to_editor_text(header)


def drop_record_caption(form: Any) -> bool:
    """Clear the caption on the form's own record; True if it had one.

    A form has two captions (pyOpenVBA's ``VBAForm.set_property``): the
    ``\x03VBFrame`` header's, which is the title bar, and its record's, which
    Excel draws like a Frame's caption, as a line of text at the top inside
    the form that pushes its controls down. Forms made in Excel have none;
    pyOpenVBA writes it on every new form and caption edit. The header's stays.
    """
    if form.get("Caption") is None:
        return False
    form.set_property("Caption", None)
    return True


def has_record_caption(design: FormDesignSnapshot) -> bool:
    """True when the form shows a caption line inside it (see ``drop_record_caption``)."""
    return any(name == "Caption" for name, _value in design.properties)


class FormLayoutEditor:
    """Edits one form's layout through pyOpenVBA, on a scratch copy of its storage."""

    def __init__(self, form: Any, code_page: int) -> None:
        self._form = form
        self._encoding = _encoding_for_codepage(code_page)

    # lookups
    def _control(self, name: str) -> Any:
        try:
            return self._form.control(name)
        except KeyError as exc:
            raise AdapterError(f"The form has no control named {name!r}.") from exc

    def _site(self, name: str) -> Any:
        control = self._control(name)
        site = _sites(self._form).get(id(control))
        if site is None:
            raise AdapterError(f"{name!r} has no site record.")
        return site

    def names(self) -> set[str]:
        return {c.name.casefold() for c in self._form.walk() if c.name}

    # the form itself
    def set_form_caption(self, text: str) -> None:
        # Sets the title bar and the record's caption; edit_form_storage drops the latter.
        self._form.set_property("Caption", text)

    def set_form_size(self, width: float, height: float) -> None:
        width, height = max(width, 12.0), max(height, 12.0)
        self._form.set_property("DisplayedSize", Size(_himetric(width), _himetric(height)))
        source = self._form.designer_source
        for key, value in (("ClientWidth", width), ("ClientHeight", height)):
            source = re.sub(
                rf"^(\s*{key}\s*=\s*)\d+",
                lambda m, v=value: f"{m.group(1)}{round(v * _TWIPS_PER_POINT)}",
                source,
                count=1,
                flags=re.MULTILINE,
            )
        if source != self._form.designer_source:
            self._form.designer_source = source
            self._form._header_edited = True

    # controls
    def add_control(self, kind: str, name: str, *, container: str | None = None, left: float = 6,
                    top: float = 6, width: float | None = None, height: float | None = None) -> None:
        if kind not in FORM_CONTROL_KINDS:
            raise AdapterError(f"Unknown control kind {kind!r}.")
        try:
            self._form.add_control(kind, name, container=container, left=left, top=top,
                                   width=width, height=height)
        except FormParseError as exc:
            raise AdapterError(str(exc)) from exc

    def remove_control(self, name: str) -> None:
        try:
            self._form.remove_control(name)
        except (FormParseError, KeyError) as exc:
            raise AdapterError(str(exc)) from exc

    def set_caption(self, name: str, text: str | None) -> None:
        try:
            self._control(name).set_property("Caption", text if text else None)
        except FormParseError as exc:
            raise AdapterError(f"{name!r} has no caption.") from exc

    def set_geometry(self, name: str, *, left: float | None = None, top: float | None = None,
                     width: float | None = None, height: float | None = None) -> None:
        control = self._control(name)
        if left is not None or top is not None:
            site = self._site(name)
            old_left, old_top = site.position or (0, 0)
            site.position = (
                old_left if left is None else _himetric(max(left, -10000.0)),
                old_top if top is None else _himetric(max(top, -10000.0)),
            )
            site.mask |= 1 << 8
        if width is not None or height is not None:
            kind = control.kind.rsplit(".", 1)[-1]
            if kind in _FIXED_SIZE_KINDS:
                raise AdapterError(f"A {kind} keeps the size it was made at; resize it in the VBA editor.")
            props = control.properties()
            size = props.get("Size") or props.get("DisplayedSize")
            if size is None:
                default = _DEFAULT_SIZES.get(kind, (2540, 635))
                size = Size(*default)
            new = Size(
                size.width if width is None else _himetric(max(width, 1.0)),
                size.height if height is None else _himetric(max(height, 1.0)),
            )
            control.set_property("Size", new)

    def set_tip(self, name: str, text: str | None) -> None:
        site = self._site(name)
        if text:
            fits = all(ord(c) <= 0xFF for c in text)
            site.strings["ControlTipText"] = StoredString(text, fits, b"", edited=True)
            site.mask |= 1 << 11
        else:
            site.strings.pop("ControlTipText", None)
            site.values.pop("ControlTipTextData", None)
            site.mask &= ~(1 << 11)

    def set_font(self, name: str, face: str, size: float, bold: bool) -> None:
        try:
            self._control(name).set_font(face, size, bold=bold)
        except (FormParseError, ValueError) as exc:
            raise AdapterError(str(exc)) from exc

    def rename_control(self, old: str, new: str) -> None:
        if new.casefold() != old.casefold() and new.casefold() in self.names():
            raise AdapterError(f"The form already has a control named {new!r}.")
        control = self._control(old)
        site = self._site(old)
        stored = site.strings.get("Name")
        compressed = stored.compressed if stored is not None else True
        site.strings["Name"] = StoredString(new, compressed and all(ord(c) <= 0xFF for c in new), b"", edited=True)
        site.mask |= 1 << 0
        control.name = new


def edit_form_storage(storage: FormStorage, name: str, code_page: int, edit) -> FormStorage:
    """Apply ``edit(FormLayoutEditor)`` to a copy of ``storage``; return the new storage."""
    cfb = _scratch_with(storage, name)
    try:
        form = read_form(cfb, name, code_page=code_page)
    except Exception as exc:
        raise AdapterError(f"The layout of {name} could not be read: {exc}") from exc
    edit(FormLayoutEditor(form, code_page))
    drop_record_caption(form)
    # The designer header's TypeInfoVer names the type information VBA compiled
    # for the form's controls. Left in place after an edit, Excel refuses the
    # form ("The ActiveX Designer's Type Information does not match what was
    # saved"), and a raised number does not help; without it VBA builds the
    # type information again on load, as for a new form, which has none.
    # Measured with Excel 365 loading the saved add-in (tests/integration/test_live_userforms.py).
    header = _TYPEINFO_RE.sub("", form.designer_source)
    if header != form.designer_source:
        form.designer_source = header
        form._header_edited = True
    try:
        form.write_back(cfb)
        result = CFB.from_bytes(cfb.to_bytes())
        edited = _read_storage(result, [name])
        read_form(result, name, code_page=code_page)  # the edit must read back
    except AdapterError:
        raise
    except Exception as exc:
        raise AdapterError(f"The edited layout of {name} could not be written: {exc}") from exc
    return edited


def _replace_form_storages(host: Any, draft: DocumentDraft) -> bool:
    """Write the layouts the draft adds or edits into the host's project; True if any."""
    cfb = host._get_cfb()
    root = list(host._project_root())
    code_page = draft.baseline.code_page
    changed = False
    for module in draft.changed_form_layouts():
        assert module.form_storage is not None
        existing = {s.casefold(): s for s in cfb.list_storages_at(root)}
        name = module.origin_name or module.current_name
        if name.casefold() in existing:
            cfb.remove_storage_at(root, existing[name.casefold()])
        _write_storage(cfb, root, name, form_storage_named(module.form_storage, name, code_page))
        changed = True
    return changed


def _expected_layouts(draft: DocumentDraft) -> dict[str, FormStorage]:
    """Case-folded form name -> the storage a save must leave, for forms it writes."""
    code_page = draft.baseline.code_page
    out: dict[str, FormStorage] = {}
    for module in draft.new_forms():
        assert module.form_storage is not None
        out[module.current_name.casefold()] = form_storage_named(
            module.form_storage, module.current_name, code_page
        )
    for module in draft.changed_form_layouts():
        assert module.form_storage is not None
        name = module.origin_name or module.current_name
        out[name.casefold()] = form_storage_named(module.form_storage, name, code_page)
    return out


def _make_unique_temp_name(project: Any) -> str:
    """ASCII temp component name guaranteed unique and short (plan 14 Stage H)."""
    import uuid

    existing = {m.name.casefold() for m in project.modules}
    for _ in range(100):
        candidate = f"VBAAE_TMP_{uuid.uuid4().hex[:6].upper()}"
        if candidate.casefold() not in existing:
            return candidate
    raise AdapterError("Could not generate a temporary module name for rename.")
