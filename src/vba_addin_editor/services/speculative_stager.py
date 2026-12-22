"""Idle-time speculative candidate pre-build and antivirus pre-scan.

While the user pauses after an edit (Ribbon XML, VBA module, UserForm, icon),
this service builds, verifies, writes a sibling candidate file, and runs a
read-only open (``prescan.open_for_read``) in the background. When the user
then presses Save, ``SaveService.save_addin`` reuses the already-built,
already-verified, already-scanned file so the critical path collapses to
``unload -> 1 ms NTFS rename -> reload``.
"""

from __future__ import annotations

import hashlib
import threading
from dataclasses import astuple, dataclass, field, replace
from pathlib import Path
from typing import TYPE_CHECKING

from vba_addin_editor.domain.changes import compute_changes
from vba_addin_editor.domain.document import DocumentDraft
from vba_addin_editor.domain.results import SaveResult
from vba_addin_editor.platform import paths
from vba_addin_editor.platform import prescan as prescan_mod
from vba_addin_editor.platform import windows_file_ops as wfo

if TYPE_CHECKING:
    from vba_addin_editor.services.save_service import SaveService


def draft_state_key(draft: DocumentDraft) -> str:
    """Deterministic digest of everything in ``draft`` that affects the saved bytes."""
    h = hashlib.sha256()
    h.update(str(draft.baseline.path).encode("utf-8", errors="replace"))
    h.update(b"\0")
    h.update(draft.baseline.file_fingerprint.sha256.encode("ascii", errors="replace"))
    h.update(b"\0")
    h.update(b"1" if draft.signed_save_confirmed else b"0")

    for mod in draft.modules:
        h.update(b"\x1eM:")
        h.update(mod.id.encode("utf-8", errors="replace"))
        h.update(b"|")
        h.update((mod.origin_name or "").encode("utf-8", errors="replace"))
        h.update(b"|")
        h.update(mod.current_name.encode("utf-8", errors="replace"))
        h.update(b"|")
        h.update(b"1" if mod.is_new else b"0")
        h.update(b"1" if mod.is_deleted else b"0")
        h.update(mod.pyopenvba_kind.encode("ascii", errors="replace"))
        h.update(b"|")
        h.update(mod.project_item_kind.encode("ascii", errors="replace"))
        h.update(b"|")
        h.update(mod.body.encode("utf-8", errors="replace"))
        if mod.form_storage is not None:
            h.update(b"|F:")
            for name, data in mod.form_storage.streams:
                h.update(name.encode("utf-8", errors="replace"))
                h.update(b"=")
                h.update(data)
            for name, clsid in mod.form_storage.storages:
                h.update(name.encode("utf-8", errors="replace"))
                h.update(b"=")
                h.update(clsid)

    for part in draft.modified_xml_parts():
        h.update(b"\x1eX:")
        h.update(part.path.encode("utf-8", errors="replace"))
        h.update(b"|")
        h.update((part.encoding or "").encode("ascii", errors="replace"))
        h.update(b"|")
        h.update(part.bom)
        h.update(b"|")
        h.update(part.newline.encode("ascii", errors="replace"))
        h.update(b"|")
        h.update((part.text or "").encode("utf-8", errors="replace"))

    for item in draft.binary_parts:
        h.update(b"\x1eB:")
        h.update(item.path.encode("utf-8", errors="replace"))
        h.update(b"|")
        h.update(hashlib.sha256(item.data).digest())

    for removed in draft.removed_parts:
        h.update(b"\x1eR:")
        h.update(removed.encode("utf-8", errors="replace"))

    for ref in draft.added_references:
        h.update(b"\x1eL:")
        h.update(repr(astuple(ref)).encode("utf-8", errors="replace"))

    return h.hexdigest()


def _clone_draft_for_staging(draft: DocumentDraft) -> DocumentDraft:
    """Shallow-share frozen ``baseline`` (and immutable package bytes); copy mutable fields."""
    return DocumentDraft(
        baseline=draft.baseline,
        modules=[replace(m) for m in draft.modules],
        xml_parts=[replace(p) for p in draft.xml_parts],
        binary_parts=list(draft.binary_parts),
        removed_parts=list(draft.removed_parts),
        added_references=list(draft.added_references),
        signed_save_confirmed=draft.signed_save_confirmed,
    )


def _unlink_quiet(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


@dataclass
class StagedCandidate:
    """A candidate package built, verified, written, and (being) pre-scanned."""

    draft_key: str
    original_path: Path
    candidate_path: Path
    built: bytes
    candidate_identity: tuple[int, int, int, int] | None
    vba_unchanged: bool
    prescan_done: threading.Event = field(default_factory=threading.Event)
    prescan_ok: bool = False

    def matches(self, draft: DocumentDraft) -> bool:
        if self.original_path != draft.baseline.path:
            return False
        if self.draft_key != draft_state_key(draft):
            return False
        if not self.candidate_path.exists():
            return False
        if self.candidate_identity is not None:
            try:
                if paths.file_identity(self.candidate_path) != self.candidate_identity:
                    return False
            except OSError:
                return False
        return True

    def discard(self) -> None:
        _unlink_quiet(self.candidate_path)


class SpeculativeStager:
    """Holds at most one pre-built, pre-scanned candidate for the active draft."""

    def __init__(self, *, opener=prescan_mod.open_for_read) -> None:
        self._opener = opener
        self._lock = threading.Lock()
        self._generation = 0
        self._in_flight_key: str | None = None
        self._staged: StagedCandidate | None = None
        self._thread: threading.Thread | None = None
        self._sweeps: list[threading.Thread] = []

    @property
    def ready_key(self) -> str | None:
        with self._lock:
            return self._staged.draft_key if self._staged is not None else None

    def stage(self, draft: DocumentDraft, save_service: SaveService) -> None:
        """Build, verify, write, and pre-scan ``draft`` on a background thread."""
        changes = compute_changes(draft)
        if changes.is_empty:
            with self._lock:
                self._generation += 1
                self._in_flight_key = None
                old, self._staged = self._staged, None
            self._sweep(old)
            return
        key = draft_state_key(draft)
        with self._lock:
            if self._staged is not None and self._staged.draft_key == key:
                return
            if self._in_flight_key == key:
                return
            self._generation += 1
            gen = self._generation
            self._in_flight_key = key
            old = self._staged
            self._staged = None
        self._sweep(old)

        cloned = _clone_draft_for_staging(draft)
        thread = threading.Thread(
            target=self._run,
            args=(gen, key, cloned, save_service),
            name="vbaae-stage",
            daemon=True,
        )
        with self._lock:
            self._thread = thread
        thread.start()

    def _sweep(self, old: StagedCandidate | None) -> None:
        """Delete ``old``'s file on a thread: while the antivirus still reads the file, deleting
        it waits, up to a second for a large add-in, and the caller is the window's thread."""
        if old is None:
            return
        thread = threading.Thread(target=old.discard, name="vbaae-sweep", daemon=True)
        self._sweeps = [t for t in self._sweeps if t.is_alive()] + [thread]
        thread.start()

    def _is_current(self, gen: int) -> bool:
        with self._lock:
            return self._generation == gen

    def _run(self, gen: int, key: str, draft: DocumentDraft, save_service: SaveService) -> None:
        candidate: Path | None = None
        try:
            changes = compute_changes(draft)
            if changes.is_empty or not self._is_current(gen):
                return
            if save_service._composite_preflight(draft, changes) is not None:
                return
            if save_service._validate_draft_parts(draft, changes.has_vba_changes) is not None:
                return
            original = draft.baseline.path
            reference = save_service._reference_bytes(draft, original)
            if reference is None or not self._is_current(gen):
                return
            built = save_service._build_candidate(reference, draft, changes)
            if isinstance(built, SaveResult) or not self._is_current(gen):
                return
            ok, _problems = save_service._verify_candidate(reference, built, draft, changes)
            if not ok or not self._is_current(gen):
                return
            candidate = paths.candidate_path_for(original)
            wfo.write_verified(candidate, built)
            identity = paths.file_identity(candidate)
            staged = StagedCandidate(
                draft_key=key,
                original_path=original,
                candidate_path=candidate,
                built=built,
                candidate_identity=identity,
                vba_unchanged=not changes.has_vba_changes,
            )
            with self._lock:
                if self._generation != gen:
                    _unlink_quiet(candidate)
                    return
                old = self._staged
                self._staged = staged
                self._in_flight_key = None
            if old is not None:
                old.discard()
            try:
                staged.prescan_ok = bool(self._opener(candidate))
            except OSError:
                staged.prescan_ok = False
            finally:
                staged.prescan_done.set()
        except Exception:  # noqa: BLE001 - speculative work never surfaces errors to UI
            if candidate is not None:
                _unlink_quiet(candidate)
        finally:
            with self._lock:
                if self._generation == gen and self._in_flight_key == key:
                    self._in_flight_key = None

    def take(self, draft: DocumentDraft) -> StagedCandidate | None:
        """Claim the staged candidate if it matches ``draft``, else discard any stale one.

        One of this very draft still being built is waited for: that is sooner
        than building it again. Not for the Tk thread.
        """
        with self._lock:
            building, thread = self._in_flight_key, self._thread
        if building is not None and thread is not None and building == draft_state_key(draft):
            thread.join()
        with self._lock:
            self._generation += 1
            self._in_flight_key = None
            staged = self._staged
            self._staged = None
        if staged is None:
            return None
        if staged.matches(draft):
            return staged
        staged.discard()
        return None

    def discard(self) -> None:
        """Invalidate any in-flight staging and delete any staged candidate file."""
        with self._lock:
            self._generation += 1
            self._in_flight_key = None
            staged = self._staged
            self._staged = None
        if staged is not None:
            staged.discard()
        for thread in self._sweeps:  # the program may be about to end
            thread.join(timeout=5)

    def wait_idle(self, timeout: float = 5.0) -> None:
        """Wait for the current background staging thread to finish (for tests)."""
        with self._lock:
            thread = self._thread
        if thread is not None and thread.is_alive():
            thread.join(timeout=timeout)
