"""Get a loaded add-in ready for in-place updates before the first save.

Priming (``live_patch.plan_prime``) loads the add-in once more, which takes
Excel a second or two. Left to the first save, the user waits for it; done
here, it happens while they are still editing. The file on disk is the same
file before and after; only what Excel has loaded changes.

It keeps out of the user's way: nothing happens while they are in Excel, one of
the add-in's forms is open, Excel is busy, or Excel holds unsaved changes. The
next pause in editing tries again.
"""

from __future__ import annotations

import threading
from collections.abc import Callable
from pathlib import Path

from vba_addin_editor.domain.changes import compute_changes
from vba_addin_editor.domain.document import DocumentDraft
from vba_addin_editor.platform import office_live, paths
from vba_addin_editor.platform import prescan as prescan_mod
from vba_addin_editor.platform import windows_file_ops as wfo
from vba_addin_editor.services import live_patch
from vba_addin_editor.services.save_service import SaveService

IDLE = "idle"
WORKING = "working"
READY = "ready"  # Excel has the add-in loaded so that the next save needs no reload
SKIPPED = "skipped"
FAILED = "failed"


class LivePrimer:
    """One priming at a time; ``state`` is safe to poll from the UI thread."""

    def __init__(self, *, swap_factory: Callable[..., office_live.HostSwap] | None = None) -> None:
        self._swap_factory = swap_factory
        self._thread: threading.Thread | None = None
        self._given_up: set[tuple[Path, str]] = set()  # add-ins Excel would not prime
        self.state = IDLE
        self.path: Path | None = None
        self.error: str | None = None  # set when Excel was left without the add-in

    @property
    def busy(self) -> bool:
        thread = self._thread
        return thread is not None and thread.is_alive()

    def settle(self) -> None:
        """Wait until a priming in flight is over: the file and Excel are then as they should be."""
        thread = self._thread
        if thread is not None and thread.is_alive():
            thread.join()

    def start(self, draft: DocumentDraft, service: SaveService) -> bool:
        """Prime ``draft``'s add-in on a thread when its next save could then go in place."""
        path = draft.baseline.path
        if self.busy or office_live.host_of(path) != office_live.EXCEL:
            return False
        if (path, draft.baseline.file_fingerprint.sha256) in self._given_up:
            return False
        baseline = draft.baseline.package_bytes
        if baseline is None:
            return False
        # Everything read from the draft is read here: the user keeps editing it.
        plan = live_patch.plan_prime(
            draft,
            compute_changes(draft),
            baseline,
            service.package_adapter,
            pins=office_live.pinned_controls(path),
        )
        if plan is None:
            return False
        self.path, self.state, self.error = path, WORKING, None
        # Non-daemon: exit must not cut in while the file is swapped.
        self._thread = threading.Thread(
            target=self._run, args=(path, draft.baseline.file_fingerprint, plan, service), name="vbaae-prime"
        )
        self._thread.start()
        return True

    def _run(self, path: Path, fingerprint, plan: live_patch.PrimePlan, service: SaveService) -> None:
        try:
            self.state = self._prime(path, fingerprint, plan, service)
        except Exception as exc:  # noqa: BLE001 - background work; the save reloads as usual
            self._given_up.add((path, fingerprint.sha256))
            self.error = str(exc) or type(exc).__name__
            self.state = FAILED

    def _prime(self, path: Path, fingerprint, plan: live_patch.PrimePlan, service: SaveService) -> str:
        make = self._swap_factory or office_live.HostSwap
        shared: Path | None = None
        with make(path) as swap:
            session = service.live_sessions.get(path)
            current = session is not None and session.sha256 == fingerprint.sha256 and not session.stale_pins
            if session is not None and current and swap.can_patch(session.token):
                return READY
            refusal = swap.prime_refusal()
            if refusal is not None:
                if refusal == office_live.NEVER:
                    self._given_up.add((path, fingerprint.sha256))
                return SKIPPED
            if not paths.fingerprint_matches(path, fingerprint):
                return SKIPPED  # the next save deals with a changed file
            try:
                if plan.package is not None:
                    shared = paths.sibling_temp_path(path, kind="live")
                    wfo.write_verified(shared, plan.package)
                    prescan_mod.open_for_read(shared)  # scanned while the add-in is still loaded
                service.live_sessions.pop(path, None)
                if not swap.unload():
                    return SKIPPED
                swap.reload(plan.token, shared, plan.overlay)
            finally:
                if shared is not None:
                    shared.unlink(missing_ok=True)
            if not swap.primed:
                self._given_up.add((path, fingerprint.sha256))
                return SKIPPED
            service.live_sessions[path] = live_patch.LiveSession(
                plan.token, fingerprint.sha256, 1 if plan.overlay is not None else 0, plan.own_ribbon
            )
            return READY
