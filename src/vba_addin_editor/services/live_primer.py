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
import time
from collections.abc import Callable
from concurrent.futures import Future, ThreadPoolExecutor, wait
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

# How long an add-in found ready in Excel is taken to be: until then a pause in
# editing plans no load, which takes the Tk thread a moment.
_TRUST_SECONDS = 60.0


def _write_scanned(file: Path, package: bytes) -> None:
    wfo.write_verified(file, package)
    prescan_mod.open_for_read(file)


def _is_current(session: live_patch.LiveSession, sha256: str) -> bool:
    return session.sha256 == sha256 and not session.stale_pins


class LivePrimer:
    """One priming at a time; ``state`` is safe to poll from the UI thread."""

    def __init__(self, *, swap_factory: Callable[..., office_live.HostSwap] | None = None) -> None:
        self._swap_factory = swap_factory
        self._thread: threading.Thread | None = None
        self._given_up: set[tuple[Path, str]] = set()  # add-ins Excel would not prime
        self._seen: tuple[str, float] = ("", 0.0)  # token found ready in Excel, and when
        self.state = IDLE
        self.path: Path | None = None
        self.loaded = False  # the last run loaded the add-in, so Excel checks its formulas now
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
        session = service.live_sessions.get(path)
        token, seen = self._seen
        if (
            session is not None
            and session.token == token
            and _is_current(session, draft.baseline.file_fingerprint.sha256)
            and time.monotonic() - seen < _TRUST_SECONDS
        ):
            # Nothing to load. Asking Excel all the same ends a check of its formulas
            # (``office_live._Pause``) now, so that Save does not wait to break into it.
            self._launch(path, draft, None, service)
            return True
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
        self._launch(path, draft, plan, service)
        return True

    def _launch(
        self, path: Path, draft: DocumentDraft, plan: live_patch.PrimePlan | None, service: SaveService
    ) -> None:
        self.path, self.state, self.error, self.loaded = path, WORKING, None, False
        # Non-daemon: exit must not cut in while the file is swapped.
        self._thread = threading.Thread(
            target=self._run, args=(path, draft.baseline.file_fingerprint, plan, service), name="vbaae-prime"
        )
        self._thread.start()

    def _run(self, path: Path, fingerprint, plan: live_patch.PrimePlan | None, service: SaveService) -> None:
        try:
            self.state = self._prime(path, fingerprint, plan, service)
        except Exception as exc:  # noqa: BLE001 - background work; the save reloads as usual
            self._given_up.add((path, fingerprint.sha256))
            self.error = str(exc) or type(exc).__name__
            self.state = FAILED

    def _prime(self, path: Path, fingerprint, plan: live_patch.PrimePlan | None, service: SaveService) -> str:
        make = self._swap_factory or office_live.HostSwap
        shared: Path | None = None
        if office_live.user_in_excel():
            return SKIPPED  # Excel would miss what they type while it is asked
        with make(path) as swap, ThreadPoolExecutor(1) as pool:
            session = service.live_sessions.get(path)
            if (
                session is not None
                and _is_current(session, fingerprint.sha256)
                and swap.can_patch(session.token)
            ):
                self._seen = (session.token, time.monotonic())
                return READY
            self._seen = ("", 0.0)
            if plan is None:
                return SKIPPED  # no longer as it was: the next pause loads it
            copied = None
            if plan.package is not None:
                shared = paths.sibling_temp_path(path, kind="live")
                copied = pool.submit(_write_scanned, shared, plan.package)  # while Excel is asked
            try:
                return self._load_primed(path, fingerprint, plan, service, swap, shared, copied)
            finally:
                if copied is not None and shared is not None:
                    wait([copied])
                    shared.unlink(missing_ok=True)

    def _load_primed(
        self, path: Path, fingerprint, plan: live_patch.PrimePlan, service: SaveService,
        swap: office_live.HostSwap, shared: Path | None, copied: Future[None] | None,
    ) -> str:
        refusal = swap.prime_refusal()
        if refusal is not None:
            if refusal == office_live.NEVER:
                self._given_up.add((path, fingerprint.sha256))
            return SKIPPED
        if not paths.fingerprint_matches(path, fingerprint):
            return SKIPPED  # the next save deals with a changed file
        if copied is not None:
            copied.result()  # scanned while the add-in is still loaded
        service.live_sessions.pop(path, None)
        if not swap.unload():
            return SKIPPED
        swap.reload(plan.token, shared, plan.overlay)
        if not swap.primed:
            self._given_up.add((path, fingerprint.sha256))
            return SKIPPED
        service.live_sessions[path] = live_patch.LiveSession(
            plan.token, fingerprint.sha256, 1 if plan.overlay is not None else 0, plan.own_ribbon
        )
        self._seen = (plan.token, time.monotonic())
        self.loaded = True
        return READY
