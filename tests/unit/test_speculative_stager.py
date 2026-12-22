"""Tests for idle-time speculative pre-build, pre-scan, and incremental XML snapshots."""

from __future__ import annotations

import threading
from pathlib import Path

from conftest import build_xlam_with_ribbon
from helpers import edit_module1, make_service

from vba_addin_editor.adapters.ooxml_package_adapter import OoxmlPackageAdapter
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.speculative_stager import SpeculativeStager


class _FakeSwap:
    label = "Excel"

    def __init__(self, path: Path) -> None:
        self.path = path
        self.calls: list[str] = []

    def unload(self) -> bool:
        self.calls.append("unload")
        return True

    def reload(self) -> None:
        self.calls.append("reload")


def test_speculative_stager_hits_on_ribbon_live_save(tmp_path: Path):
    xlam = tmp_path / "RibbonStaged.xlam"
    build_xlam_with_ribbon(xlam)
    draft = DocumentService().open(xlam)
    ribbon = next(p for p in draft.xml_parts if "customui" in p.path.lower())
    assert ribbon.text is not None
    ribbon.text = ribbon.text + "\n<!-- staged-ribbon -->"

    scanned: list[Path] = []
    stager = SpeculativeStager(opener=lambda p: (scanned.append(p), True)[1])
    service = make_service(process_probe=lambda p: True)

    stager.stage(draft, service)
    stager.wait_idle()
    assert len(scanned) == 1

    staged = stager.take(draft)
    assert staged is not None
    assert staged.prescan_done.is_set()

    swap = _FakeSwap(xlam)
    result = service.save_addin(draft, swap=swap, staged=staged)
    assert result.kind == "success", result
    assert result.details["staged_hit"] is True
    assert swap.calls == ["unload", "reload"]
    timings = result.details["timings_ms"]
    assert timings["build"] == 0.0
    assert timings["verify"] == 0.0
    assert timings["write"] == 0.0
    assert not list(tmp_path.glob(".*candidate*"))

    reopened = DocumentService().open(xlam)
    reopened_ribbon = next(p for p in reopened.xml_parts if "customui" in p.path.lower())
    assert reopened_ribbon.text is not None and "staged-ribbon" in reopened_ribbon.text


def test_speculative_stager_hits_on_vba_live_save(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)

    stager = SpeculativeStager(opener=lambda _p: True)
    service = make_service(process_probe=lambda p: True)
    stager.stage(draft, service)
    stager.wait_idle()

    staged = stager.take(draft)
    assert staged is not None
    swap = _FakeSwap(work_xlam)
    result = service.save_addin(draft, swap=swap, staged=staged)
    assert result.kind == "success", result
    assert result.details["staged_hit"] is True
    assert result.details["timings_ms"]["build"] == 0.0
    reopened = DocumentService().open(work_xlam)
    mod1 = next(m for m in reopened.modules if m.current_name == "Module1")
    assert "V2" in mod1.body


def test_speculative_stager_invalidates_when_draft_changes(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)

    stager = SpeculativeStager(opener=lambda _p: True)
    service = make_service()
    stager.stage(draft, service)
    stager.wait_idle()
    assert stager.ready_key is not None

    # User keeps typing after staging: stale candidate is rejected and deleted.
    mod1 = next(m for m in draft.modules if m.current_name == "Module1")
    mod1.body += "\n' extra edit"
    assert stager.take(draft) is None
    assert not list(work_xlam.parent.glob(".*candidate*"))


def test_speculative_stager_discard_cleans_up_file(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)

    stager = SpeculativeStager(opener=lambda _p: True)
    stager.stage(draft, make_service())
    stager.wait_idle()
    assert list(work_xlam.parent.glob(".*candidate*"))

    stager.discard()
    assert not list(work_xlam.parent.glob(".*candidate*"))


def test_incremental_xml_snapshot_matches_full_snapshot(tmp_path: Path):
    xlam = tmp_path / "IncSnap.xlam"
    build_xlam_with_ribbon(xlam)
    draft = DocumentService().open(xlam)
    ribbon = next(p for p in draft.xml_parts if "customui" in p.path.lower())
    assert ribbon.text is not None
    ribbon.text = ribbon.text + "\n<!-- inc -->"

    service = make_service()
    result = service.save_addin(draft)
    assert result.kind == "success", result

    full = OoxmlPackageAdapter().snapshot_xml_parts(xlam.read_bytes())
    assert draft.baseline.xml_parts == full


def test_save_uses_the_build_already_running_for_this_draft(work_xlam: Path):
    draft = DocumentService().open(work_xlam)
    edit_module1(draft)
    service = make_service()
    building, go_on = threading.Event(), threading.Event()
    build = service._build_candidate
    built: list[int] = []

    def slow_build(*args):
        built.append(1)
        building.set()
        assert go_on.wait(10)
        return build(*args)

    service._build_candidate = slow_build  # type: ignore[method-assign]
    stager = SpeculativeStager(opener=lambda _p: True)
    stager.stage(draft, service)
    assert building.wait(10)
    threading.Timer(0.1, go_on.set).start()
    staged = stager.take(draft)
    assert staged is not None and staged.prescan_done.is_set() and built == [1]
    staged.discard()

    # Changed since: that build is of no use, so it is not waited for.
    go_on.clear()
    building.clear()
    stager.stage(draft, service)
    assert building.wait(10)
    draft.modules[0].body += "\n' more"
    assert stager.take(draft) is None and not go_on.is_set()
    go_on.set()
    stager.wait_idle()
    assert not list(work_xlam.parent.glob(".*candidate*"))


def test_everything_in_a_draft_counts_and_added_references_do_not_break_it(work_xlam: Path):
    from vba_addin_editor.domain.document import LibraryReference
    from vba_addin_editor.services.speculative_stager import (
        _clone_draft_for_staging,
        draft_state_key,
    )

    draft = DocumentService().open(work_xlam)
    keys = [draft_state_key(draft)]
    for version in (0, 1):
        draft.added_references[:] = [LibraryReference("Lib", "{420B2830-E718-11CF-893D-00A0C9054228}", 1, version)]
        keys.append(draft_state_key(draft))
        assert draft_state_key(_clone_draft_for_staging(draft)) == keys[-1]
    assert len(set(keys)) == 3
