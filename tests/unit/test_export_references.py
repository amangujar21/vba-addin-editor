"""An export adds the library references the copied code needs (Tools → References)."""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
from helpers import make_service
from pyopenvba import ExcelFile, PowerPointFile

from vba_addin_editor.adapters.pyopenvba_adapter import PyOpenVBAAdapter
from vba_addin_editor.domain.changes import compute_changes, dirty_count
from vba_addin_editor.domain.document import LibraryReference
from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.history_service import restore_package, snapshot_package
from vba_addin_editor.services.recovery_service import RecoveryOpenService, RecoveryService
from vba_addin_editor.services.review_service import ReviewService
from vba_addin_editor.services.session_service import SessionService

SCRIPTING = "{420B2830-E718-11CF-893D-00A0C9054228}"
SCRIPTING_PATH = "C:\\Windows\\System32\\scrrun.dll"
REGEXP = "{3F4DACA7-160D-11D2-A8E9-00104B365C9F}"
CODE = (
    "Public Sub CountWords()\r\n"
    "    Dim seen As New Scripting.Dictionary\r\n"
    '    seen("a") = 1\r\n'
    "    MsgBox seen.Count\r\n"
    "End Sub\r\n"
)


def _addin(path: Path, modules: dict[str, str], references=(), *, powerpoint: bool = False) -> Path:
    """An add-in from Office's blank template with ``modules`` and extra library references."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".ppam":  # pyOpenVBA writes .pptm; the tests use it as an add-in
        made = _addin(path.with_suffix(".pptm"), modules, references, powerpoint=True)
        shutil.copy2(made, path)
        return path
    powerpoint = powerpoint or path.suffix.lower() == ".pptm"
    with (PowerPointFile if powerpoint else ExcelFile).create_new(path) as host:
        for name, code in modules.items():
            host.vba_project().add_module(name, code)
        for name, guid, major, minor, ref_path, description in references:
            host.add_reference(name, guid, major, minor, path=ref_path, description=description)
        host.save()
    return path


SCRIPTING_REF = ("Scripting", SCRIPTING, 1, 0, SCRIPTING_PATH, "Microsoft Scripting Runtime")
REGEXP_REF = ("VBScript_RegExp_55", REGEXP, 5, 5, "C:\\Windows\\System32\\vbscript.dll\\3",
              "Microsoft VBScript Regular Expressions 5.5")


def _open(path: Path):
    return DocumentService().open(path)


def _libids(path: Path) -> dict[str, str]:
    return {r.guid.upper(): r.libid for r in PyOpenVBAAdapter().declared_references(path) if r.guid}


@pytest.fixture()
def source(tmp_path: Path):
    return _open(_addin(tmp_path / "src" / "Words.xlam", {"WordTools": CODE}, [SCRIPTING_REF, REGEXP_REF]))


def test_missing_references_are_added_and_saved(tmp_path: Path, source):
    target_path = _addin(tmp_path / "work" / "Target.xlam", {"Main": "Public Sub Hello()\r\nEnd Sub\r\n"})
    target = _open(target_path)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_module("WordTools")], suffix="_T")
    assert plan.ok, plan.describe()
    assert [r.guid for r in plan.draft.added_references] == [SCRIPTING, REGEXP]
    assert any("Microsoft Scripting Runtime" in s for s in plan.summary)
    assert not any("Tools → References" in w for w in plan.warnings)
    assert target.added_references == []  # the plan works on a copy

    ps.apply_port(target, plan)
    assert [r.name for r in target.added_references] == ["Scripting", "VBScript_RegExp_55"]
    changes = compute_changes(target)
    assert changes.references_added == ("Microsoft Scripting Runtime", "Microsoft VBScript Regular Expressions 5.5")
    assert changes.has_vba_changes and "VBA — Reference added" in changes.summary_lines()
    assert dirty_count(target) == 3  # the module and two references

    result = make_service().save_addin(target)
    assert result.kind == "success", result.message
    assert target.added_references == [] and not target.is_dirty()
    # Declared exactly as the source declares them: GUID, version, path and name.
    source_ids, saved_ids = _libids(source.baseline.path), _libids(target_path)
    assert saved_ids[SCRIPTING] == source_ids[SCRIPTING]
    assert saved_ids[REGEXP] == source_ids[REGEXP]
    reopened = _open(target_path)
    assert "Dim seen As New Scripting.Dictionary" in reopened.find_current("WordTools").body

    # Exporting again adds no second reference.
    again = ps.plan_export(source, reopened, [ps.ExportItem.of_macro("WordTools", "CountWords")], suffix="_U")
    assert again.ok and again.draft.added_references == []


def test_references_the_target_has_are_not_added(tmp_path: Path, source):
    target = _open(_addin(tmp_path / "work" / "Target.xlam", {"Main": "Sub A()\r\nEnd Sub\r\n"}, [SCRIPTING_REF]))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_module("WordTools")], suffix="_T")
    assert plan.ok, plan.describe()
    assert [r.guid for r in plan.draft.added_references] == [REGEXP]
    # Nothing copied (a reused copy) adds nothing either, references included.
    unchecked = ps.plan_export(
        source, target, [ps.ExportItem.of_module("WordTools")], suffix="_T", check_references=False
    )
    assert unchecked.draft.added_references == []


def test_a_different_library_of_the_same_name_is_reported(tmp_path: Path, source):
    other = ("Scripting", "{11111111-2222-3333-4444-555555555555}", 1, 0, "C:\\x.dll", "Some Other Scripting")
    target = _open(_addin(tmp_path / "work" / "Target.xlam", {"Main": "Sub A()\r\nEnd Sub\r\n"}, [other]))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_module("WordTools")], suffix="_T")
    assert plan.ok, plan.describe()
    assert [r.guid for r in plan.draft.added_references] == [REGEXP]
    assert any("different library of that name" in w for w in plan.warnings)


def test_powerpoint_add_in_gets_the_reference(tmp_path: Path):
    source = _open(_addin(tmp_path / "src" / "Words.pptm", {"WordTools": CODE}, [SCRIPTING_REF]))
    target_path = _addin(tmp_path / "work" / "Target.ppam", {"Main": "Sub A()\r\nEnd Sub\r\n"})
    target = _open(target_path)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_module("WordTools")], suffix="_P")
    assert plan.ok, plan.describe()
    ps.apply_port(target, plan)
    assert make_service().save_addin(target).kind == "success"
    assert SCRIPTING in _libids(target_path)


def test_verification_refuses_a_reference_nobody_asked_for(tmp_path: Path, source):
    target_path = _addin(tmp_path / "work" / "Target.xlam", {"Main": "Sub A()\r\nEnd Sub\r\n"})
    target = _open(target_path)
    target.added_references.append(LibraryReference("Scripting", SCRIPTING, 1, 0, 0, SCRIPTING_PATH, "Scripting"))
    adapter = PyOpenVBAAdapter()
    data = target.baseline.package_bytes
    built = adapter.build_candidate_bytes(data, target, allow_signature_removal=False)
    assert adapter.verify_candidate(data, built, target).ok
    target.added_references.clear()
    result = adapter.verify_candidate(data, built, target)
    assert not result.ok and "Unexpected library reference" in " ".join(result.problems)
    # A reference the draft adds and the candidate lacks is caught too.
    target.added_references.append(LibraryReference("VBScript_RegExp_55", REGEXP, 5, 5))
    result = adapter.verify_candidate(data, built, target)
    assert "was not added" in " ".join(result.problems)


def test_reference_alone_is_a_change_and_review_shows_it(tmp_path: Path):
    path = _addin(tmp_path / "work" / "Target.xlam", {"Main": "Sub A()\r\nEnd Sub\r\n"})
    root = tmp_path / "sessions"
    sessions = SessionService(session_root=root)
    session = sessions.open(path)
    session.draft.added_references.append(LibraryReference("Scripting", SCRIPTING, 1, 0, 0, SCRIPTING_PATH,
                                                           "Microsoft Scripting Runtime"))
    assert session.draft.is_dirty()
    review = ReviewService().build(session)
    item = next(i for i in review.items if i.target_id == f"ref:{SCRIPTING}")
    assert item.operations == ("add",) and "Microsoft Scripting Runtime" in (item.new_name or "")
    sessions.close(session)


def test_undo_and_recovery_keep_added_references(tmp_path: Path, source):
    target_path = _addin(tmp_path / "work" / "Target.xlam", {"Main": "Sub A()\r\nEnd Sub\r\n"})
    root = tmp_path / "sessions"
    sessions = SessionService(session_root=root)
    recovery = RecoveryService(session_root=root)
    session = sessions.open(target_path)
    draft = session.draft
    before = snapshot_package(draft)
    ps.apply_port(draft, ps.plan_export(source, draft, [ps.ExportItem.of_module("WordTools")], suffix="_T"))
    after = snapshot_package(draft)
    restore_package(draft, before)
    assert draft.added_references == []
    restore_package(draft, after)
    assert [r.guid for r in draft.added_references] == [SCRIPTING, REGEXP]

    session.bump()
    assert recovery.checkpoint(session) is None
    data = recovery._serialize(session, cursor=None)
    recovery._validate_checkpoint(data, session.session_dir)
    bad = dict(data["draft"]["added_references"][0], path="C:\\a#b.dll")
    broken = {**data, "draft": {**data["draft"], "added_references": [bad]}}
    with pytest.raises(ValueError, match="invalid reference"):
        recovery._validate_checkpoint(broken, session.session_dir)
    directory = session.session_dir
    sessions.close(session)
    opened = RecoveryOpenService(recovery, sessions).open_recoverable(directory)
    assert opened.status == "clean" and opened.session is not None
    assert opened.session.draft.added_references == draft.added_references


POWERPOINT = "{91493440-5A91-11CF-8700-00AA0060263B}"
POWERPOINT_REF = ("PowerPoint", POWERPOINT, 2, 12, "C:\\Program Files\\Microsoft Office\\root\\Office16\\MSPPT.OLB",
                  "Microsoft PowerPoint 16.0 Object Library")
DECK_CODE = (
    "Public Sub MakeDeck()\r\n"
    "    Dim ppt As PowerPoint.Application\r\n"
    "    Set ppt = New PowerPoint.Application\r\n"
    "    ppt.Presentations.Add\r\n"
    "End Sub\r\n"
)


def test_another_hosts_library_comes_along(tmp_path: Path):
    """An Excel add-in that drives PowerPoint early bound needs the PowerPoint library in the copy too."""
    source = _open(_addin(tmp_path / "src" / "Decks.xlam", {"DeckTools": DECK_CODE}, [POWERPOINT_REF]))
    target_path = _addin(tmp_path / "work" / "Target.xlam", {"Main": "Sub A()\r\nEnd Sub\r\n"})
    target = _open(target_path)
    assert POWERPOINT not in _libids(target_path)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("DeckTools", "MakeDeck")], suffix="_T")
    assert plan.ok, plan.describe()
    assert [r.guid for r in plan.draft.added_references] == [POWERPOINT]
    assert any("Microsoft PowerPoint 16.0 Object Library" in s for s in plan.summary)
    ps.apply_port(target, plan)
    assert make_service().save_addin(target).kind == "success"
    assert _libids(target_path)[POWERPOINT] == _libids(source.baseline.path)[POWERPOINT]


def test_the_target_hosts_own_library_is_not_added(tmp_path: Path):
    """Into PowerPoint: the PowerPoint library the Excel source declares is the target's own."""
    source = _open(_addin(tmp_path / "src" / "Decks.xlam", {"DeckTools": DECK_CODE}, [POWERPOINT_REF]))
    target = _open(_addin(tmp_path / "work" / "Target.pptm", {"Main": "Sub A()\r\nEnd Sub\r\n"}))
    plan = ps.plan_export(source, target, [ps.ExportItem.of_macro("DeckTools", "MakeDeck")], suffix="_T")
    assert plan.ok, plan.describe()
    assert plan.draft.added_references == []
