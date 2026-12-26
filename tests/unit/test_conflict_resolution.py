from __future__ import annotations

from pathlib import Path

from helpers import edit_module1, make_service

from vba_addin_editor.services.conflict_service import ConflictService
from vba_addin_editor.services.document_service import DocumentService
from vba_addin_editor.services.recovery_service import RecoveryService
from vba_addin_editor.services.session_service import SessionService


def _disk_edit(path: Path, token: str = "DISK") -> None:
    draft = DocumentService().open(path)
    m1 = next(m for m in draft.modules if m.current_name == "Module1")
    m1.body = m1.body.replace("ORIGINAL", token)
    assert make_service().save_addin(draft).kind == "success"


def test_divergent_edits_require_choice_and_keep_draft(work_xlam: Path, tmp_path: Path):
    sessions = SessionService(session_root=tmp_path / "sessions")
    session = sessions.open(work_xlam)
    edit_module1(session.draft)
    session.bump()
    _disk_edit(work_xlam)
    external, digest, error = ConflictService().snapshot_external(work_xlam)
    assert error is None
    assert external is not None
    assert digest is not None
    service = ConflictService()
    proposal = service.compare(session, external)
    body_items = [item for item in proposal.items if item.property_name == "body" and item.requires_choice]
    assert body_items
    body_items[0].resolution = "keep_draft"
    for item in proposal.items:
        if item.requires_choice and item.resolution is None:
            item.resolution = "keep_draft"
    new_draft = service.apply(session, proposal, external, live_external_hash=digest)
    m1 = next(m for m in new_draft.modules if m.current_name == "Module1")
    assert "V2" in m1.body
    assert "DISK" not in m1.body


def test_draft_addition_is_not_dropped(work_xlam: Path, tmp_path: Path):
    from vba_addin_editor.domain.document import ModuleDisplayKind, ModuleDraft, new_module_id

    sessions = SessionService(session_root=tmp_path / "sessions")
    session = sessions.open(work_xlam)
    session.draft.modules.append(
        ModuleDraft(
            id=new_module_id(),
            origin_name=None,
            current_name="AddedLocal",
            body="Public Sub X()\r\nEnd Sub\r\n",
            kind=ModuleDisplayKind.STANDARD,
            pyopenvba_kind="standard",
            is_new=True,
            is_deleted=False,
            destructive_ops_safe=True,
            can_delete=True,
            can_rename=True,
            project_item_kind="standard",
        )
    )
    session.bump()
    _disk_edit(work_xlam)
    external, digest, err = ConflictService().snapshot_external(work_xlam)
    assert external is not None and digest is not None and err is None
    service = ConflictService()
    proposal = service.compare(session, external)
    assert any(item.structural == "draft_add" for item in proposal.items)
    for item in proposal.items:
        if item.requires_choice and not item.resolution:
            item.resolution = "keep_disk" if item.property_name == "body" else "keep_draft"
        if item.structural == "draft_add":
            item.resolution = "keep_draft"
    new_draft = service.apply(session, proposal, external, live_external_hash=digest)
    names = {m.current_name for m in new_draft.modules if not m.is_deleted}
    assert "AddedLocal" in names


def test_stale_revision_and_external_hash_are_rejected(work_xlam: Path, tmp_path: Path):
    sessions = SessionService(session_root=tmp_path / "sessions")
    session = sessions.open(work_xlam)
    edit_module1(session.draft)
    session.bump()
    _disk_edit(work_xlam)
    external, digest, err = ConflictService().snapshot_external(work_xlam)
    assert external is not None and digest is not None and err is None
    service = ConflictService()
    proposal = service.compare(session, external)
    for item in proposal.items:
        if item.requires_choice:
            item.resolution = "keep_draft"
    session.bump()
    try:
        service.apply(session, proposal, external, live_external_hash=digest)
        raise AssertionError("expected stale_proposal")
    except ValueError as exc:
        assert str(exc) == "stale_proposal"
    session.revision = proposal.binding.revision
    try:
        service.apply(session, proposal, external, live_external_hash="deadbeef")
        raise AssertionError("expected stale_external")
    except ValueError as exc:
        assert str(exc) == "stale_external"


def test_cancel_leaves_session_unchanged(work_xlam: Path, tmp_path: Path):
    sessions = SessionService(session_root=tmp_path / "sessions")
    session = sessions.open(work_xlam)
    edit_module1(session.draft)
    session.bump()
    before = session.draft.modules[0].body
    rev = session.revision
    # Cancel is a UI no-op: compare must not mutate.
    _disk_edit(work_xlam)
    external, _digest, err = ConflictService().snapshot_external(work_xlam)
    assert external is not None and err is None
    ConflictService().compare(session, external)
    assert session.revision == rev
    assert session.draft.modules[0].body == before


def test_commit_adopts_external_baseline(work_xlam: Path, tmp_path: Path):
    root = tmp_path / "sessions"
    sessions = SessionService(session_root=root)
    recovery = RecoveryService(session_root=root)
    session = sessions.open(work_xlam)
    edit_module1(session.draft)
    session.bump()
    recovery.checkpoint(session)
    _disk_edit(work_xlam)
    external, digest, err = ConflictService().snapshot_external(work_xlam)
    assert external is not None and digest is not None and err is None
    service = ConflictService()
    proposal = service.compare(session, external)
    for item in proposal.items:
        if item.requires_choice:
            item.resolution = "keep_draft"
    result = service.commit(
        session,
        proposal,
        external,
        live_external_hash=digest,
        external_path=work_xlam,
        session_service=sessions,
        recovery_service=recovery,
    )
    assert result.kind == "success", result
    assert session.baseline_sha256 == digest
    assert session.captured_path.read_bytes() == work_xlam.read_bytes()
    assert not session.conflicts_pending
    m1 = next(m for m in session.draft.modules if m.current_name == "Module1")
    assert "V2" in m1.body


def _office_saved_too(tmp_path: Path):
    """The first ribbon and a macro here; a slide, a module and a rewritten package there."""
    import re
    import zipfile

    from test_file_types import _add, _new, _save

    from vba_addin_editor.services import starter_service as ss

    path = tmp_path / "Deck.pptm"
    _new(path)
    session = SessionService(session_root=tmp_path / "sessions").open(path)
    ss.add_starter_ribbon(session.draft, ss.StarterRibbonSpec("Mine", "Tools"))
    session.draft.find_current("Module1").body = "Sub Here()\nEnd Sub\n"
    session.bump()

    theirs = _new(tmp_path / "Theirs.pptm")
    _add(theirs, "AddedThere", "Sub There()\nEnd Sub\n")
    _save(theirs)
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
    with zipfile.ZipFile(tmp_path / "Theirs.pptm") as old, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            text = old.read(info.filename)
            if info.filename == "_rels/.rels":  # its own order, and an id the ribbon's entry has too
                entries = re.findall(r"<Relationship\b[^>]*/>", text.decode())
                mine = session.draft.xml_part_by_path("_rels/.rels").text
                taken = re.search(r'Id="([^"]+)"[^>]*customUI|customUI[^>]*Id="([^"]+)"', mine)
                own = taken.group(1) or taken.group(2)
                entries.append(f'<Relationship Id="{own}" Type="{rel}" Target="docProps/custom.xml"/>')
                body = "".join(reversed(entries))
                ns = "http://schemas.openxmlformats.org/package/2006/relationships"
                text = f'<?xml version="1.0"?>\n<Relationships xmlns="{ns}">{body}</Relationships>'.encode()
            elif info.filename == "[Content_Types].xml":
                text = text.replace(b"</Types>", b'<Override PartName="/docProps/custom.xml" ContentType="application/x"/></Types>')
            new.writestr(info.filename, text)
        new.writestr("docProps/custom.xml", "<Properties/>")
        new.writestr("ppt/slides/slide77.xml", "<sld/>")
    return path, session


def test_what_only_office_added_needs_no_choice(tmp_path: Path):
    path, session = _office_saved_too(tmp_path)
    external, digest, err = ConflictService().snapshot_external(path)
    assert external is not None and err is None
    service = ConflictService()
    proposal = service.compare(session, external)
    assert [i.target_id for i in proposal.items if i.requires_choice] == []
    merged = service.apply(session, proposal, external, live_external_hash=digest)
    assert merged.find_current("AddedThere") is not None and "Here" in merged.find_current("Module1").body
    assert "Mine" in merged.xml_part_by_path("customUI/customUI14.xml").text
    assert merged.xml_part_by_path("ppt/slides/slide77.xml") is not None
    rels = merged.xml_part_by_path("_rels/.rels").text
    ids = [part.split('"', 1)[0] for part in rels.split(' Id="')[1:]]
    assert "docProps/custom.xml" in rels and "customUI/customUI14.xml" in rels and len(ids) == len(set(ids))
    assert "/docProps/custom.xml" in merged.xml_part_by_path("[Content_Types].xml").text

    from helpers import make_service

    from vba_addin_editor.services.document_service import DocumentService

    assert make_service().save_addin(merged).kind == "success"
    saved = DocumentService().open(path)
    assert "Mine" in saved.xml_part_by_path("customUI/customUI14.xml").text
    assert saved.find_current("AddedThere") is not None


def test_the_same_new_name_on_both_sides_still_asks(tmp_path: Path):
    from test_file_types import _add

    path, session = _office_saved_too(tmp_path)
    _add(session.draft, "AddedThere", "Sub Mine()\nEnd Sub\n")
    session.bump()
    external, _digest, _err = ConflictService().snapshot_external(path)
    proposal = ConflictService().compare(session, external)
    assert {i.structural for i in proposal.items if i.requires_choice} == {"external_add", "name_collision"}


def test_a_part_office_removed_only_asks_when_it_was_edited_here(tmp_path: Path):
    path, session = _office_saved_too(tmp_path)
    gone = "docProps/app.xml"
    if session.draft.xml_part_by_path(gone) is None:
        gone = next(p.path for p in session.draft.xml_parts if "theme" in p.path.lower() and p.path.endswith(".xml"))
    import zipfile

    with zipfile.ZipFile(path) as old:
        parts = {i.filename: old.read(i) for i in old.infolist() if i.filename != gone}
    with zipfile.ZipFile(path, "w") as new:
        for name, data in parts.items():
            new.writestr(name, data)
    external, _digest, _err = ConflictService().snapshot_external(path)
    service = ConflictService()
    assert not [i for i in service.compare(session, external).items if i.requires_choice]
    session.draft.xml_part_by_path(gone).text += "<!-- mine -->"
    session.bump()
    assert [i.target_id for i in service.compare(session, external).items if i.requires_choice] == [gone]
