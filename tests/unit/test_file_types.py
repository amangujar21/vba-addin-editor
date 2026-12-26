"""Every kind of file the editor opens: Excel, Word and PowerPoint documents and add-ins."""

from __future__ import annotations

import re
import types
import zipfile
from pathlib import Path

import pytest
from helpers import make_service

from vba_addin_editor.adapters import pyopenvba_adapter as pa
from vba_addin_editor.domain.document import ModuleDisplayKind, ModuleDraft, new_module_id
from vba_addin_editor.domain.file_types import (
    FILE_TYPES,
    SUPPORTED_EXTENSIONS,
    file_type,
    is_document,
)
from vba_addin_editor.platform import office_live as ol
from vba_addin_editor.platform import office_word as ow
from vba_addin_editor.services import port_service as ps
from vba_addin_editor.services import removal_service as rms
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.services.document_service import DocumentService

EXTENSIONS = pytest.mark.parametrize("extension", SUPPORTED_EXTENSIONS)
PART = "customUI/customUI14.xml"


def _new(path: Path):
    ss.create_blank_file(path)
    return DocumentService().open(path)


def _add(draft, name: str, body: str, *, standard: bool = True) -> ModuleDraft:
    module = ModuleDraft(
        id=new_module_id(), origin_name=None, current_name=name, body=body,
        kind=ModuleDisplayKind.STANDARD if standard else ModuleDisplayKind.CLASS,
        pyopenvba_kind="standard" if standard else "other", is_new=True, is_deleted=False,
        destructive_ops_safe=True, can_delete=True, can_rename=True,
        project_item_kind="standard" if standard else "class",
    )
    draft.modules.append(module)
    return module


def _save(draft) -> None:
    result = make_service().save_addin(draft)
    assert result.kind == "success", result


def _set_part(path: Path, member: str, change) -> None:
    with zipfile.ZipFile(path) as old:
        parts = {i.filename: old.read(i) for i in old.infolist()}
    parts[member] = change(parts.get(member, b""))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        for name, data in parts.items():
            new.writestr(name, data)


def _without_project(path: Path) -> None:
    """As Office saves a macro-enabled file that never had a macro."""
    ss.create_blank_file(path)
    with zipfile.ZipFile(path) as old:
        parts = {i.filename: old.read(i) for i in old.infolist() if "vbaProject" not in i.filename}
    for name, data in parts.items():
        if name.endswith((".rels", "[Content_Types].xml")):
            data = re.sub(rb'<Relationship [^>]*vbaProject"[^>]*/>', b"", data)
            parts[name] = re.sub(rb'<(?:Default|Override)\b[^>]*vbaProject"/>', b"", data)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        for name, data in parts.items():
            new.writestr(name, data)


@EXTENSIONS
def test_new_file_is_of_its_kind_and_takes_macros_and_a_ribbon(tmp_path: Path, extension: str):
    path = tmp_path / f"New{extension}"
    draft = _new(path)
    kind = file_type(extension)
    assert kind is not None and draft.baseline.host_kind == kind.host
    with zipfile.ZipFile(path) as package:
        types_xml = package.read("[Content_Types].xml").decode()
        assert rs.override_content_type(types_xml, "/" + kind.main_part) == kind.main_type
        others = {n: package.read(n) for n in package.namelist()}

    module = draft.find_current("Module1")
    module.body = "Public Sub Hello(control As IRibbonControl)\nEnd Sub\n"
    _add(draft, "Second", "Public Function Two() As Long\n    Two = 2\nEnd Function\n")
    _add(draft, "clsThing", "Public Value As Long\n", standard=False)
    ss.add_starter_ribbon(draft, ss.StarterRibbonSpec("My Tab", "Tools"))
    _save(draft)

    again = DocumentService().open(path)
    assert "Sub Hello" in again.find_current("Module1").body
    assert again.find_current("Second") is not None and again.find_current("clsThing").project_item_kind == "class"
    assert "My Tab" in again.xml_part_by_path(PART).text
    with zipfile.ZipFile(path) as package:  # the document itself is untouched, byte for byte
        for name, data in others.items():
            if name not in (kind.vba_entry, "_rels/.rels", "[Content_Types].xml"):
                assert package.read(name) == data, name

    # Rename and delete, and only the add-in's own document module stays locked.
    again.find_current("Second").current_name = "Renamed"
    again.find_current("clsThing").is_deleted = True
    _save(again)
    names = {m.current_name: m for m in DocumentService().open(path).modules}
    assert "Renamed" in names and "clsThing" not in names and "Second" not in names
    for name in ("ThisWorkbook", "ThisDocument"):
        if name in names:
            assert not names[name].can_delete and not names[name].can_rename


@EXTENSIONS
def test_document_module_code_can_be_edited(tmp_path: Path, extension: str):
    path = tmp_path / f"New{extension}"
    draft = _new(path)
    module = next((m for m in draft.modules if m.project_item_kind == "document"), None)
    if module is None:
        assert file_type(extension).host == "powerpoint"  # it has none
        return
    header = module.hidden_header
    module.body = "Option Explicit\nPrivate Sub X()\nEnd Sub\n"
    _save(draft)
    saved = DocumentService().open(path).find_current(module.current_name)
    assert "Sub X" in saved.body and saved.hidden_header == header and saved.project_item_kind == "document"


@EXTENSIONS
def test_a_file_without_macros_is_given_a_project(tmp_path: Path, extension: str):
    path = tmp_path / f"Plain{extension}"
    _without_project(path)
    original = path.read_bytes()
    with pytest.raises(pa.NoProjectError):
        DocumentService().open(path)
    assert path.read_bytes() == original

    result = make_service().add_project(path)
    assert result.kind == "success", result
    data, _fingerprint = result.details["written"]
    assert path.read_bytes() == data and result.backup_path.read_bytes() == original
    draft = DocumentService().open(path)
    draft.find_current("Module1").body = "Public Sub First()\nEnd Sub\n"
    _save(draft)
    assert "Sub First" in DocumentService().open(path).find_current("Module1").body


def test_a_file_without_macros_stays_as_it_is_while_office_has_it(tmp_path: Path):
    path = tmp_path / "Plain.docm"
    _without_project(path)
    original = path.read_bytes()
    result = make_service(process_probe=lambda p: True).add_project(path)
    assert result.kind == "blocked" and "Close Word" in result.message
    assert path.read_bytes() == original and [p.name for p in tmp_path.iterdir()] == ["Plain.docm"]


def test_documents_are_told_from_add_ins():
    assert [t.extension for t in FILE_TYPES if is_document(Path("a" + t.extension))] == [".xlsm", ".pptm", ".docm"]
    assert file_type(Path("A.DOTM")).name == "Word add-in" and file_type("x.xlsx") is None


# -- what Office holds unsaved ---------------------------------------------------


def test_any_unsaved_change_counts_in_a_document():
    """A typed cell or a new slide leaves the VBA project's own flag alone (seen in Excel and PowerPoint)."""
    book = types.SimpleNamespace(Saved=False, VBProject=types.SimpleNamespace(Saved=True))
    assert ol._holds_unsaved(book, document=True) is True
    assert ol._holds_unsaved(book) is False  # an add-in: only its code matters
    book.Saved = True
    assert ol._holds_unsaved(book, document=True) is False


def test_a_file_open_from_the_cloud_is_recognised():
    path = Path(r"C:\Users\me\OneDrive\My Book.xlsm")
    assert ol._is_cloud_copy("https://d.docs.live.net/1234/My%20Book.xlsm", path)
    assert not ol._is_cloud_copy("https://d.docs.live.net/1234/Other.xlsm", path)
    assert not ol._is_cloud_copy(str(path), path)


# -- Word ------------------------------------------------------------------------


def test_word_auto_macros_are_found_by_module():
    autos = ow.AutoMacros.of([
        ("ThisDocument", "Private Sub Document_Open()\nEnd Sub\n", False),
        ("Start", "Sub AutoOpen()\nEnd Sub\nPublic Sub AutoExec()\nEnd Sub\nPrivate Sub AutoExit()\nEnd Sub\n", True),
        ("AutoClose", "Sub Main()\nEnd Sub\n", True),
    ])
    assert autos.named("autoexec") == "Start.autoexec"
    assert autos.named("autoopen") is None  # Document_Open runs, and Word runs that itself
    assert autos.named("autoclose") == "AutoClose.Main"
    assert autos.named("autoexit") is None  # Private: it cannot be run by name


class _Doc:
    def __init__(self, word, path: str, template: str = "", *, saved: bool = True) -> None:
        self.word, self.FullName, self.Saved = word, path, saved
        self._template = template or r"C:\Normal.dotm"
        selection = types.SimpleNamespace(Start=4, End=9, Range=None)
        selection.SetRange = lambda a, b: word.log.append(f"select {a}-{b}")
        self.ActiveWindow = types.SimpleNamespace(Visible=True, Selection=selection, ScrollIntoView=lambda r: None)
        self.ReadOnly = False

    @property
    def AttachedTemplate(self):
        return types.SimpleNamespace(FullName=self._template)

    @AttachedTemplate.setter
    def AttachedTemplate(self, value):
        self.word.log.append(f"template {Path(value).name or 'Normal'}")
        self._template, self.Saved = value or r"C:\Normal.dotm", False

    def Activate(self):
        self.word.front = self

    def Close(self, how):
        assert how == 0
        self.word.log.append("close")
        self.word.docs.remove(self)


class _Docs(list):
    Count = property(len)


class _Word:
    """Enough of Word to follow what is let go of and given back."""

    def __init__(self) -> None:
        self.log: list[str] = []
        self.docs = _Docs()
        self.front = None
        self.AddIns: list = []
        self.Templates: list = []
        self.COMAddIns: list = []

    Documents = property(lambda self: _Documents(self))
    ActiveDocument = property(lambda self: self.front)

    def Run(self, target):
        self.log.append(f"run {target}")


class _Documents:
    def __init__(self, word) -> None:
        self.word = word
        self.Count = len(word.docs)

    def __iter__(self):
        return iter(list(self.word.docs))

    def Open(self, path, **how):
        self.word.log.append(f"open {Path(path).name}")
        doc = _Doc(self.word, path)
        doc.Saved = False
        self.word.docs.append(doc)
        return doc


START = ow.AutoMacros((("autoopen", "M.AutoOpen"), ("autoclose", "M.AutoClose"), ("autoexec", "M.AutoExec")))


def test_word_document_is_closed_and_opened_where_the_user_was(tmp_path: Path):
    word, path = _Word(), tmp_path / "Letter.docm"
    word.docs.append(_Doc(word, str(path)))
    word.front = word.docs[0]
    hold = ow.hold_of(word, path)
    assert hold is not None and not hold.unsaved()
    hold.let_go(START)
    assert word.docs == [] and word.log == ["run M.AutoClose", "close"]
    word.log.clear()
    hold.take_back(START)
    assert word.log == ["open Letter.docm", "run M.AutoOpen", "select 4-9"]
    assert word.docs[0].Saved is True


def test_word_add_in_is_unticked_and_its_documents_keep_it(tmp_path: Path, monkeypatch):
    word, path = _Word(), tmp_path / "Tools.dotm"
    addin = types.SimpleNamespace(Path=str(tmp_path), Name=path.name, Installed=True)
    word.AddIns.append(addin)
    word.Templates += [types.SimpleNamespace(FullName=str(path), Saved=True)]
    based = _Doc(word, str(tmp_path / "Report.docx"), str(path), saved=False)
    word.docs.append(based)
    word.front = based
    monkeypatch.setattr(pa, "has_macro", lambda *_a: False)
    hold = ow.hold_of(word, path)
    assert hold is not None and not hold.unsaved()  # the report's own unsaved text is not touched
    hold.let_go(START)
    assert addin.Installed is False and based.AttachedTemplate.FullName == r"C:\Normal.dotm"
    hold.take_back(START)
    assert addin.Installed is True and based.AttachedTemplate.FullName == str(path)
    assert based.Saved is False and based in word.docs  # still open, still unsaved
    assert word.log == ["template Normal", "run M.AutoExec", "template Tools.dotm"] and hold.notes == []


def test_word_add_in_macro_is_not_run_when_another_template_could_answer(tmp_path: Path):
    word, path = _Word(), tmp_path / "Tools.dotm"
    other = _new(tmp_path / "Other.dotm")
    _add(other, "M", "Sub AutoExec()\nEnd Sub\n")
    _save(other)
    word.AddIns.append(types.SimpleNamespace(Path=str(tmp_path), Name=path.name, Installed=True))
    word.Templates += [types.SimpleNamespace(FullName=str(p), Saved=True) for p in (path, tmp_path / "Other.dotm")]
    hold = ow.hold_of(word, path)
    hold.let_go(ow.AutoMacros())
    hold.take_back(START)
    assert word.log == [] and "Other.dotm has a macro of the same name" in hold.notes[0]


class _Busy:
    """An object of Word's that refuses every call once, the two ways pywin32 reports that."""

    def __init__(self, item, refused: set) -> None:
        self.__dict__.update(item=item, refused=refused)

    def _refuse(self, name: str) -> None:
        import pywintypes

        key = (id(self.item), name)
        if key not in self.refused:
            self.refused.add(key)
            if len(self.refused) % 2:
                raise AttributeError(f"Word.Application.{name}")
            raise pywintypes.com_error(-2147418111, "Call was rejected by callee.", None, None)

    def __getattr__(self, name):
        self._refuse(name)
        found = getattr(self.item, name)
        return _Busy(found, self.refused) if isinstance(found, (_Doc, _Documents)) else found

    def __setattr__(self, name, value):
        self._refuse("set " + name)
        setattr(self.item, name, value)

    def __iter__(self):
        return (_Busy(i, self.refused) for i in self.item)


def test_a_busy_word_is_asked_again_and_nothing_is_done_twice(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(ol.time, "sleep", lambda _s: None)
    word, path = _Word(), tmp_path / "Letter.docm"
    letter, other = _Doc(word, str(path)), _Doc(word, str(tmp_path / "Other.docx"))
    word.docs += [letter, other]
    word.front = other
    refused: set = set()
    app = _Busy(word, refused)

    def patiently(work):
        return ol._retry(work, what="try", label="Word")

    hold = patiently(lambda: ow.hold_of(app, path))
    patiently(lambda: hold.let_go(START))
    assert word.log == ["run M.AutoClose", "close"] and word.docs == [other]
    word.log.clear()
    word.front = other  # as Word does when the document in front is closed
    patiently(lambda: hold.take_back(START))
    assert word.log[:2] == ["open Letter.docm", "run M.AutoOpen"] and set(word.log[2:]) == {"select 4-9"}
    assert word.docs[-1].Saved is True and len(word.docs) == 2 and len(refused) > 12
    assert getattr(word.front, "item", word.front) is other  # the user was in the other one
    assert hold.notes == []


def test_documents_office_tab_puts_at_risk_are_named(tmp_path: Path):
    word, path = _Word(), tmp_path / "Letter.docm"
    letter, other = _Doc(word, str(path), saved=False), _Doc(word, str(tmp_path / "Other.docx"), saved=False)
    letter.Name, other.Name = "Letter.docm", "Other.docx"
    word.docs += [letter, other]
    hold = ow.hold_of(word, path)
    assert hold.at_risk() == ()
    word.COMAddIns.append(types.SimpleNamespace(ProgId="PDFMaker.OfficeAddin", Connect=True))
    helper = types.SimpleNamespace(ProgId="TabsforOfficeHelper.Helper", Connect=True)
    word.COMAddIns.append(helper)
    assert hold.at_risk() == ("Other.docx",)
    helper.Connect = False
    assert hold.at_risk() == ()
    helper.Connect, other.Saved = True, True
    assert hold.at_risk() == ()

    class Mute:
        ProgId = "TabsforOfficeHelper.Helper"

        @property
        def Connect(self):
            import pywintypes

            raise pywintypes.com_error(-2147352567, "Exception occurred.", None, None)

    word.COMAddIns[:], other.Saved = [Mute()], False
    assert hold.at_risk() == ()  # Word started without add-ins


def test_a_name_that_is_wrong_here_is_no_busy_office():
    assert not ol.is_busy(AttributeError("'NoneType' object has no attribute 'Name'"))


# -- exports and removals ------------------------------------------------------------


def test_startup_code_goes_from_one_word_file_to_another(tmp_path: Path):
    source, target = _new(tmp_path / "Source.docm"), _new(tmp_path / "Target.dotm")
    source.find_current("ThisDocument").body = (
        "Private Sub Document_Open()\n    Me.Saved = True\n    Bookmarks.ShowHidden = True\n    Greet\nEnd Sub\n"
    )
    source.find_current("Module1").body = "Public Sub Greet()\nEnd Sub\nPublic Sub AutoExec()\n    Greet\nEnd Sub\n"
    _save(source)
    target.find_current("Module1").body = "Public Sub AutoExec()\nEnd Sub\n"
    items, _notes = ps.everything(source, target)
    plan = ps.plan_export(source, target, items, suffix="_Target")
    ps.apply_port(target, plan)
    assert "SourceDoc.Document_Open" in target.find_current("ThisDocument").body
    copy = target.find_current("SourceDocument")
    assert "Public Sub Document_Open" in copy.body
    assert "ThisDocument.Saved = True" in copy.body and "ThisDocument.Bookmarks.ShowHidden" in copy.body
    assert "AutoExec_Target" in target.find_current("Module1").body  # its own one runs the copy
    _save(target)

    again = DocumentService().open(tmp_path / "Target.dotm")
    before = {m.current_name: m.body for m in again.modules}
    plan = ps.plan_export(source, again, ps.everything(source, again)[0], suffix="_Target")
    ps.apply_port(again, plan)
    assert {m.current_name: m.body for m in again.modules} == before and not again.is_dirty()


def test_startup_code_for_another_program_is_said_not_to_run(tmp_path: Path):
    source, target = _new(tmp_path / "Source.xlsm"), _new(tmp_path / "Target.dotm")
    source.find_current("Module1").body = "Public Sub Auto_Open()\nEnd Sub\n"
    _save(source)
    plan = ps.plan_export(source, target, [ps.ExportItem.of_startup()], suffix="_Target")
    assert any("Word does not run Auto_Open by itself" in w for w in plan.warnings), plan.warnings


@pytest.mark.parametrize(
    ("extension", "member", "xml", "said"),
    [
        (".xlsm", "xl/drawings/drawing1.xml", '<d><s macro="[0]!Shared"/></d>', "button or shape"),
        (".xlsm", "xl/drawings/vmlDrawing1.vml", "<x:FmlaMacro>[0]!Module1.Shared</x:FmlaMacro>", "a button"),
        (".pptm", "ppt/slides/slide9.xml", '<p><a action="ppaction://macro?name=Shared"/></p>', "slide9"),
        (".docm", "word/header1.xml",
         "<w:p><w:instrText>MACROBUT</w:instrText><w:instrText>TON Shared Go</w:instrText></w:p>", "MACROBUTTON"),
        (".dotm", "word/customizations.xml", '<k macroName="PROJECT.MODULE1.SHARED"/>', "keyboard"),
    ],
)
def test_macros_the_document_itself_runs_count_as_used(tmp_path: Path, extension, member, xml, said):
    path = tmp_path / f"File{extension}"
    draft = _new(path)
    draft.find_current("Module1").body = "Public Sub Go(control As IRibbonControl)\n    Shared\nEnd Sub\nPublic Sub Shared()\nEnd Sub\n"
    ss.add_starter_ribbon(draft, ss.StarterRibbonSpec("T", "G"))
    part = draft.xml_part_by_path(PART)
    part.text = part.text.replace("        </group>", '<button id="b" label="B" onAction="Go"/></group>')
    _save(draft)
    _set_part(path, member, lambda _old: xml.encode())
    draft = DocumentService().open(path)
    text = draft.xml_part_by_path(PART).text
    start = next(e.start for e in rs.element_tree(text) if e.attr("id") == "b")
    plan = rms.plan_removal(draft, PART, [start])
    candidate = next(c for c in plan.candidates if c.name == "Module1")
    assert candidate.shared and any(said in use.who for use in candidate.users), candidate.users
    assert "module1" not in plan.default_ticks()
