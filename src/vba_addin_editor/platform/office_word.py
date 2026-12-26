"""Word's side of live reload (``platform.office_live``): what holds a file, and letting go of it.

Word can hold one file in three ways, all at once if it comes to that:

- open as a document (a .docm, or a .dotm opened to be edited);
- loaded as an add-in (a .dotm ticked under Templates and Add-ins, or in the
  Startup folder). Unticking it (``AddIn.Installed = False``) frees the file, and
  the entry stays in the user's list, so ticking it again leaves the list as it was;
- as the template documents are based on. They are given Normal for a moment.

Each registers the file's path in the Running Object Table, as Excel does.

Word runs ``Document_Open`` and ``Document_Close`` for another program too, but
never the ``Auto...`` macros, and its ``RunAutoMacro`` does nothing for them
either. So the swap runs them by name (``AutoMacros``). ``Application.Run`` looks
in the active document first, then through the loaded templates in turn, and
takes no template's name: an add-in's macro is only run when no other loaded
template could answer instead of it.
"""

from __future__ import annotations

import contextlib
import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

# Which Auto macro runs when; in a document that also has the event, only the event does.
_WHEN = {"autoopen": "document_open", "autoclose": "document_close", "autoexec": "", "autoexit": ""}
_OFFICE_TAB = ("officetab", "tabsforoffice")  # how its add-ins' ProgIds start
AUTO_MACROS = frozenset(_WHEN) | {"autonew"}


@dataclass(frozen=True)
class AutoMacros:
    """What a file runs by itself, as (macro, "Module.Macro") pairs; ``events``: its Document_ events."""

    macros: tuple[tuple[str, str], ...] = ()
    events: frozenset[str] = frozenset()

    @classmethod
    def of(cls, modules: list[tuple[str, str, bool]]) -> AutoMacros:
        """``modules``: (name, code, is it a standard module)."""
        macros: list[tuple[str, str]] = []
        events: set[str] = set()
        for name, body, standard in modules:
            subs = [m.casefold() for m in re.findall(r"(?im)^[ \t]*(?:(?:public|private)[ \t]+)?(?:static[ \t]+)?sub[ \t]+(\w+)", body)]
            hidden = {m.casefold() for m in re.findall(r"(?im)^[ \t]*private[ \t]+(?:static[ \t]+)?sub[ \t]+(\w+)", body)}
            if not standard:
                events |= {s for s in subs if s.startswith("document_")}
                continue
            macros += [(s, f"{name}.{s}") for s in subs if s in _WHEN and s not in hidden]
            if name.casefold() in _WHEN and "main" in subs:  # Word's older way: a module named AutoExec
                macros.append((name.casefold(), f"{name}.Main"))
        return cls(tuple(macros), frozenset(events))

    def named(self, macro: str) -> str | None:
        """What to run for ``macro``, or None."""
        if _WHEN[macro] in self.events:
            return None
        return next((target for name, target in self.macros if name == macro), None)


@dataclass
class _Open:
    """A document that was closed, and how to give it back."""

    visible: bool
    read_only: bool
    start: int = 0
    end: int = 0
    front: bool = True


@dataclass
class WordHold:
    """Everything through which one Word holds ``path``."""

    path: Path
    app: Any
    addin: Any = None
    template: Any = None
    documents: list[Any] = field(default_factory=list)
    based_on_it: list[Any] = field(default_factory=list)
    closed: list[_Open] = field(default_factory=list)
    detached: list[Any] = field(default_factory=list)
    unticked: bool = False
    closing: _Open | None = None
    was_saved: bool | None = None  # of the document being given another template
    reopened: list[tuple[Any, _Open, Any]] = field(default_factory=list)
    done: set[str] = field(default_factory=set)
    notes: list[str] = field(default_factory=list)

    def unsaved(self) -> bool:
        if any(not bool(d.Saved) for d in self.documents):
            return True
        return self.addin is not None and self.template is not None and not bool(self.template.Saved)

    def at_risk(self) -> tuple[str, ...]:
        """Other documents with unsaved work, when closing this one may bring Word down.

        The Office Tab add-in crashes Word now and then when another program closes
        a document and opens it again (without the add-in Word never did).
        """
        running = False
        with _unless_busy():  # started without add-ins, Word lists them but answers nothing about them
            running = any(
                str(a.ProgId).casefold().startswith(_OFFICE_TAB) and bool(a.Connect) for a in self.app.COMAddIns
            )
        if not self.documents or not running:
            return ()
        return tuple(
            str(d.Name) for d in self.app.Documents if not bool(d.Saved) and not _same(d.FullName, self.path)
        )

    def save(self) -> None:
        for item in self.documents or [self.template]:
            if not bool(item.Saved):
                item.Save()

    # -- closing -----------------------------------------------------------

    # Word may be busy at any call, and then both are run again (``_retry``): each
    # step is struck off once it is done, so that none is left out or done twice.

    def _once(self, step: str, work: Callable[[], None]) -> None:
        if step not in self.done:
            work()
            self.done.add(step)

    def let_go(self, autos: AutoMacros) -> None:
        """Free the file. What was let go of is noted as it goes, for ``take_back``."""
        while self.documents:
            doc = self.documents[0]
            if self.closing is None:
                window = doc.ActiveWindow
                kept = _Open(bool(window.Visible), bool(doc.ReadOnly))
                with _unless_busy():  # only where the cursor goes back to
                    kept.start, kept.end = int(window.Selection.Start), int(window.Selection.End)
                    kept.front = _name_of_active(self.app) == str(doc.FullName).casefold()
                self.closing = kept  # as it was before Activate
            if "autoclose" not in self.done:
                doc.Activate()
            self._once("autoclose", lambda: self._run(autos.named("autoclose"), "AutoClose", in_document=True))
            doc.Close(0)  # wdDoNotSaveChanges: the caller asked about those
            self.closed.append(self.closing)
            self.documents.pop(0)
            self.closing = None
            self.done.discard("autoclose")
        while self.based_on_it:
            doc = self.based_on_it[0]
            if self.was_saved is None:
                self.was_saved = bool(doc.Saved)
            doc.AttachedTemplate = ""
            doc.Saved = self.was_saved
            self.detached.append((doc, self.was_saved))
            self.based_on_it.pop(0)
            self.was_saved = None
        if self.addin is not None and not self.unticked:
            self._once("autoexit", lambda: self._run(autos.named("autoexit"), "AutoExit", in_document=False))
            self.addin.Installed = False
            self.unticked = True

    # -- opening again -----------------------------------------------------

    def take_back(self, autos: AutoMacros) -> None:
        app = self.app
        if self.unticked:
            addin = find_addin(app, self.path, loaded=False)
            if addin is None:
                addin = app.AddIns.Add(str(self.path), True)
            addin.Installed = True
            self._once("autoexec", lambda: self._run(autos.named("autoexec"), "AutoExec", in_document=False))
            self.unticked = False
        while self.detached:
            doc, was_saved = self.detached[0]
            doc.AttachedTemplate = str(self.path)
            doc.Saved = was_saved
            self.detached.pop(0)
        while self.closed:
            kept = self.closed[0]
            front = app.ActiveDocument if not kept.front and int(app.Documents.Count) else None
            doc = app.Documents.Open(
                str(self.path), ConfirmConversions=False, ReadOnly=kept.read_only,
                AddToRecentFiles=False, Visible=kept.visible,
            )
            self.reopened.append((doc, kept, front))
            self.closed.pop(0)
        while self.reopened:
            doc, kept, front = self.reopened[0]
            if "autoopen" not in self.done:
                doc.Activate()
            self._once("autoopen", lambda: self._run(autos.named("autoopen"), "AutoOpen", in_document=True))
            with _unless_busy():  # the document is open; it just starts at the top
                window = doc.ActiveWindow
                window.Selection.SetRange(kept.start, kept.end)
                window.ScrollIntoView(window.Selection.Range)
            doc.Saved = True  # opening it recompiled its macros
            if front is not None:
                front.Activate()
            self.reopened.pop(0)
            self.done.discard("autoopen")

    def _run(self, target: str | None, macro: str, *, in_document: bool) -> None:
        if target is None:
            return
        if not in_document:
            other = _also_answers(self.app, self.path, target)
            if other:
                self.notes.append(
                    f"{macro} did not run: {other} has a macro of the same name, {target}, and Word cannot "
                    f"tell them apart. Restart Word if {self.path.name} needs it."
                )
                return
        try:
            self.app.Run(target)
        except Exception as exc:
            if _is_busy(exc):  # it did not start
                raise
            self.notes.append(f"{macro} of {self.path.name} stopped with an error: {_text(exc)}")


@contextlib.contextmanager
def _unless_busy() -> Iterator[None]:
    """For what is nice to have: an error is let go, but not a Word that only asks for patience."""
    try:
        yield
    except Exception as exc:
        if _is_busy(exc):
            raise


def _is_busy(exc: BaseException) -> bool:
    from vba_addin_editor.platform.office_live import is_busy

    return is_busy(exc)


def _text(exc: BaseException) -> str:
    from vba_addin_editor.platform.office_live import _describe

    return _describe(exc)


def _name_of_active(app: Any) -> str:
    return str(app.ActiveDocument.FullName).casefold() if int(app.Documents.Count) else ""


def _same(a: Any, b: Path) -> bool:
    from vba_addin_editor.platform.office_live import _same as same

    return same(str(a), b)


def find_addin(app: Any, path: Path, *, loaded: bool = True) -> Any | None:
    """Word's list entry for ``path``; with ``loaded`` only when it is ticked."""
    for addin in app.AddIns:
        if _same(Path(str(addin.Path)) / str(addin.Name), path):
            return addin if bool(addin.Installed) or not loaded else None
    return None


def hold_of(app: Any, path: Path) -> WordHold | None:
    """How this Word holds ``path``; None when it does not."""
    hold = WordHold(path, app, addin=find_addin(app, path))
    if hold.addin is not None:
        hold.template = next((t for t in app.Templates if _same(t.FullName, path)), None)
    for doc in app.Documents:
        if _same(doc.FullName, path):
            hold.documents.append(doc)
            continue
        try:
            template = doc.AttachedTemplate.FullName
        except Exception:  # noqa: BLE001, S112 - its template is missing
            continue
        if _same(template, path):
            hold.based_on_it.append(doc)
    return hold if hold.addin is not None or hold.documents or hold.based_on_it else None


def _also_answers(app: Any, path: Path, target: str) -> str:
    """The name of another loaded template, or the active document, that has ``target`` too."""
    from vba_addin_editor.adapters.pyopenvba_adapter import has_macro

    module, _dot, macro = target.partition(".")
    others = [Path(str(t.FullName)) for t in app.Templates if not _same(t.FullName, path)]
    if int(app.Documents.Count):
        others.append(Path(str(app.ActiveDocument.FullName)))
    for other in others:
        if other.suffix.lower() in (".docm", ".dotm", ".dot", ".doc") and has_macro(other, module, macro):
            return other.name
    return ""
