"""Delete ribbon controls together with the code behind them.

``plan_removal(draft, part_path, starts)`` works out, for the chosen controls
(and everything inside them), which modules, class modules and UserForms their
callbacks reach, directly or through a chain of calls, and which worksheets that
code names. It never edits anything. Whole modules are the unit: a module the
macro reaches is offered for deletion whole, with the procedures in it the
macro does not use listed, so nothing goes unseen.

What else keeps using a module decides whether it starts ticked:

* every other ribbon callback (other controls, the ribbon's onLoad/loadImage),
  code that runs by itself (Auto_Open & co., ThisWorkbook and sheet modules,
  i.e. events), and functions used in worksheet formulas or defined names. These
  are followed through their own chain of calls, so a module the macro shares
  with another button, three calls away, is found;
* code that stays (in a module that is not deleted) and refers to the module:
  it would stop compiling. This depends on what is ticked, so it is asked for
  each time with ``RemovalPlan.kept_references(ticked)``.

The macro's own reach follows only references the code makes for sure: names
it uses (a type after As or New even where a local shares its name), macro names
in strings it hands, whole, as the macro to Application.Run, OnTime, OnKey,
OnAction and the like (``'Book.xlam'!Macro`` too, but only there: passed as a
value it is data), forms named in UserForms.Add, and callbacks in ribbon XML it
builds. String literals joined with & count as one string. What *else* uses a
module also counts any string that only looks like a procedure name, the end of
a macro name built when the code runs ("'!Mod.Proc"), and every UserForm when
UserForms.Add's argument is only known then, so the warning errs on the side of
caution.

A module that stays because something else uses it (typically the module of
ribbon callbacks, which also holds the ribbon's onLoad) still holds the deleted
controls' callbacks. The procedures in it that only the deleted controls reach
are offered too (``Candidate.orphans``, keys ``p:<Module.Proc>``), ticked by
default, so the macro's own modules they call can go without leaving code that
refers to them.

Worksheets are listed, never deleted. Document modules (ThisWorkbook, sheets)
are never offered. ``apply_removal`` does the edit on the draft; the window runs
it inside ``_batch_edit``, so one Ctrl+Z brings everything back.
"""

from __future__ import annotations

import bisect
import re
from collections import deque
from dataclasses import dataclass, field
from pathlib import Path

from vba_addin_editor.domain.capabilities import RESTRICTION_MESSAGES
from vba_addin_editor.domain.document import DocumentDraft, ModuleDraft
from vba_addin_editor.services import icon_service
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc
from vba_addin_editor.services.port_service import (
    _AUTO_MACROS,
    _MACRO_STRING_RE,
    _XML_CALLBACK_RE,
    _classify,
    _ends_procedure,
    _is_op,
    _Item,
    _model,
    _Module,
    _Project,
    _Ref,
    _segments,
    _Tok,
    _word,
)

# A node of the reference graph: (module key, item index). The index is None for a
# class module or UserForm, which is always taken whole.
Node = tuple[str, "int | None"]

KIND_LABELS = {"standard": "module", "class": "class module", "form": "UserForm"}


class RemovalError(ValueError):
    """The chosen controls cannot be deleted with their code."""


@dataclass(frozen=True)
class Use:
    """Something outside the deletion that reaches a module."""

    kind: str  # ribbon | startup | formula
    who: str  # "Tools › Reports › Other (onAction=Unrelated)", "Auto_Open", ...
    chain: tuple[str, ...]  # Module.Proc steps from it into the module, the last one inside

    def describe(self) -> str:
        if len(self.chain) <= 1:
            return self.who + (f" → {self.chain[0]}" if self.chain else "")
        return f"{self.who} → " + " → ".join(self.chain)


@dataclass(frozen=True)
class Orphan:
    """A procedure in a module that stays, which only the deleted controls reach.

    Property Get/Let/Set of one name are one orphan (``indexes`` holds each). A
    procedure inside a ``#If`` block goes with the whole block: the block's other
    procedures are in ``together``, and such an orphan is never ticked by default.
    """

    module_key: str
    module_id: str
    indexes: tuple[int, ...]  # item indexes in the module's code as planned
    name: str  # the procedure
    label: str  # Module.Proc
    together: tuple[str, ...] = ()  # other procedures of its #If block, cut with it
    uncertain: str = ""  # why it may not be the macro's at all (an ambiguous callback)

    @property
    def key(self) -> str:
        return proc_key(self.label)

    @property
    def display(self) -> str:
        if not self.together:
            return self.label
        return f"{self.label} (with {', '.join(self.together)}: same #If block)"


def proc_key(label: str) -> str:
    """The tick key of procedure ``Module.Proc``."""
    return "p:" + label.casefold()


@dataclass
class Candidate:
    """A module, class module or UserForm the chosen controls' code reaches."""

    name: str
    module_id: str
    kind: str  # standard | class | form
    deletable: bool
    blocked: str  # why it cannot be deleted ("" when it can)
    reached: tuple[str, ...]  # how the macro gets there: Module.Proc steps
    used: tuple[str, ...]  # what of it the macro uses (procedures; empty for a whole class/form)
    unrelated: tuple[str, ...]  # procedures in it the macro does not use (standard modules)
    users: list[Use] = field(default_factory=list)
    # When the module itself stays (used elsewhere, or locked): its procedures only the
    # deleted controls reach, which can go on their own.
    orphans: tuple[Orphan, ...] = ()
    # Set when only an ambiguous callback reaches it: several procedures answer to the
    # callback's name, so this may not be what the control runs.
    uncertain: str = ""

    @property
    def key(self) -> str:
        return self.name.casefold()

    @property
    def kind_label(self) -> str:
        return KIND_LABELS.get(self.kind, "module")

    @property
    def shared(self) -> bool:
        return bool(self.users)


@dataclass
class SheetUse:
    """A worksheet the macro's code names; listed only, never deleted."""

    name: str
    users: list[Use] = field(default_factory=list)


@dataclass(frozen=True)
class DoomedControl:
    start: int
    end: int
    display: str  # Tab › Group › Control
    element: str  # local name
    inside: int  # controls inside it that go with it


@dataclass
class RemovalPlan:
    draft: DocumentDraft
    part_path: str
    controls: list[DoomedControl]
    callbacks: list[str]  # "onAction=RunReport", as written, in order
    candidates: list[Candidate]
    sheets: list[SheetUse]
    notes: list[str]
    images: list[str]  # rIds the deleted controls show
    # Module key -> (referring module key, Module.Proc label) of code anywhere that
    # refers to it directly (calls, types, constants, macro strings it runs).
    referrers: dict[str, list[tuple[str, str]]] = field(default_factory=dict)
    # The draft's code and XML when planned: apply_removal refuses a plan made on other text.
    state: tuple = ()

    def candidate(self, key: str) -> Candidate | None:
        return next((c for c in self.candidates if c.key == key.casefold()), None)

    def orphans(self) -> list[Orphan]:
        return [o for c in self.candidates for o in c.orphans]

    def kept_references(self, ticked: set[str] | frozenset[str]) -> dict[str, list[str]]:
        """For each ticked module or procedure: code that stays and still refers to it,
        so would stop compiling."""
        chosen = {k.casefold() for k in ticked}

        def stays(owner: str, label: str) -> bool:
            return owner not in chosen and proc_key(label) not in chosen

        found: dict[str, list[str]] = {}
        for key in chosen:
            if key.startswith("p:") and key[2:].split(".", 1)[0] in chosen:
                continue  # its whole module goes
            labels = [label for owner, label in self.referrers.get(key, []) if stays(owner, label)]
            if labels:
                found[key] = list(dict.fromkeys(labels))
        return found

    def default_ticks(self) -> set[str]:
        """What starts ticked: every deletable module nothing else uses, the procedures
        only the deleted controls use in modules that stay, and of those only what no
        code staying behind refers to."""
        ticked = {c.key for c in self.candidates if c.deletable and not c.shared and not c.uncertain}
        ticked |= {
            o.key
            for c in self.candidates
            if c.key not in ticked
            for o in c.orphans
            if not o.together and not o.uncertain
        }
        while True:
            kept = self.kept_references(ticked)
            if not kept:
                return ticked
            ticked -= set(kept)

    def warnings(self, ticked: set[str] | frozenset[str]) -> dict[str, list[str]]:
        """Module key -> what deleting it (with the others ticked) would break."""
        chosen = {k.casefold() for k in ticked}
        kept = self.kept_references(chosen)
        out: dict[str, list[str]] = {}
        for c in self.candidates:
            keys = [(c.key, c.users)] + [(o.key, []) for o in c.orphans]
            for key, users in keys:
                if key not in chosen:
                    continue
                lines = [f"used by {use.describe()}" for use in users]
                lines += [f"still referred to by {label}, which stays" for label in kept.get(key, [])]
                if lines:
                    out[key] = lines
        return out

    def doubts(self, ticked: set[str] | frozenset[str]) -> dict[str, list[str]]:
        """Key -> why a ticked module or procedure may not be the controls' code to delete:
        an ambiguous callback reaches it, or a #If block takes other procedures with it."""
        chosen = {k.casefold() for k in ticked}
        out: dict[str, list[str]] = {}
        for c in self.candidates:
            if c.key in chosen and c.uncertain:
                out[c.key] = [c.uncertain]
            for o in c.orphans:
                if o.key not in chosen or c.key in chosen:
                    continue
                lines = [o.uncertain] if o.uncertain else []
                if o.together:
                    lines.append(f"{', '.join(o.together)} in the same #If block goes with it")
                if lines:
                    out[o.key] = lines
        return out

    def why_kept(self, candidate: Candidate, ticked: set[str] | frozenset[str]) -> str:
        """Why ``candidate`` is not deleted with ``ticked`` (for the dialog)."""
        if candidate.blocked:
            return candidate.blocked
        if candidate.shared:
            return "used elsewhere"
        if candidate.uncertain:
            return "only an ambiguous callback reaches it"
        chosen = {k.casefold() for k in ticked}
        kept = self.kept_references(chosen | {candidate.key}).get(candidate.key)
        if kept:
            return "code that stays refers to it: " + ", ".join(kept)
        return "not ticked"

    def describe(self, ticked: set[str] | frozenset[str]) -> str:
        """What a removal with ``ticked`` does, as text for the dialog."""
        chosen = {k.casefold() for k in ticked}
        lines: list[str] = ["Ribbon (removed):"]
        for control in self.controls:
            extra = f", with the {control.inside} control(s) inside" if control.inside else ""
            lines.append(f"  • {control.display}  ({control.element}{extra})")
        if self.images:
            lines.append("  • its icons, unless another control shows them")
        deleted = [c for c in self.candidates if c.key in chosen]
        kept = [c for c in self.candidates if c.key not in chosen]
        lines.append("")
        if deleted:
            lines.append("Code (deleted):")
            for c in deleted:
                lines.append(f"  • {c.name}  ({c.kind_label})")
        else:
            lines.append("Code: nothing is deleted.")
        if kept:
            lines.append("")
            lines.append("Code (kept):")
            for c in kept:
                lines.append(f"  • {c.name}  ({c.kind_label}; {self.why_kept(c, chosen)})")
        procs = [o for c in kept for o in c.orphans if o.key in chosen]
        if procs:
            lines.append("")
            lines.append("Procedures removed from modules that stay (only these controls use them):")
            lines += [f"  • {o.display}" for o in procs]
        doubts = self.doubts(chosen)
        if doubts:
            lines.append("")
            lines.append("⚠ Check these are the controls' code:")
            for c in self.candidates:
                for key, name in [(c.key, c.name)] + [(o.key, o.label) for o in c.orphans]:
                    for line in doubts.get(key, []):
                        lines.append(f"  • {name}: {line}")
        warnings = self.warnings(chosen)
        if warnings:
            lines.append("")
            lines.append("⚠ Deleting these breaks other code:")
            for c in self.candidates:
                for key, name in [(c.key, c.name)] + [(o.key, o.label) for o in c.orphans]:
                    for line in warnings.get(key, []):
                        lines.append(f"  • {name}: {line}")
        unrelated = [c for c in deleted if c.unrelated]
        if unrelated:
            lines.append("")
            lines.append("Also deleted, though this macro does not use it:")
            for c in unrelated:
                lines.append(f"  • {c.name}: " + ", ".join(c.unrelated))
        if self.sheets:
            lines.append("")
            lines.append("Worksheets the code uses (not deleted):")
            for sheet in self.sheets:
                shared = f"; also used by {len(sheet.users)} other" if sheet.users else ""
                lines.append(f"  • {sheet.name}{shared}")
        if self.notes:
            lines.append("")
            lines += [f"Note: {note}" for note in self.notes]
        return "\n".join(lines)


# -- the reference graph ----------------------------------------------------------------------


# Calls whose argument at this position (counted from 0) is the name of a macro to run:
# Application.Run "Macro", args; OnTime When, "Macro"; OnKey "^q", "Macro"; ...
_RUNNER_ARGUMENT = {"run": 0, "ontime": 1, "onkey": 1, "onundo": 1, "onrepeat": 1, "macrooptions": 0}
# The named argument (Name:="Macro") of each such call that holds the macro to run;
# MenuItems.Add OnAction:= too. The same name given to any other routine is data.
_RUNNER_NAMED = {
    "run": "macro",
    "macrooptions": "macro",
    "ontime": "procedure",
    "onkey": "procedure",
    "onundo": "procedure",
    "onrepeat": "procedure",
    "add": "onaction",
}


def _tok(toks: list[_Tok], j: int) -> _Tok | None:
    return toks[j] if 0 <= j < len(toks) else None


_CONCAT = ("&", "+")


def _is_concat(tok: _Tok | None) -> bool:
    return any(_is_op(tok, op) for op in _CONCAT)


def _string_run(toks: list[_Tok], k: int) -> tuple[int, int]:
    """First and last token of the string literals joined to string token ``k``:
    ``"Entry" & "Form"`` is one run."""
    first = last = k
    while _is_concat(_tok(toks, first - 1)) and getattr(_tok(toks, first - 2), "kind", "") == "str":
        first -= 2
    while _is_concat(_tok(toks, last + 1)) and getattr(_tok(toks, last + 2), "kind", "") == "str":
        last += 2
    return first, last


def _ends_argument(tok: _Tok | None) -> bool:
    return tok is None or tok.kind == "nl" or any(_is_op(tok, op) for op in (",", ")", ":"))


def _runs_macro(mod: _Module, k: int, last: int | None = None) -> bool:
    """True when the string at tokens ``k``..``last`` (one literal, or literals joined
    with &) is, whole, the argument of a call that names the macro to run
    (``Application.Run "X", "arg"``: only "X"), or is assigned to ``.OnAction``."""
    toks = mod.toks
    last = k if last is None else last
    if not _ends_argument(_tok(toks, last + 1)):
        return False  # part of an expression: name & ".Proc"
    prev = _tok(toks, k - 1)
    if _is_op(prev, ":="):
        call = _named_call(toks, k - 2)
        return call is not None and _RUNNER_NAMED.get(call) == _word(_tok(toks, k - 2))
    if not (prev is not None and (prev.kind == "id" or any(_is_op(prev, op) for op in ("(", ",", "=")))):
        return False
    depth, commas = 0, 0
    j = k - 1
    while j >= 0 and toks[j].kind != "nl" and not (_is_op(toks[j], ":") and depth == 0):
        tok = toks[j]
        if _is_op(tok, ")"):
            depth += 1
        elif _is_op(tok, "("):
            if depth == 0:  # the string is an argument of the call before this parenthesis
                return _RUNNER_ARGUMENT.get(_word(_tok(toks, j - 1))) == commas
            depth -= 1
        elif depth == 0:
            if _is_op(tok, ","):
                commas += 1
            elif _word(tok) == "onaction":
                return commas == 0 and _is_op(_tok(toks, j + 1), "=") and j + 2 == k
            elif _word(tok) in _RUNNER_ARGUMENT:
                return _RUNNER_ARGUMENT[_word(tok)] == commas
        j -= 1
    return False


def _named_call(toks: list[_Tok], j: int) -> str | None:
    """The routine (casefolded) whose named argument is token ``j`` (``Name`` of
    ``Name:=``): the word before the call's parenthesis, or a runner the statement calls
    without one (Application.OnTime Now, Procedure:="X"). None when it is another
    routine called without parentheses (LogLabel Macro:="X")."""
    depth = 0
    j -= 1
    while j >= 0 and toks[j].kind != "nl" and not (_is_op(toks[j], ":") and depth == 0):
        tok = toks[j]
        if _is_op(tok, ")"):
            depth += 1
        elif _is_op(tok, "("):
            if depth == 0:
                return _word(_tok(toks, j - 1)) or None
            depth -= 1
        elif depth == 0 and _word(tok) in _RUNNER_NAMED and not _is_op(_tok(toks, j + 1), ":="):
            return _word(tok)
        j -= 1
    return None


def _loads_form(toks: list[_Tok], j: int) -> bool:
    """True when token ``j`` is the Add of UserForms.Add."""
    return _word(_tok(toks, j)) == "add" and _is_op(_tok(toks, j - 1), ".") and _word(_tok(toks, j - 2)) == "userforms"


def _form_argument(toks: list[_Tok], j: int) -> tuple[int, int]:
    """The argument tokens [start, end) of UserForms.Add at token ``j``."""
    start = j + 1
    if _is_op(_tok(toks, start), "("):
        depth = 0
        for end in range(start, len(toks)):
            if _is_op(toks[end], "("):
                depth += 1
            elif _is_op(toks[end], ")"):
                depth -= 1
                if depth == 0:
                    return start + 1, end
            elif toks[end].kind == "nl":
                break
        return start + 1, start + 1
    end = start
    while end < len(toks) and toks[end].kind != "nl" and not _is_op(toks[end], ":"):
        end += 1
    return start, end


def _form_by_name(mod: _Module, k: int, last: int) -> bool:
    """True when the string at tokens ``k``..``last`` is, whole, the name of the UserForm
    to load: UserForms.Add("Form"), UserForms.Add("Entry" & "Form")."""
    toks = mod.toks
    j = k - 1
    if _is_op(_tok(toks, j), "("):
        j -= 1
    return _loads_form(toks, j) and _form_argument(toks, j) == (k, last + 1)


def _type_position(toks: list[_Tok], k: int) -> bool:
    """True when identifier token ``k`` can only be a type: after As or New, Implements,
    or TypeOf ... Is. A variable of the same name does not hide it there."""
    word = _word(_tok(toks, k - 1))
    if word in ("as", "new", "implements"):
        return True
    if word != "is":
        return False
    j = k - 2
    while j >= 0 and toks[j].kind != "nl" and not _is_op(toks[j], ":"):
        if _word(toks[j]) == "typeof":
            return True
        j -= 1
    return False


def _proc_names(item: _Item) -> list[str]:
    """The procedures an item holds (more than one only in a #If block)."""
    return [n.name for n in item.names.values() if n.what == "proc"]


def _item_name(item: _Item) -> str:
    procs = _proc_names(item)
    if procs:
        return procs[0]
    names = [n.name for n in item.names.values()]
    return names[0] if names else "(declarations)"


def _declared_names(toks: list[_Tok]) -> set[str]:
    """Names a Dim/Static/Const list declares (``toks`` after the keyword)."""
    names: set[str] = set()
    for seg in _segments(toks):
        words = [t for t in seg if t.kind == "id"]
        while words and _word(words[0]) in ("withevents", "optional", "byval", "byref", "paramarray"):
            words.pop(0)
        if words and seg[0].kind == "id":
            names.add(words[0].text.casefold())
    return names


def _parameters(header: list[_Tok]) -> set[str]:
    """Parameter names of a procedure's header statement."""
    open_ = next((i for i, t in enumerate(header) if _is_op(t, "(")), None)
    if open_ is None:
        return set()
    depth = 0
    for j in range(open_, len(header)):
        if _is_op(header[j], "("):
            depth += 1
        elif _is_op(header[j], ")"):
            depth -= 1
            if depth == 0:
                return _declared_names(header[open_ + 1 : j])
    return set()


def _statements(line: list[_Tok]) -> list[list[_Tok]]:
    out: list[list[_Tok]] = [[]]
    depth = 0
    for tok in line:
        if _is_op(tok, "("):
            depth += 1
        elif _is_op(tok, ")"):
            depth -= 1
        elif _is_op(tok, ":") and depth <= 0:
            out.append([])
            continue
        out[-1].append(tok)
    return [st for st in out if st]


def _procedure_scopes(mod: _Module) -> list[tuple[int, int, frozenset[str]]]:
    """(first token, end token, local names) of each procedure of ``mod``: its parameters
    and what it declares with Dim, Static or Const. These hide module and project names."""
    toks = mod.toks
    scopes: list[tuple[int, int, frozenset[str]]] = []
    begin: int | None = None
    names: set[str] = set()
    a = 0
    for b in range(len(toks) + 1):
        if b < len(toks) and toks[b].kind != "nl":
            continue
        line = toks[a:b]
        kind = _classify(line)[0]
        statements = _statements(line)
        if begin is None and kind == "proc_start":
            begin, names = a, _parameters(statements[0]) if statements else set()
            statements = statements[1:]
        if begin is not None:
            for st in statements:
                if _word(st[0]) in ("dim", "static", "const"):
                    names |= _declared_names(st[1:])
            if kind == "proc_end" or _ends_procedure(line):
                scopes.append((begin, b, frozenset(names)))
                begin, names = None, set()
        a = b + 1
    if begin is not None:
        scopes.append((begin, len(toks), frozenset(names)))
    return scopes


class _Graph:
    """Who refers to whom in a draft's VBA, procedure by procedure."""

    def __init__(self, draft: DocumentDraft) -> None:
        self.draft = draft
        self.project = _Project(draft)
        self.book = sc.book_of(draft)
        self.sheet_names = (
            {s.name.casefold(): s.name for s in self.book.sheets} if self.book is not None else {}
        )
        # node -> [(target, sure)]: sure False for a string that only looks like a macro name.
        self._edges: dict[Node, list[tuple[Node, bool]]] = {}
        # node -> target -> the names (casefolded) it uses the target by, over sure edges.
        self._names: dict[Node, dict[Node, set[str]]] = {}
        self._sheets: dict[Node, set[str]] = {}
        self._scopes: dict[str, tuple[list[int], list[tuple[int, int, frozenset[str]]]]] = {}
        self.index = rs.procedure_index(draft)
        path = getattr(draft.baseline, "path", None)
        self.file_name = Path(path).name.casefold() if path else ""

    # nodes

    def module(self, node: Node) -> _Module:
        return self.project.modules[node[0]]

    def node_of(self, mod: _Module, item: _Item | None) -> Node:
        key = mod.name.casefold()
        if mod.kind in ("class", "form") or item is None:
            return (key, None)
        return (key, item.index)

    def label(self, node: Node) -> str:
        mod = self.module(node)
        if node[1] is None:
            return mod.name
        item = next(it for it in mod.items if it.index == node[1])
        return f"{mod.name}.{_item_name(item)}"

    def all_nodes(self) -> list[Node]:
        nodes: list[Node] = []
        for mod in self.project.modules.values():
            if mod.kind in ("class", "form"):
                nodes.append((mod.name.casefold(), None))
            else:
                nodes += [(mod.name.casefold(), it.index) for it in mod.items if it.kind != "option"]
        return nodes

    def proc_nodes(self, mod: _Module, name: str) -> list[Node]:
        key = name.casefold()
        items = [it for it in mod.by_name.get(key, []) if it.names[key].what == "proc"]
        return [self.node_of(mod, it) for it in items]

    def callback_nodes(self, value: str) -> tuple[list[Node], str]:
        """The procedures a ribbon callback attribute runs, and a note when it runs none here
        (or could run several)."""
        resolution = rs.resolve(self.index, value)
        nodes: list[Node] = []
        for match in resolution.matches:
            mod = self.project.modules.get(match.module_name.casefold())
            if mod is not None and mod.kind in ("standard", "document"):
                nodes += [n for n in self.proc_nodes(mod, match.name) if n not in nodes]
        if resolution.status == rs.STATUS_OK:
            return nodes, ""
        return nodes, resolution.message or ""

    def edge_names(self, node: Node, target: Node) -> set[str]:
        """The names (casefolded) by which ``node`` surely uses ``target``."""
        self.edges(node)
        return self._names[node].get(target, set())

    def is_local(self, mod: _Module, k: int) -> bool:
        """True when identifier token ``k`` is a parameter or local of its procedure, which
        hides any module or project name it shares (Dim Totals As Long)."""
        prev = _tok(mod.toks, k - 1)
        if _is_op(prev, ".") or _is_op(prev, "!") or _type_position(mod.toks, k):
            return False
        key = mod.name.casefold()
        if key not in self._scopes:
            scopes = _procedure_scopes(mod)
            self._scopes[key] = ([s[0] for s in scopes], scopes)
        starts, scopes = self._scopes[key]
        i = bisect.bisect_right(starts, k) - 1
        return i >= 0 and k < scopes[i][1] and mod.toks[k].text.casefold() in scopes[i][2]

    def member_of_variable(self, mod: _Module, k: int) -> bool:
        """True when identifier token ``k`` is a member of a variable that shares a module's
        name: ``Dim Utilities As New Collection: Utilities.Add 42`` is not Utilities.Add."""
        toks = mod.toks
        if not (_is_op(_tok(toks, k - 1), ".") or _is_op(_tok(toks, k - 1), "!")):
            return False
        q = k - 2
        qual = _tok(toks, q)
        if qual is None or qual.kind != "id" or _is_op(_tok(toks, q - 1), ".") or _is_op(_tok(toks, q - 1), "!"):
            return False
        if self.is_local(mod, q):
            return True
        key = qual.text.casefold()
        return key != mod.name.casefold() and any(
            it.names[key].what in ("var", "const") for it in mod.by_name.get(key, [])
        )

    def resolve(self, mod: _Module, k: int) -> list[_Ref]:
        """What identifier token ``k`` refers to; as a type (Dim Report As New Report), only
        a class, UserForm, Type or Enum, never a variable that shares the name."""
        if not _type_position(mod.toks, k) or _is_op(_tok(mod.toks, k + 1), "."):
            return self.project.resolve(mod, k)
        key = mod.toks[k].text.casefold()
        types = ("type", "enum")
        own = [_Ref(mod, it, key) for it in mod.by_name.get(key, []) if it.names[key].what in types]
        if own:
            return own
        public = [
            _Ref(m, it, key) for m, it in self.project.public.get(key, []) if m is not mod and it.names[key].what in types
        ]
        if public:
            return public
        other = self.project.modules.get(key)
        return [_Ref(other, None, key)] if other is not None and other.kind in ("class", "form") else []

    # edges

    def edges(self, node: Node) -> list[tuple[Node, bool]]:
        if node not in self._edges:
            self._scan(node)
        return self._edges[node]

    def sheets(self, node: Node) -> set[str]:
        if node not in self._sheets:
            self._scan(node)
        return self._sheets[node]

    def _scan(self, node: Node) -> None:
        mod = self.module(node)
        out: dict[Node, bool] = {}
        names: dict[Node, set[str]] = {}
        sheets: set[str] = set()

        def add(target: Node, sure: bool, name: str = "") -> None:
            if target != node:
                out[target] = out.get(target, False) or sure
                if sure and name:
                    names.setdefault(target, set()).add(name.casefold())

        if node[1] is None:
            span = range(len(mod.toks))
        else:
            item = next(it for it in mod.items if it.index == node[1])
            span = mod.token_range(item.start, item.end)
        for k in span:
            tok = mod.toks[k]
            if tok.kind == "id":
                if _loads_form(mod.toks, k):
                    self._form_loaded(mod, k, add)
                if self.is_local(mod, k) or self.member_of_variable(mod, k):
                    continue
                for ref in self.resolve(mod, k):
                    target = ref.module
                    if target.kind in ("class", "form"):
                        add((target.name.casefold(), None), True)
                    elif ref.item is not None:
                        add((target.name.casefold(), ref.item.index), True, ref.name)
                    elif target.kind == "document":
                        sheet = self.book.sheet_coded(target.name) if self.book is not None else None
                        if sheet is not None:
                            sheets.add(sheet.name)
            elif tok.kind == "str":
                first, last = _string_run(mod.toks, k)
                if k == first:
                    self._string(mod, first, last, add, sheets)
        self._edges[node] = list(out.items())
        self._names[node] = names
        self._sheets[node] = sheets

    def _form_loaded(self, mod: _Module, k: int, add) -> None:
        """UserForms.Add at token ``k``: a form named by a string is that form (see
        ``_string``); one named only when the code runs may be any form."""
        start, end = _form_argument(mod.toks, k)
        if end > start and mod.toks[start].kind == "str" and _string_run(mod.toks, start) == (start, end - 1):
            return
        for other in self.project.modules.values():
            if other.kind == "form":
                add((other.name.casefold(), None), False)

    def _string(self, mod: _Module, k: int, last: int, add, sheets: set[str]) -> None:
        """String literal tokens ``k``..``last`` (joined with &): their text, whole."""
        toks = mod.toks
        value = "".join(toks[j].text for j in range(k, last + 1, 2))
        if not value:
            return
        joined = _is_concat(_tok(toks, k - 1)) or _is_concat(_tok(toks, last + 1))
        for text in {value, *(toks[j].text for j in range(k, last + 1, 2))}:
            sheet = self.sheet_names.get(text.casefold())
            if sheet is not None:
                sheets.add(sheet)
        for match in _XML_CALLBACK_RE.finditer(value):  # ribbon XML the code builds
            owner, _dot, proc = match.group("value").rpartition(".")
            for target in self._named_procs(mod, owner or None, proc):
                add(target, True, proc)
        form = self.project.modules.get(value.casefold())
        if form is not None and form.kind == "form":  # UserForms.Add("EntryForm")
            add((form.name.casefold(), None), not joined and _form_by_name(mod, k, last))
        match = _MACRO_STRING_RE.match(value)
        if match is None and joined and not _is_concat(_tok(toks, last + 1)):
            # The end of a name built when the code runs: "'" & ThisWorkbook.Name & "'!Mod.Proc",
            # module & ".Proc". It may be this file's macro.
            tail = re.sub(r"^(?:'?!|\.)", "", value)
            match = _MACRO_STRING_RE.match(tail) if tail != value else None
        if match is None:
            return
        book = match.group("book")
        if book is not None and book.strip("'").casefold() != self.file_name:
            return  # a macro of another workbook: 'Other.xlam'!Utilities.Tally
        # Only as the macro argument of its call is it surely run; anywhere else (a value
        # passed to a macro, a label) it only looks like a macro name.
        sure = not joined and _runs_macro(mod, k, last)
        for target in self._named_procs(mod, match.group("mod"), match.group("proc")):
            add(target, sure, match.group("proc"))

    def _named_procs(self, mod: _Module, owner: str | None, proc: str) -> list[Node]:
        """The procedures a macro name in a string runs (Module.Proc or Proc)."""
        if owner:
            other = self.project.modules.get(owner.casefold())
            return self.proc_nodes(other, proc) if other is not None and other.kind != "class" else []
        own = self.proc_nodes(mod, proc)
        if own:
            return own
        key = proc.casefold()
        return [
            self.node_of(m, it) for m, it in self.project.public.get(key, []) if it.names[key].what == "proc"
        ]

    # walking

    def reach(self, roots: list[Node], *, sure_only: bool) -> dict[Node, Node | None]:
        """Every node ``roots`` reach, with the node it was first reached from."""
        parent: dict[Node, Node | None] = {}
        queue: deque[Node] = deque()
        for root in roots:
            if root not in parent:
                parent[root] = None
                queue.append(root)
        while queue:
            node = queue.popleft()
            for target, sure in self.edges(node):
                if target in parent or (sure_only and not sure):
                    continue
                parent[target] = node
                queue.append(target)
        return parent

    def chain(self, parent: dict[Node, Node | None], node: Node) -> tuple[str, ...]:
        steps: list[str] = []
        current: Node | None = node
        while current is not None:
            steps.append(self.label(current))
            current = parent[current]
        return tuple(reversed(steps))


# -- what else runs code ----------------------------------------------------------------------


@dataclass(frozen=True)
class _Entry:
    kind: str
    who: str
    roots: tuple[Node, ...]


def _ribbon_entries(
    graph: _Graph, part_path: str, doomed: list[rs.RibbonElement]
) -> tuple[list[_Entry], list[tuple[str, str]]]:
    """Callbacks of controls that stay, and (attribute, value) of those that go."""
    entries: list[_Entry] = []
    going: list[tuple[str, str]] = []
    for part in rs.ribbon_parts(graph.draft):
        text = part.text or ""
        elements = rs.element_tree(text)
        for e in elements:
            attrs = rs.callback_attrs(e)
            if not attrs:
                continue
            if part.path == part_path and any(d.start <= e.start and e.end <= d.end for d in doomed):
                going += attrs
                continue
            for attr, value in attrs:
                nodes, _note = graph.callback_nodes(value)
                if not nodes:
                    continue
                if e.parent < 0:
                    who = f"the ribbon's {attr} ({value})"
                else:
                    who = f"{rs.element_path(elements, e) or rs.local_name(e.name)} ({attr}={value})"
                if part.path != part_path:  # customUI.xml next to customUI14.xml: say which
                    who = f"{part.path.rsplit('/', 1)[-1]}: {who}"
                entries.append(_Entry("ribbon", who, tuple(nodes)))
    return entries, going


def _other_entries(graph: _Graph) -> list[_Entry]:
    """Code that runs without the ribbon: auto macros, events, worksheet functions."""
    entries: list[_Entry] = []
    for mod in graph.project.modules.values():
        if mod.kind == "standard":
            for item in mod.items:
                if item.kind == "proc" and set(item.names) & _AUTO_MACROS:
                    entries.append(
                        _Entry("startup", f"{_item_name(item)} (runs when the add-in opens or closes)",
                               (graph.node_of(mod, item),))
                    )
        elif mod.kind == "document":
            for item in mod.items:
                if item.kind == "proc":
                    entries.append(_Entry("startup", f"{mod.name}.{_item_name(item)} (event code)",
                                          (graph.node_of(mod, item),)))
    book = graph.book
    if book is not None:
        uses: list[tuple[str, set[str]]] = [
            (f"formulas on sheet {s.name}", sc.sheet_dependencies(book.part_text(s.part)).functions())
            for s in book.worksheets()
        ]
        uses += [(f"defined name {n.name}", sc.scan_formula(n.formula).functions()) for n in book.names]
        for where, functions in uses:
            for word in sorted(functions):
                nodes = [
                    graph.node_of(m, it)
                    for m, it in graph.project.public.get(word, [])
                    if it.names[word].what == "proc"
                ]
                if nodes:
                    entries.append(_Entry("formula", f"{where} ({graph.label(nodes[0]).split('.')[-1]})",
                                          tuple(nodes)))
    return entries


# -- planning ---------------------------------------------------------------------------------


def _doomed(
    draft: DocumentDraft, part_path: str, starts: list[int]
) -> tuple[list[rs.RibbonElement], list[rs.RibbonElement]]:
    part = draft.xml_part_by_path(part_path)
    if part is None or part.text is None:
        raise RemovalError(f"{part_path} is not in this file.")
    if not part.editable:
        raise RemovalError("This ribbon XML was malformed when the file was opened, so it is read-only.")
    text = part.text
    elements = rs.element_tree(text)
    chosen = [e for e in elements if e.start in set(starts)]
    free = [e for e in chosen if rs.is_free(elements, e)]
    if not free:
        if chosen:
            raise RemovalError(f"{chosen[0].describe()} is part of the ribbon's skeleton and stays.")
        raise RemovalError("Select the ribbon control to delete first.")
    outer = [e for e in free if not any(o.start < e.start and e.end <= o.end for o in free)]
    return elements, sorted(outer, key=lambda e: e.start)


def _blocked(module: ModuleDraft) -> str:
    if module.is_new and module.project_item_kind == "document":
        return "a copied sheet's code module; it goes with its sheet"
    if module.can_delete or module.is_new:
        return ""
    return RESTRICTION_MESSAGES.get(module.restriction_reason or "", "its type cannot be verified safely")


def plan_removal(draft: DocumentDraft, part_path: str, starts: list[int]) -> RemovalPlan:
    """What deleting the controls starting at ``starts`` in ``part_path`` with their code
    would take, and what else uses it. Raises RemovalError when they cannot go."""
    elements, outer = _doomed(draft, part_path, starts)
    graph = _Graph(draft)
    entries, going = _ribbon_entries(graph, part_path, outer)
    notes: list[str] = []

    # 1. What the chosen controls' callbacks reach. A callback that several procedures
    # answer to (in different modules) may run any of them: what only it reaches is
    # offered, but never ticked by default.
    roots: list[Node] = []
    certain: list[Node] = []
    ambiguous: list[str] = []
    used_names: dict[Node, set[str]] = {}
    callbacks: list[str] = []
    for attr, value in going:
        label = f"{attr}={value}"
        if label not in callbacks:
            callbacks.append(label)
        nodes, note = graph.callback_nodes(value)
        if note and note not in notes:
            notes.append(note)
        roots += [n for n in nodes if n not in roots]
        if len({n[0] for n in nodes}) > 1:
            where = " or ".join(dict.fromkeys(graph.label(n) for n in nodes))
            ambiguous.append(f"{label} could run {where}")
        else:
            certain += [n for n in nodes if n not in certain]
        for n in nodes:
            used_names.setdefault(n, set()).add(rs.split_callback_name(value)[1].casefold())
    mine = graph.reach(roots, sure_only=True)
    surely_mine = graph.reach(certain, sure_only=True) if ambiguous else mine
    doubt = (
        "only " + "; ".join(ambiguous) + ", so it may not be what the control runs; "
        "tick it only if it is"
    )
    for node in mine:
        for target, sure in graph.edges(node):
            if sure and target in mine:
                used_names.setdefault(target, set()).update(graph.edge_names(node, target))

    reached_modules: dict[str, Node] = {}  # module key -> first node reached in it
    for node in mine:
        reached_modules.setdefault(node[0], node)

    # 2. What everything else reaches: other controls, startup and events, formulas.
    entries += _other_entries(graph)
    users: dict[str, list[Use]] = {}
    sheet_users: dict[str, list[Use]] = {}
    walked: dict[tuple[Node, ...], dict[Node, Node | None]] = {}
    others: set[Node] = set()  # every node something else reaches
    for entry in entries:
        if entry.roots not in walked:
            walked[entry.roots] = graph.reach(list(entry.roots), sure_only=False)
        reach = walked[entry.roots]
        others.update(reach)
        seen: set[str] = set()
        for node in reach:
            key = node[0]
            if key in reached_modules and key not in seen:
                seen.add(key)
                users.setdefault(key, []).append(Use(entry.kind, entry.who, graph.chain(reach, node)))
        for sheet in {s for node in reach for s in graph.sheets(node)}:
            sheet_users.setdefault(sheet.casefold(), []).append(Use(entry.kind, entry.who, ()))

    # 3. The modules the macro reaches, as candidates.
    candidates: list[Candidate] = []
    for key, first in reached_modules.items():
        mod = graph.project.modules[key]
        if mod.kind == "document":
            used = sorted({graph.label(n) for n in mine if n[0] == key})
            notes.append(
                f"The code uses {', '.join(used)} in {mod.name}, a document module; it stays."
            )
            continue
        used_items = {n[1] for n in mine if n[0] == key}

        def split(item: _Item, key: str = key) -> tuple[list[str], list[str]]:
            """The procedures of a reached item the macro uses, and the others in it."""
            procs = _proc_names(item)
            names = used_names.get((key, item.index), set())
            used = [p for p in procs if p.casefold() in names] or procs[:1]
            return used, [p for p in procs if p not in used]

        if mod.kind == "standard":
            used_l: list[str] = []
            unrelated_l: list[str] = []
            for it in mod.items:
                if it.kind != "proc":
                    continue
                if it.index in used_items:
                    u, rest = split(it)
                    used_l += u
                    unrelated_l += rest
                else:
                    unrelated_l += _proc_names(it)
            used, unrelated = tuple(dict.fromkeys(used_l)), tuple(dict.fromkeys(unrelated_l))
        else:
            used, unrelated = (), ()
        blocked = _blocked(mod.draft)
        orphans: tuple[Orphan, ...] = ()
        if mod.kind == "standard" and (blocked or key in users):
            grouped: dict[str, Orphan] = {}
            for it in mod.items:
                if it.kind != "proc" or it.index not in used_items or (key, it.index) in others:
                    continue
                u, rest = split(it)
                label = f"{mod.name}.{u[0]}"
                together = tuple(dict.fromkeys(u[1:] + rest))
                found = grouped.get(label.casefold())
                if found is not None:  # Property Get and Let of one name: one row
                    together = tuple(dict.fromkeys(found.together + together))
                    grouped[label.casefold()] = Orphan(
                        key, mod.draft.id, found.indexes + (it.index,), found.name, found.label, together,
                        found.uncertain and ("" if (key, it.index) in surely_mine else doubt),
                    )
                    continue
                grouped[label.casefold()] = Orphan(
                    key, mod.draft.id, (it.index,), u[0], label, together,
                    "" if (key, it.index) in surely_mine else doubt,
                )
            orphans = tuple(grouped.values())
        uncertain = "" if any(n[0] == key for n in surely_mine) else doubt
        candidates.append(
            Candidate(
                name=mod.name,
                module_id=mod.draft.id,
                kind=mod.kind,
                deletable=not blocked,
                blocked=blocked,
                reached=graph.chain(mine, first),
                used=used,
                unrelated=unrelated,
                users=users.get(key, []),
                orphans=orphans,
                uncertain=uncertain,
            )
        )
    order = {m.current_name.casefold(): i for i, m in enumerate(draft.modules)}
    candidates.sort(key=lambda c: order.get(c.key, 0))

    # 4. Code anywhere that refers to a candidate (or an orphan procedure) directly.
    wanted = {c.key for c in candidates}
    orphan_nodes: dict[Node, str] = {
        (o.module_key, index): o.key for c in candidates for o in c.orphans for index in o.indexes
    }
    referrers: dict[str, list[tuple[str, str]]] = {}
    for node in graph.all_nodes():
        for target, sure in graph.edges(node):
            if not sure:
                continue
            if target[0] in wanted and target[0] != node[0]:
                referrers.setdefault(target[0], []).append((node[0], graph.label(node)))
            orphan = orphan_nodes.get(target) if target[1] is not None else None
            if orphan is not None:
                referrers.setdefault(orphan, []).append((node[0], graph.label(node)))

    # 5. Worksheets the macro's code names.
    named: dict[str, str] = {}
    for node in mine:
        for sheet in graph.sheets(node):
            named.setdefault(sheet.casefold(), sheet)
    book = graph.book
    for key in reached_modules:  # a sheet's own code module the macro calls into
        sheet = book.sheet_coded(graph.project.modules[key].name) if book is not None else None
        if sheet is not None:
            named.setdefault(sheet.name.casefold(), sheet.name)
    sheets = [SheetUse(name, sheet_users.get(key, [])) for key, name in named.items()]

    images: list[str] = []
    controls: list[DoomedControl] = []
    for top in outer:
        inside = [e for e in elements if top.start < e.start and e.end <= top.end]
        for e in [top, *inside]:
            rid = e.attr("image")
            if rid and rs.unescape(rid) not in images:
                images.append(rs.unescape(rid))
        controls.append(
            DoomedControl(
                start=top.start,
                end=top.end,
                display=rs.element_path(elements, top) or rs.local_name(top.name),
                element=rs.local_name(top.name),
                inside=len(inside),
            )
        )
    return RemovalPlan(
        draft=draft,
        part_path=part_path,
        controls=controls,
        callbacks=callbacks,
        candidates=candidates,
        sheets=sheets,
        notes=notes,
        images=images,
        referrers=referrers,
        state=_state(draft),
    )


def _state(draft: DocumentDraft) -> tuple:
    """What a plan depends on: every module's code and every XML part's text."""
    modules = tuple((m.id, m.current_name, m.is_deleted, m.body) for m in draft.modules)
    return modules, tuple((p.path, p.text) for p in draft.xml_parts)


# -- doing it -----------------------------------------------------------------------------------


def apply_removal(draft: DocumentDraft, plan: RemovalPlan, ticked: set[str] | frozenset[str]) -> list[str]:
    """Delete the plan's controls and the ticked modules from ``draft``; the names of the
    modules deleted. Refuses (RemovalError, nothing changed) if the ribbon XML moved on
    since the plan was made, or a ticked module cannot be deleted."""
    part = draft.xml_part_by_path(plan.part_path)
    if part is None or part.text is None or not part.editable:
        raise RemovalError(f"{plan.part_path} cannot be edited.")
    if plan.draft is not draft or _state(draft) != plan.state:
        raise RemovalError("The code or the ribbon XML changed since this was worked out; try again.")
    chosen = {k.casefold() for k in ticked}
    doomed: list[ModuleDraft] = []
    for c in plan.candidates:
        if c.key not in chosen:
            continue
        module = draft.module_by_id(c.module_id)
        if not c.deletable or module is None or module.is_deleted:
            raise RemovalError(f"{c.name} cannot be deleted.")
        doomed.append(module)
    # Work everything out first: nothing in the draft changes unless all of it can.
    text = part.text
    for control in sorted(plan.controls, key=lambda c: c.start, reverse=True):
        element = rs.element_by_start(text, control.start)
        if element is None or element.end != control.end:
            raise RemovalError("The ribbon XML changed; try again.")
        text = rs.delete_element(text, element)
    cuts: dict[str, list[Orphan]] = {}
    for c in plan.candidates:
        if c.key in chosen:
            continue
        for orphan in c.orphans:
            if orphan.key in chosen:
                cuts.setdefault(orphan.module_id, []).append(orphan)
    bodies: dict[str, str] = {}
    for module_id, orphans in cuts.items():
        module = draft.module_by_id(module_id)
        if module is None or module.is_deleted:
            raise RemovalError(f"{orphans[0].label} cannot be removed.")
        model = _model(module)
        spans: list[tuple[int, int]] = []
        for orphan in orphans:
            for index in orphan.indexes:
                item = next((it for it in model.items if it.index == index), None)
                if item is None or orphan.name.casefold() not in {n.casefold() for n in _proc_names(item)}:
                    raise RemovalError(f"The code of {orphan.label} changed; try again.")
                spans.append((item.start, item.end))
        bodies[module_id] = cut_spans(module.body, spans)
    part.text = text
    for module in doomed:
        if module.is_new:
            draft.modules.remove(module)
        else:
            module.is_deleted = True
    for module_id, body in bodies.items():
        module = draft.module_by_id(module_id)
        assert module is not None
        module.body = body
    icon_service.release_images(draft, plan.part_path, plan.images)
    return [m.current_name for m in doomed]


_LEADING_BLANK_LINES_RE = re.compile(r"\A(?:[ \t]*\r?\n)+")
_BLANK_LINE_RE = re.compile(r"\A[ \t]*\r?\n")


def cut_spans(body: str, spans: list[tuple[int, int]]) -> str:
    """``body`` without the given spans of whole lines, and without the blank line
    that separated each from the code after it. Never leaves a blank first line (a
    module starting with one does not save; see CLAUDE.md)."""
    for start, end in sorted(spans, reverse=True):
        before, after = body[:start], body[end:]
        if not before.strip():
            before, after = "", _LEADING_BLANK_LINES_RE.sub("", after)
        elif not after.strip():
            newline = "\r\n" if before.endswith("\r\n") else "\n"
            before, after = before.rstrip("\r\n") + newline, ""
        elif before.endswith(("\n\n", "\n\r\n")):
            after = _BLANK_LINE_RE.sub("", after, count=1)
        body = before + after
    return body
