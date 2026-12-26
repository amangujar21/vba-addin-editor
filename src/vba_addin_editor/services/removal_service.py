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
  i.e. events), what the document itself runs (a button on a sheet or slide, a
  Word field or key: ``document_macros``), and functions used in worksheet formulas or defined names. These
  are followed through their own chain of calls, so a module the macro shares
  with another button, three calls away, is found;
* code that stays (in a module that is not deleted) and refers to the module:
  it would stop compiling. This depends on what is ticked, so it is asked for
  each time with ``RemovalPlan.kept_references(ticked)``.

The macro's own reach follows only references the code makes for sure: names
it uses, and macro names in strings it hands to Application.Run, OnTime, OnKey,
OnAction and the like (or that name a workbook, ``'Book.xlam'!Macro``), or that
ribbon XML it builds names as a callback. What *else* uses a module also counts
any string that only looks like a procedure name, so the warning errs on the
side of caution.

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

import re
from collections import deque
from dataclasses import dataclass, field

from vba_addin_editor.domain.capabilities import RESTRICTION_MESSAGES
from vba_addin_editor.domain.document import DocumentDraft, ModuleDraft
from vba_addin_editor.services import document_macros, icon_service
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc
from vba_addin_editor.services.port_service import (
    _MACRO_RUNNERS,
    _MACRO_STRING_RE,
    _XML_CALLBACK_RE,
    _is_op,
    _Item,
    _model,
    _Module,
    _Project,
    auto_macros,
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

    kind: str  # ribbon | startup | formula | document
    who: str  # "Tools › Reports › Other (onAction=Unrelated)", "Auto_Open", ...
    chain: tuple[str, ...]  # Module.Proc steps from it into the module, the last one inside

    def describe(self) -> str:
        if len(self.chain) <= 1:
            return self.who + (f" → {self.chain[0]}" if self.chain else "")
        return f"{self.who} → " + " → ".join(self.chain)


@dataclass(frozen=True)
class Orphan:
    """A procedure in a module that stays, which only the deleted controls reach."""

    module_key: str
    module_id: str
    index: int  # its item index in the module's code as planned
    name: str  # the procedure
    label: str  # Module.Proc

    @property
    def key(self) -> str:
        return proc_key(self.label)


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
        ticked = {c.key for c in self.candidates if c.deletable and not c.shared}
        ticked |= {o.key for c in self.candidates if c.key not in ticked for o in c.orphans}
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

    def why_kept(self, candidate: Candidate, ticked: set[str] | frozenset[str]) -> str:
        """Why ``candidate`` is not deleted with ``ticked`` (for the dialog)."""
        if candidate.blocked:
            return candidate.blocked
        if candidate.shared:
            return "used elsewhere"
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
            lines += [f"  • {o.label}" for o in procs]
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


def _statement_words(mod: _Module, k: int) -> set[str]:
    words: set[str] = set()
    j = k - 1
    while j >= 0 and mod.toks[j].kind != "nl" and not _is_op(mod.toks[j], ":"):
        if mod.toks[j].kind == "id":
            words.add(mod.toks[j].text.casefold())
        j -= 1
    return words


def _item_name(item: _Item) -> str:
    procs = [n.name for n in item.names.values() if n.what == "proc"]
    if procs:
        return procs[0]
    names = [n.name for n in item.names.values()]
    return names[0] if names else "(declarations)"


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
        self._sheets: dict[Node, set[str]] = {}
        self.index = rs.procedure_index(draft)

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
        """The procedures a ribbon callback attribute runs, and a note when it runs none here."""
        resolution = rs.resolve(self.index, value)
        nodes: list[Node] = []
        for match in resolution.matches:
            mod = self.project.modules.get(match.module_name.casefold())
            if mod is not None and mod.kind in ("standard", "document"):
                nodes += self.proc_nodes(mod, match.name)
        if resolution.status == rs.STATUS_OK:
            return nodes, ""
        return nodes, resolution.message or ""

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
        sheets: set[str] = set()

        def add(target: Node, sure: bool) -> None:
            if target != node:
                out[target] = out.get(target, False) or sure

        if node[1] is None:
            span = range(len(mod.toks))
        else:
            item = next(it for it in mod.items if it.index == node[1])
            span = mod.token_range(item.start, item.end)
        for k in span:
            tok = mod.toks[k]
            if tok.kind == "id":
                for ref in self.project.resolve(mod, k):
                    target = ref.module
                    if target.kind in ("class", "form"):
                        add((target.name.casefold(), None), True)
                    elif ref.item is not None:
                        add((target.name.casefold(), ref.item.index), True)
                    elif target.kind == "document":
                        sheet = self.book.sheet_coded(target.name) if self.book is not None else None
                        if sheet is not None:
                            sheets.add(sheet.name)
            elif tok.kind == "str" and tok.text:
                self._string(mod, k, add, sheets)
        self._edges[node] = list(out.items())
        self._sheets[node] = sheets

    def _string(self, mod: _Module, k: int, add, sheets: set[str]) -> None:
        value = mod.toks[k].text
        sheet = self.sheet_names.get(value.casefold())
        if sheet is not None:
            sheets.add(sheet)
        for match in _XML_CALLBACK_RE.finditer(value):  # ribbon XML the code builds
            owner, _dot, proc = match.group("value").rpartition(".")
            for target in self._named_procs(mod, owner or None, proc):
                add(target, True)
        match = _MACRO_STRING_RE.match(value)
        if match is None:
            return
        sure = match.group("book") is not None or bool(_statement_words(mod, k) & _MACRO_RUNNERS)
        for target in self._named_procs(mod, match.group("mod"), match.group("proc")):
            add(target, sure)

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

    def macro_nodes(self, owner: str | None, proc: str) -> list[Node]:
        """The procedures the document runs by the name ``proc`` or ``owner.proc``."""
        if owner:
            other = self.project.modules.get(owner.casefold())
            return self.proc_nodes(other, proc) if other is not None and other.kind != "class" else []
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
    """Code that runs without the ribbon: auto macros, events, worksheet functions, the document's buttons."""
    entries: list[_Entry] = []
    autos = auto_macros(graph.draft)
    for mod in graph.project.modules.values():
        if mod.kind == "standard":
            for item in mod.items:
                if item.kind == "proc" and set(item.names) & autos:
                    entries.append(
                        _Entry("startup", f"{_item_name(item)} (runs when the file opens or closes)",
                               (graph.node_of(mod, item),))
                    )
                elif item.kind == "proc" and document_macros.replaces_word_command(graph.draft, _item_name(item)):
                    entries.append(
                        _Entry("startup", f"{_item_name(item)} (runs instead of Word's command of that name)",
                               (graph.node_of(mod, item),))
                    )
        elif mod.kind == "document":
            for item in mod.items:
                if item.kind == "proc":
                    entries.append(_Entry("startup", f"{mod.name}.{_item_name(item)} (event code)",
                                          (graph.node_of(mod, item),)))
    for where, macro in document_macros.macro_uses(graph.draft):
        nodes = graph.macro_nodes(*document_macros.module_and_macro(macro))
        if nodes:
            entries.append(_Entry("document", where, tuple(nodes)))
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

    # 1. What the chosen controls' callbacks reach.
    roots: list[Node] = []
    callbacks: list[str] = []
    for attr, value in going:
        label = f"{attr}={value}"
        if label not in callbacks:
            callbacks.append(label)
        nodes, note = graph.callback_nodes(value)
        if note and note not in notes:
            notes.append(note)
        roots += [n for n in nodes if n not in roots]
    mine = graph.reach(roots, sure_only=True)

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
        if mod.kind == "standard":
            used = tuple(_item_name(it) for it in mod.items if it.index in used_items and it.kind == "proc")
            unrelated = tuple(
                _item_name(it) for it in mod.items if it.kind == "proc" and it.index not in used_items
            )
        else:
            used, unrelated = (), ()
        blocked = _blocked(mod.draft)
        orphans: tuple[Orphan, ...] = ()
        if mod.kind == "standard" and (blocked or key in users):
            orphans = tuple(
                Orphan(key, mod.draft.id, it.index, _item_name(it), f"{mod.name}.{_item_name(it)}")
                for it in mod.items
                if it.kind == "proc" and it.index in used_items and (key, it.index) not in others
            )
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
            )
        )
    order = {m.current_name.casefold(): i for i, m in enumerate(draft.modules)}
    candidates.sort(key=lambda c: order.get(c.key, 0))

    # 4. Code anywhere that refers to a candidate (or an orphan procedure) directly.
    wanted = {c.key for c in candidates}
    orphan_nodes: dict[Node, str] = {(o.module_key, o.index): o.key for c in candidates for o in c.orphans}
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
    )


# -- doing it -----------------------------------------------------------------------------------


def apply_removal(draft: DocumentDraft, plan: RemovalPlan, ticked: set[str] | frozenset[str]) -> list[str]:
    """Delete the plan's controls and the ticked modules from ``draft``; the names of the
    modules deleted. Refuses (RemovalError, nothing changed) if the ribbon XML moved on
    since the plan was made, or a ticked module cannot be deleted."""
    part = draft.xml_part_by_path(plan.part_path)
    if part is None or part.text is None or not part.editable:
        raise RemovalError(f"{plan.part_path} cannot be edited.")
    chosen = {k.casefold() for k in ticked}
    doomed: list[ModuleDraft] = []
    for c in plan.candidates:
        if c.key not in chosen:
            continue
        module = draft.module_by_id(c.module_id)
        if not c.deletable or module is None or module.is_deleted:
            raise RemovalError(f"{c.name} cannot be deleted.")
        doomed.append(module)
    text = part.text
    for control in sorted(plan.controls, key=lambda c: c.start, reverse=True):
        element = rs.element_by_start(text, control.start)
        if element is None or element.end != control.end:
            raise RemovalError("The ribbon XML changed; try again.")
        text = rs.delete_element(text, element)
    part.text = text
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
            item = next((it for it in model.items if it.index == orphan.index), None)
            if item is None or _item_name(item).casefold() != orphan.name.casefold():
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
