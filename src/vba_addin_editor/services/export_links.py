"""What an earlier export left in an add-in: which code, sheets and buttons are copies of what.

Every module, class, UserForm and worksheet module an export writes starts
with a comment naming where it came from (``marker``). From those comments,
the names in the copies and the callbacks the copied buttons run, ``find``
works out which piece of the target is the copy of which piece of the source,
so that exporting the same thing again updates the copy instead of adding
another one next to it.

Copies made before every kind had a comment are recognised by name, and only
when nothing but other copies uses them: code the target's author wrote is
never taken for a copy.
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from typing import TYPE_CHECKING

from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc

if TYPE_CHECKING:
    from vba_addin_editor.services.port_service import _Item, _Module, _Project

MODULE, CLASS, FORM, SHEET = "module", "class module", "UserForm", "worksheet"
HOOK_NOTE = "' Called from the ribbon's onLoad so the copied ribbon variable is set."

_MARK_RE = re.compile(r"^' Imported from (.+) by VBA Add-in Editor\.[ \t]*(?:\n|$)", re.MULTILINE)
_ORIGIN_RE = re.compile(
    r"(?P<file>.+?\.\w{4})"
    r"(?: \((?P<kind>module|class module|UserForm|worksheet) (?P<name>.+?)(?:, (?P<digest>[0-9a-f]{12}))?\)"
    r"| \((?P<book>[^()]+)\))?"
)


@dataclass(frozen=True)
class Origin:
    """Where a module came from, as its first comment says."""

    file: str
    kind: str = ""  # MODULE | CLASS | FORM | SHEET, "" for the workbook's startup code
    name: str = ""
    digest: str = ""  # of a worksheet: what it was copied from
    book: str = ""  # the workbook module (ThisWorkbook) this class is a copy of


def marker(file: str, kind: str, name: str, digest: str = "") -> str:
    return f"' Imported from {file} ({kind} {name}{', ' + digest if digest else ''}) by VBA Add-in Editor."


def origin_of(body: str) -> Origin | None:
    match = _MARK_RE.search(body, 0, 2000)
    found = _ORIGIN_RE.fullmatch(match.group(1)) if match is not None else None
    if found is None:
        return None
    return Origin(
        found["file"], found["kind"] or "", found["name"] or "", found["digest"] or "", found["book"] or ""
    )


def without_marker(body: str) -> str:
    """``body`` without the comments that say where it was imported from."""
    return _MARK_RE.sub("", body)


@dataclass
class Earlier:
    """The copies in the target, by what they are copies of (all names casefolded)."""

    modules: dict[str, _Module] = field(default_factory=dict)  # standard module -> the module holding its copy
    names: dict[tuple[str, str], str] = field(default_factory=dict)  # (module, name) -> its name in the copy
    classes: dict[str, _Module] = field(default_factory=dict)
    forms: dict[str, _Module] = field(default_factory=dict)
    sheets: dict[str, sc.Sheet] = field(default_factory=dict)
    digests: dict[str, str] = field(default_factory=dict)  # sheet -> what its copy was made from
    ids: dict[str, str] = field(default_factory=dict)  # control id -> its id here
    others: dict[str, list[str]] = field(default_factory=dict)  # module -> further copies, not updated
    book_class: _Module | None = None  # the class holding the workbook's startup code
    book_module: _Module | None = None  # the module that holds an instance of it ...
    book_holder: str = ""  # ... in this variable

    def __bool__(self) -> bool:
        return bool(self.modules or self.classes or self.forms or self.sheets or self.book_class)

    def holds(self, module: str, item: _Item) -> bool:
        """The copy of ``module`` here has ``item`` of it."""
        return module in self.modules and any((module, name) in self.names for name in item.names)


def _words(mod: _Module) -> set[str]:
    return {tok.text.casefold() for tok in mod.toks if tok.kind == "id"}


def _named_after(name: str, original: str, suffix: str) -> bool:
    """``name`` is ``original`` or ``original<suffix>[n]`` (a copy that had to be renamed)."""
    if name == original:
        return True
    return re.fullmatch(re.escape(original) + rf"(?:{re.escape(suffix)}|{re.escape(suffix.replace('_', ''))})\d*", name) is not None


def names_in_copy(smod: _Module, tmod: _Module, suffix: str) -> dict[str, str]:
    """What each name of source module ``smod`` is called in its copy ``tmod``.

    The suffix an earlier export used may not be today's: it is read off the
    names themselves (what most of them have after a source name).
    """
    theirs = {key: name.name for item in tmod.items for key, name in item.names.items()}
    originals = sorted(smod.by_name, key=len, reverse=True)
    endings: Counter[str] = Counter()
    for key in theirs:
        if key not in smod.by_name:
            for original in originals:
                rest = key[len(original):] if key.startswith(original) else ""
                if re.fullmatch(r"_\w{1,30}", rest):
                    endings[rest] += 1
    suffixes = [suffix.casefold(), *(ending for ending, _n in endings.most_common(3))]
    out: dict[str, str] = {}
    for key, name in theirs.items():
        if key in smod.by_name:
            out.setdefault(key, name)
            continue
        for ending in suffixes:
            original = next((o for o in originals if re.fullmatch(re.escape(o + ending) + r"\d*", key)), None)
            if original is not None:
                out[original] = name
                break
    return out


def find(src: _Project, tgt: _Project, src_file: str, suffix: str,
         src_book: sc.Book | None = None, tgt_book: sc.Book | None = None) -> Earlier:
    """The copies of ``src``'s code, sheets and buttons that ``tgt`` has."""
    out = Earlier()
    file, ending = src_file.casefold(), suffix.casefold()
    origins = {key: origin for key, mod in tgt.modules.items() if (origin := origin_of(mod.body)) is not None}
    ours = {key: origin for key, origin in origins.items() if origin.file.casefold() == file}
    called = {rs.split_callback_name(e.callback.name)[1].casefold() for e in rs.ribbon_entries(tgt.draft)}
    _find_modules(out, src, tgt, ours, ending, called)
    _find_startup(out, tgt, ours)
    if not ours:
        return out
    copied_words = set().union(*(_words(tgt.modules[key]) for key in ours))
    own_words = set().union(*(_words(mod) for key, mod in tgt.modules.items() if key not in ours))
    for kind, mark, found in (("class", CLASS, out.classes), ("form", FORM, out.forms)):
        for key, mod in src.modules.items():
            if mod.kind != kind:
                continue
            marked = [k for k, o in ours.items() if o.kind == mark and o.name.casefold() == key]
            guessed = [
                k for k, m in tgt.modules.items()
                if m.kind == kind and k not in origins and _named_after(k, key, ending)
                and k in copied_words and k not in own_words
            ]
            chosen = [k for k in marked or guessed if tgt.modules[k].kind == kind]
            if chosen:
                found[key] = tgt.modules[chosen[-1]]
    if src_book is not None and tgt_book is not None:
        _find_sheets(out, src_book, tgt_book, tgt, ours, origins, src_file)
    _find_controls(out, src, tgt, ending)
    return out


def _find_modules(out: Earlier, src: _Project, tgt: _Project, ours: dict[str, Origin], suffix: str, called: set[str]) -> None:
    candidates: dict[str, list[tuple[tuple, _Module, dict[str, str]]]] = {}
    for order, (key, origin) in enumerate(ours.items()):
        tmod = tgt.modules[key]
        if origin.kind != MODULE or tmod.kind != "standard":
            continue
        smod = src.modules.get(origin.name.casefold())
        if smod is None or smod.kind != "standard":  # renamed in the source since: the one with its code
            ranked = [(len(names_in_copy(m, tmod, suffix)), m) for m in src.modules.values() if m.kind == "standard"]
            best, smod = max(ranked, key=lambda r: r[0], default=(0, None))
            if smod is None or best * 2 < sum(len(i.names) for i in tmod.items) or not best:
                continue
        names = names_in_copy(smod, tmod, suffix)
        used = sum(1 for name in names.values() if name.casefold() in called)
        candidates.setdefault(smod.name.casefold(), []).append(((used, len(names), order), tmod, names))
    for key, found in candidates.items():
        found.sort(key=lambda c: c[0])
        _score, tmod, names = found[-1]
        out.modules[key] = tmod
        out.names.update({(key, name): here for name, here in names.items()})
        if len(found) > 1:
            out.others[key] = [m.name for _s, m, _n in found[:-1]]


def _find_startup(out: Earlier, tgt: _Project, ours: dict[str, Origin]) -> None:
    for key, origin in ours.items():
        if origin.book and tgt.modules[key].kind == "class":
            out.book_class = tgt.modules[key]
    if out.book_class is None:
        return
    for key, origin in ours.items():
        mod = tgt.modules[key]
        held = re.search(rf"^Public (\w+) As New {re.escape(out.book_class.name)}\b", mod.body, re.MULTILINE | re.IGNORECASE)
        if not origin.kind and mod.kind == "standard" and held:
            out.book_module, out.book_holder = mod, held.group(1)


def _find_sheets(out: Earlier, src_book: sc.Book, tgt_book: sc.Book, tgt: _Project,
                 ours: dict[str, Origin], origins: dict[str, Origin], src_file: str) -> None:
    texts = {
        tok.text.casefold() for key in ours for tok in tgt.modules[key].toks if tok.kind == "str"
    }
    stem = re.sub(r"[\[\]:*?/\\']", "", src_file.rpartition(".")[0]).strip().casefold()
    for sheet in src_book.worksheets():
        key = sheet.name.casefold()
        for code, origin in ours.items():
            here = tgt_book.sheet_coded(tgt.modules[code].name) if origin.kind == SHEET else None
            if here is not None and here.part and origin.name.casefold() == key:
                out.sheets[key], out.digests[key] = here, origin.digest
        if key in out.sheets:
            continue
        for here in tgt_book.worksheets():
            name = here.name.casefold()
            copied = name == key or (name.startswith(key[:10]) and re.search(rf"\({re.escape(stem)}(?: \d+)?\)$", name))
            if copied and name in texts and here.code_name.casefold() not in origins:
                out.sheets[key] = here


# -- the ribbon -------------------------------------------------------------------------------


@dataclass
class _Control:
    id: str
    local: str
    procs: frozenset[str]  # procedures it runs, casefolded
    start: int
    end: int
    part: str


def _controls(draft) -> list[_Control]:
    out: list[_Control] = []
    for part in rs.ribbon_parts(draft):
        for e in rs.element_tree(part.text or ""):
            raw = e.attr("id") or e.attr("idQ")
            if not raw or not e.complete:
                continue
            procs = frozenset(
                rs.split_callback_name(rs.unescape(value).strip())[1].casefold()
                for name, value, _o in e.attrs
                if rs.is_callback_attribute(name) and value.strip()
            )
            out.append(_Control(rs.unescape(raw).rsplit(":", 1)[-1], rs.local_name(e.name), procs, e.start, e.end, part.path))
    return out


def _find_controls(out: Earlier, src: _Project, tgt: _Project, suffix: str) -> None:
    """The copy of a control runs the copy of what the control runs; that of a group or menu
    holds the copy of something in it."""
    here = _controls(tgt.draft)
    copies: dict[str, set[str]] = {}  # source procedure -> its names in the copies
    for (_module, name), copy in out.names.items():
        copies.setdefault(name, set()).add(copy.casefold())
    taken: set[tuple[str, int]] = set()
    pairs: dict[tuple[str, int], _Control] = {}
    source = _controls(src.draft)

    def take(control: _Control, found: list[_Control]) -> None:
        free = [c for c in found if (c.part, c.start) not in taken]
        named = [c for c in free if _named_after(c.id.casefold(), control.id.casefold(), suffix)]
        exact = [c for c in named if c.id.casefold() != control.id.casefold()]  # renamed: a copy for sure
        chosen = exact[-1:] or named[-1:] or (free if len(free) == 1 else [])
        if chosen:
            taken.add((chosen[0].part, chosen[0].start))
            pairs[(control.part, control.start)] = chosen[0]
            out.ids.setdefault(control.id, chosen[0].id)

    for control in source:
        expected = set().union(*(copies.get(p, set()) for p in control.procs)) if control.procs else set()
        if expected:
            take(control, [c for c in here if c.local == control.local and c.procs & expected])
    for control in sorted(source, key=lambda c: c.end - c.start):
        if (control.part, control.start) in pairs or control.procs:
            continue
        inside = [
            pairs[(c.part, c.start)] for c in source
            if (c.part, c.start) in pairs and c.part == control.part and control.start < c.start and c.end <= control.end
        ]
        found = [
            c for c in here
            if c.local == control.local
            and _named_after(c.id.casefold(), control.id.casefold(), suffix)
            and any(c.part == i.part and c.start < i.start and i.end <= c.end for i in inside)
        ]
        if found:
            take(control, found)
    # The rest inside a copied group or menu: separators, buttons that run nothing here.
    for control in source:
        if (control.part, control.start) in pairs:
            continue
        around = [
            pairs[(c.part, c.start)] for c in source
            if (c.part, c.start) in pairs and c.part == control.part and c.start < control.start and control.end <= c.end
        ]
        found = [
            c for c in here
            if c.local == control.local
            and _named_after(c.id.casefold(), control.id.casefold(), suffix)
            and any(c.part == a.part and a.start < c.start and c.end <= a.end for a in around)
        ]
        if found:
            take(control, found)
