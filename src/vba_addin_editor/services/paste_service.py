"""Paste Macro: put a whole module written elsewhere (an LLM, a Notion page) into the add-in.

``plan_paste`` reads the clipboard text: which modules and UserForms it holds,
which macro a button should run, and which module of the add-in holds an earlier
version. ``apply_paste`` makes the edit on a draft (the real one, or a clone for
``problems``). Nothing here touches Tk or the clipboard.
"""

from __future__ import annotations

import difflib
import hashlib
import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from vba_addin_editor.adapters.source_codec import split_attribute_header
from vba_addin_editor.domain.document import (
    DocumentDraft,
    ModuleDisplayKind,
    ModuleDraft,
    clone_draft,
    new_module_id,
)
from vba_addin_editor.platform.paths import appdata_root
from vba_addin_editor.platform.session_store import write_json_atomic
from vba_addin_editor.services import form_service as fs
from vba_addin_editor.services import icon_service
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.services.port_service import (
    _is_op,
    _lex,
    _Module,
    _module_kind,
    _parsed,
    _Project,
    _segments,
    _Tok,
    _word,
)
from vba_addin_editor.services.validation_service import VBA_RESERVED, validate_module_name

STANDARD, CLASS, FORM = "standard", "class", "form"
CALLBACK_SUFFIX = "_RibbonCallback"
_MAX_LISTED = 4


class PasteError(ValueError):
    """The text cannot be pasted as a macro; the message is for the user."""


@dataclass(frozen=True)
class Hints:
    """What ``' Button: ...`` comments at the top of the code ask for."""

    button: str = ""
    tab: str = ""
    group: str = ""
    icon: str = ""
    size: str = ""
    tip: str = ""
    module: str = ""


NO_HINTS = Hints()


@dataclass(frozen=True)
class Piece:
    """One module or UserForm found in the pasted text."""

    kind: str  # STANDARD | CLASS | FORM
    code: str
    name: str  # suggested name for a new module: valid and free
    main: str = ""  # the macro a button should run
    callback: str = ""  # its ribbon callback, when the code has one
    hints: Hints = NO_HINTS
    target_id: str | None = None  # the module holding an earlier version

    @property
    def title(self) -> str:
        return self.main or self.name


@dataclass(frozen=True)
class Plan:
    pieces: tuple[Piece, ...]


@dataclass(frozen=True)
class Choice:
    """Where one piece goes."""

    piece: Piece
    target_id: str | None  # None: a new module called ``name``
    name: str
    keep: bool = True  # keep what only the target has


@dataclass(frozen=True)
class Place:
    """Where a new button can go: a group or menu, or one made for it."""

    display: str
    container: rs.RibbonContainer | None = None  # None: the file has no ribbon yet
    new_group: bool = False
    new_tab: bool = False


@dataclass(frozen=True)
class ButtonChoice:
    label: str
    place: Place
    group_label: str = ""
    tab_label: str = ""
    image_mso: str = ""
    size: str = "large"
    tip: str = ""
    icon: icon_service.IconImage | None = None


@dataclass
class Applied:
    module_ids: list[str] = field(default_factory=list)
    part_path: str = ""  # of the new button
    offset: int = 0
    length: int = 0
    icon_problem: str = ""


# -- reading the text ------------------------------------------------------------------

_FENCE_RE = re.compile(r"^[ \t]*```[^\n]*\n(.*?)(?:^[ \t]*```[ \t]*$|\Z)", re.MULTILINE | re.DOTALL)
_HEADING_RE = re.compile(r"^[ \t]*(?:#{1,6}[ \t]+|\*\*)(.+?)(?:\*\*)?[ \t]*$", re.MULTILINE)
_FORM_HEADING_RE = re.compile(r"([A-Za-z]\w*)\W*\(\s*user\s*form\s*\)", re.IGNORECASE)
_VB_NAME_RE = re.compile(r'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"', re.IGNORECASE | re.MULTILINE)
_HINT_RE = re.compile(
    r"^[ \t]*'[ \t]*(Button|Tab|Group|Icon|Size|Tip|Module|UserForm)[ \t]*:[ \t]*(\S.*?)[ \t]*$",
    re.IGNORECASE | re.MULTILINE,
)
_IMAGE_RE = re.compile(r"^[A-Za-z]\w*$")
_CONTROL_EVENTS = ("_click", "_dblclick", "_change", "_exit", "_afterupdate", "_keydown", "_keypress")
_FORM_NAME_RE = re.compile(r"^(?:frm|uf|userform)\w+$|^\w+form$", re.IGNORECASE)


def module_kind(module: ModuleDraft) -> str:
    """STANDARD, CLASS, FORM, or "document"."""
    return _module_kind(module)


def clean(text: str) -> str:
    """Clipboard text as VBA source: LF, no invisible characters a web page adds."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x00", "")
    text = re.sub("[\u200b\u200c\u200d\u2060\ufeff]", "", text)
    if "\u00a0" in text:
        # A no-break space between words is a syntax error; inside a string it may be meant.
        text = text.replace("\u00a0", " ") if '"' not in text else _spaces_outside_strings(text)
    return text


def _spaces_outside_strings(text: str) -> str:
    kept = [(t.start, t.end) for t in _lex(text) if t.kind == "str"]
    out, at = [], 0
    for start, end in kept:
        out.append(text[at:start].replace("\u00a0", " "))
        out.append(text[start:end])
        at = end
    out.append(text[at:].replace("\u00a0", " "))
    return "".join(out)


def _blocks(text: str) -> list[tuple[str, str]]:
    """(heading above it, code) for each code block of a copied page; else the text itself."""
    found: list[tuple[str, str]] = []
    at = 0
    for match in _FENCE_RE.finditer(text):
        headings = _HEADING_RE.findall(text[at : match.start()])
        found.append((headings[-1] if headings else "", match.group(1)))
        at = match.end()
    return found or [("", text)]


def _module(name: str, kind: str, body: str) -> _Module:
    """The structure of code that is not in a draft yet."""
    draft = ModuleDraft(
        id="", origin_name=None, current_name=name, body=body, kind="", pyopenvba_kind="",
        is_new=True, is_deleted=False, destructive_ops_safe=True,
    )
    return _Module(name, kind, draft, body, *_parsed(body))


def _procedures(mod: _Module) -> list[tuple[str, str, bool]]:
    """(name, signature, public) of each procedure, in order."""
    return [
        (name.name, item.signature, name.public)
        for item in mod.items
        if item.kind == "proc"
        for name in item.names.values()
        if name.what == "proc"
    ]


def _hints(code: str, first_proc: int) -> tuple[Hints, str]:
    values: dict[str, str] = {}
    for match in _HINT_RE.finditer(code):
        if match.start() < first_proc:
            values.setdefault(match.group(1).casefold(), match.group(2))
    group, tab = values.get("group", ""), values.get("tab", "")
    parts = [p.strip() for p in re.split(r"[>›]", group) if p.strip()]
    if len(parts) > 1:
        tab, group = tab or parts[0], parts[-1]
    image = values.get("icon", "")
    size = values.get("size", "").casefold()
    hints = Hints(
        button=values.get("button", ""),
        tab=tab,
        group=group,
        icon=image if _IMAGE_RE.match(image) else "",
        size={"large": "large", "small": "normal", "normal": "normal"}.get(size, ""),
        tip=values.get("tip", ""),
        module=values.get("module", ""),
    )
    return hints, values.get("userform", "")


def _kind_of(header: str, mod: _Module, heading: str) -> str:
    names = [name.casefold() for name, *_ in _procedures(mod)]
    in_comment = any(m.group(1).casefold() == "userform" for m in _HINT_RE.finditer(mod.body))
    if in_comment or _FORM_HEADING_RE.search(heading) or any(n.startswith("userform_") for n in names):
        return FORM
    if any(n.startswith(("workbook_", "worksheet_")) for n in names):
        raise PasteError(
            "This is code for ThisWorkbook or for a worksheet (it has "
            f"{next(n for n, *_ in _procedures(mod) if n.casefold().startswith(('workbook_', 'worksheet_')))}"
            "). Open that module in the Code view and paste it there."
        )
    words = {_word(t) for item in mod.items if item.kind != "proc" for t in _tokens(mod, item)}
    if (
        "VERSION " in header
        or "class_initialize" in names
        or "class_terminate" in names
        or words & {"withevents", "implements"}
        or any(n.what == "event" for item in mod.items for n in item.names.values())
    ):
        return CLASS
    if any(_word(t) == "me" and not _is_op(mod.toks[k - 1] if k else None, ".") for k, t in enumerate(mod.toks)):
        # Only a form or a class can say Me; a form has the events of its controls.
        return FORM if any(n.endswith(_CONTROL_EVENTS) for n in names) else CLASS
    return STANDARD


def _tokens(mod: _Module, item) -> list[_Tok]:
    return [mod.toks[k] for k in mod.token_range(item.start, item.end)]


def _main_and_callback(mod: _Module) -> tuple[str, str]:
    """The macro of a module, and the ribbon callback that runs it (either may be "")."""
    procs = _procedures(mod)
    names = {name.casefold(): name for name, *_ in procs}
    calls: dict[str, list[str]] = {}
    for item in mod.items:
        if item.kind == "proc":
            own = next(iter(item.names))
            found = [t.text.casefold() for t in _tokens(mod, item) if t.kind == "id"]
            calls[own] = [names[c] for c in dict.fromkeys(found) if c in names and c != own]
    subs = [
        (name, signature) for name, signature, public in procs
        if public and re.search(r"\bsub\b", signature, re.IGNORECASE)
    ]
    callback = next((n for n, s in subs if rs.is_ribbon_ready(s)), "")
    if callback:
        # A callback that only calls one macro stands for it.
        item = mod.by_name[callback.casefold()][0]
        lines = [x for x in mod.body[item.code_start : item.end].split("\n") if x.strip()]
        called = calls.get(callback.casefold(), [])
        return (called[0] if len(called) == 1 and len(lines) <= 5 else callback), callback
    plain = [n for n, s in subs if not rs.takes_arguments(s)]
    used = {c.casefold() for found in calls.values() for c in found}
    return next((n for n in plain if n.casefold() not in used), plain[0] if plain else ""), ""


def _free_name(draft: DocumentDraft, wanted: str, taken: set[str], fallback: str) -> str:
    stem = re.sub(r"\W", "", wanted, flags=re.ASCII)
    if not re.match(r"[A-Za-z]", stem) or stem.casefold() in VBA_RESERVED:
        stem = fallback
    stem = stem[:28]
    n, name = 2, stem
    while name.casefold() in taken or validate_module_name(name, draft):
        name, n = f"{stem}{n}", n + 1
    return name


def _wanted_forms(mods: list[_Module], known: set[str]) -> list[str]:
    """UserForms this code shows or loads that are not among ``known`` (casefolded)."""
    found: dict[str, str] = {}
    for mod in mods:
        for k, tok in enumerate(mod.toks):
            if tok.kind != "id" or tok.text.casefold() in known or not _FORM_NAME_RE.match(tok.text):
                continue
            before = _word(mod.toks[k - 1]) if k else ""
            after = mod.toks[k + 1 : k + 3]
            shows = len(after) == 2 and _is_op(after[0], ".")
            if before in ("as", "new", "load", "unload", "with") or shows:
                found.setdefault(tok.text.casefold(), tok.text)
    # A variable is not a form.
    declared = {name for mod in mods for name in _declared(mod)}
    return [name for key, name in found.items() if key not in declared]


def _same_macro(draft: DocumentDraft, piece_mod: _Module, kind: str, main: str, callback: str) -> str | None:
    """The module of ``draft`` that holds an earlier version of this code."""
    own = {n.casefold() for n, *_ in _procedures(piece_mod)}
    if kind == FORM:
        own = {n for n in own if not n.startswith("userform_")}
    keys = {n.casefold() for n in (main, callback) if n}
    best: tuple[int, int, str] | None = None
    for module in draft.modules:
        if module.is_deleted or _module_kind(module) != kind:
            continue
        names = set(_parsed(module.body)[3])
        shared = len(own & names)
        procedures = {n.casefold() for n, *_ in _procedures(_module("", kind, module.body))}
        sure = bool(own) and (bool(keys & names) if kind == STANDARD else own == procedures)
        if sure or (shared >= 2 and shared >= 0.6 * len(own)):
            rank = (int(sure), shared, module.id)
            if best is None or rank[:2] > best[:2]:
                best = rank
    return best[2] if best else None


def plan_paste(draft: DocumentDraft, text: str) -> Plan:
    """What the pasted ``text`` holds and where it belongs. Raises PasteError."""
    text = clean(text)
    if not text.strip():
        raise PasteError("The clipboard has no text. Copy the macro's code first.")
    raw: list[tuple[str, str, str, str, _Module]] = []  # kind, code, heading, VB_Name, model
    for heading, block in _blocks(text):
        header, body = split_attribute_header(block.lstrip("\n"))
        body = body.strip("\n").rstrip() + "\n"
        mod = _module("", STANDARD, body)
        if not any(item.names for item in mod.items) or not any(
            item.kind == "proc" or _word(_tokens(mod, item)[0]) in _DECLARES for item in mod.items if item.names
        ):
            continue  # ribbon XML, plain text, an example formula
        problem = _cut_off(body)
        if problem:
            raise PasteError(problem)
        named = _VB_NAME_RE.search(header)
        raw.append((_kind_of(header, mod, heading), body, heading, named.group(1) if named else "", mod))
    if not raw:
        raise PasteError(
            "The clipboard has no VBA code. Copy the whole code block of the macro, then try again."
        )

    modules = {m.current_name.casefold(): m for m in draft.modules if not m.is_deleted}
    wanted = _wanted_forms([r[4] for r in raw], set(modules))
    if any(r[0] == FORM for r in raw):
        project = _Project(draft)
        wanted += [n for n in _wanted_forms(list(project.modules.values()), set(modules)) if n not in wanted]

    pieces: list[Piece] = []
    taken: set[str] = set()
    for kind, body, heading, vb_name, mod in raw:
        first = next((i.code_start for i in mod.items if i.kind == "proc"), len(body))
        hints, form_hint = _hints(body, first)
        main = callback = ""
        if kind == STANDARD:
            main, callback = _main_and_callback(mod)
        target = _same_macro(draft, mod, kind, main, callback)
        if kind == FORM:
            in_heading = _FORM_HEADING_RE.search(heading)
            name = form_hint or (in_heading.group(1) if in_heading else "") or vb_name
            known = modules.get(name.casefold())
            if known is not None and draft.is_form(known):
                target = known.id
            elif name:
                target = None
            if not name:
                name = next((n for n in wanted if n.casefold() not in taken), "")
            name = _free_name(draft, name, taken, fs.default_form_name(draft))
        elif kind == CLASS:
            known = modules.get(vb_name.casefold()) if vb_name else None
            if known is not None and _module_kind(known) == CLASS:
                target = known.id
            name = _free_name(draft, hints.module or vb_name, taken, "Class1")
        else:
            generic = re.match(r"module\d*$", vb_name, re.IGNORECASE)
            base = hints.module or ("" if generic else vb_name) or (f"mod{main}" if main else "")
            name = _free_name(draft, base, taken, "Module1")
        taken.add(name.casefold())
        pieces.append(Piece(kind, body, name, main, callback, hints, target))
    # The macro first: it is what the paste is about.
    pieces.sort(key=lambda p: (p.kind != STANDARD, p.kind != CLASS))
    return Plan(tuple(pieces))


_DECLARES = frozenset({"dim", "private", "public", "global", "const", "type", "enum", "declare", "friend", "static"})


# -- structure checks --------------------------------------------------------------------

_PROC_KINDS = ("sub", "function", "property")
_CLOSERS = {"if": "End If", "for": "Next", "do": "Loop", "while": "Wend", "with": "End With", "select": "End Select"}
_OPENER_TEXT = {"if": "If", "for": "For", "do": "Do", "while": "While", "with": "With", "select": "Select Case"}


def _lines(body: str) -> list[tuple[int, list[_Tok]]]:
    """(1-based line number, tokens) of each logical line that has code."""
    out: list[tuple[int, list[_Tok]]] = []
    current: list[_Tok] = []
    line, at = 1, 0
    for tok in _lex(body):
        if tok.kind == "nl":
            if current:
                line += body.count("\n", at, current[0].start)
                at = current[0].start
                out.append((line, current))
            current = []
        else:
            current.append(tok)
    if current:
        out.append((line + body.count("\n", at, current[0].start), current))
    return out


def _proc_name(toks: list[_Tok]) -> str | None:
    """The procedure a logical line starts, or None."""
    k = 0
    while k < len(toks) and _word(toks[k]) in ("public", "private", "friend", "static"):
        k += 1
    kind = _word(toks[k]) if k < len(toks) else ""
    if kind not in _PROC_KINDS:
        return None
    k += 2 if kind == "property" else 1
    return toks[k].text if k < len(toks) and toks[k].kind == "id" else None


def _ends_proc(toks: list[_Tok]) -> bool:
    return any(
        _word(toks[k]) == "end" and _word(toks[k + 1]) in _PROC_KINDS and (k == 0 or _is_op(toks[k - 1], ":"))
        for k in range(len(toks) - 1)
    )


def _cut_off(body: str) -> str | None:
    """Why this is not whole code: a procedure that never ends, or an end without a start."""
    open_name: str | None = None
    depth = 0
    for number, toks in _lines(body):
        if _is_op(toks[0], "#") and len(toks) > 1:
            word = _word(toks[1])
            depth += {"if": 1, "end": -1}.get(word, 0)
            continue
        if depth:
            # #If branches may each hold a procedure's first line; Office picks one.
            name = _proc_name(toks)
            open_name = name if name and not _ends_proc(toks) else None if _ends_proc(toks) else open_name
            continue
        name = _proc_name(toks)
        if name:
            if open_name:
                return (
                    f"{open_name} has no End Sub or End Function: {name} starts on line {number} "
                    "before it ends. Copy the code again, or ask for the whole module."
                )
            open_name = name
        if _ends_proc(toks):
            if open_name is None:
                return (
                    f"The start of the code is missing: line {number} ends a procedure that never "
                    "started. Copy the whole code block and try again."
                )
            open_name = None
    if open_name:
        return (
            f"The code stops in the middle of {open_name}. Copy the whole code block "
            "(or ask for the rest) and try again."
        )
    return None


def _statements(toks: list[_Tok]) -> list[list[_Tok]]:
    """The statements of one logical line; ``Then``/``Else`` start a new one."""
    out: list[list[_Tok]] = [[]]
    for tok in toks:
        if _is_op(tok, ":"):
            out.append([])
            continue
        out[-1].append(tok)
        if _word(tok) in ("then", "else"):
            out.append([])
    return [s for s in out if s]


def block_problems(body: str) -> list[str]:
    """Blocks that do not close (``If`` without ``End If``...): one per procedure at most."""
    problems: list[str] = []
    name: str | None = None
    stack: list[tuple[str, int]] = []
    broken = False

    def note(message: str) -> None:
        nonlocal broken
        if not broken:
            problems.append(f"{name}: {message}")
        broken = True

    for number, toks in _lines(body):
        if _is_op(toks[0], "#") and _word(toks[1] if len(toks) > 1 else None) in ("if", "else", "elseif", "end"):
            broken = True  # branches may open or close blocks for each other: not judged
            continue
        started = _proc_name(toks)
        if started:
            name, stack, broken = started, [], False
            if not _ends_proc(toks):
                continue
        if name is None:
            continue
        for words in _statements(toks):
            first = _word(words[0])
            second = _word(words[1]) if len(words) > 1 else ""
            if first == "end" and second in _PROC_KINDS:
                if stack:
                    kind, line = stack[-1]
                    note(f"{_OPENER_TEXT[kind]} on line {line} has no {_CLOSERS[kind]}.")
                name = None
                break
            if first == "if":
                if _word(toks[-1]) == "then":
                    stack.append(("if", number))
                continue
            closing: list[str] = []
            if first == "end" and second in ("if", "with", "select"):
                closing = [second]
            elif first == "next":
                closing = ["for"] * (1 + sum(_is_op(t, ",") for t in words))
            elif first in ("loop", "wend"):
                closing = ["do" if first == "loop" else "while"]
            elif first in ("for", "do", "while", "with") or (first == "select" and second == "case"):
                stack.append((first, number))
            for kind in closing:
                if stack and stack[-1][0] == kind:
                    stack.pop()
                elif stack:
                    opener, line = stack[-1]
                    note(
                        f"line {number} has {_CLOSERS[kind]}, but {_OPENER_TEXT[opener]} on line {line} "
                        f"is still open ({_CLOSERS[opener]} missing)."
                    )
                    stack = []
                else:
                    note(f"line {number} has {_CLOSERS[kind]} without {_OPENER_TEXT[kind]}.")
    return problems


# -- merging with the earlier version ------------------------------------------------------


def only_in_target(module: ModuleDraft, code: str) -> list[str]:
    """Names of the procedures ``module`` has and ``code`` leaves out."""
    new = _parsed(code)[3]
    return [name for name, *_ in _procedures(_module("", STANDARD, module.body)) if name.casefold() not in new]


def keep_by_default(draft: DocumentDraft, module: ModuleDraft, code: str) -> bool:
    """True when something ``code`` leaves out is still reached: another macro shares the module."""
    left_out = {name.casefold() for name in only_in_target(module, code)}
    if not left_out:
        return False
    public = {n.casefold() for n, _s, p in _procedures(_module("", STANDARD, module.body)) if p}
    if module.pyopenvba_kind == "standard" and left_out & public:
        return True
    if _module_kind(module) == FORM:
        return False
    return bool(_uses(_Project(draft), module.current_name, left_out))


def _uses(project: _Project, module_name: str, names: set[str]) -> dict[str, str]:
    """name -> a module outside ``module_name`` that uses that procedure of it."""
    found: dict[str, str] = {}
    home = module_name.casefold()
    for key, mod in project.modules.items():
        if key == home:
            continue
        for k, tok in enumerate(mod.toks):
            word = tok.text.casefold()
            if tok.kind != "id" or word not in names or word in found:
                continue
            if any(r.item is not None and r.module.name.casefold() == home for r in project.resolve(mod, k)):
                found[word] = mod.name
    return found


def merged_body(module: ModuleDraft, code: str, keep: bool) -> str:
    """``code`` as the module's new body; with ``keep``, also what only the module has."""
    if same_code(module.body, code):
        return module.body
    if not keep or not only_in_target(module, code):
        return code
    new, old = _module("", STANDARD, code), _module("", STANDARD, module.body)
    extra = [i for i in old.items if i.names and not (set(i.names) & set(new.by_name))]
    declarations = [old.body[i.start : i.end].strip("\n") for i in extra if i.kind != "proc"]
    procedures = [old.body[i.start : i.end].strip("\n") for i in extra if i.kind == "proc"]
    first = next((i.start for i in new.items if i.kind == "proc"), len(code))
    head, rest = code[:first].rstrip("\n"), code[first:].strip("\n")
    parts = [head] if head.strip() else []
    if declarations:
        parts.append("\n".join(declarations))
    return "\n\n".join([*parts, rest, *procedures]) + "\n"


def _key(line: str) -> str:
    """A line as VBA sees it: the VBA editor changes spacing and the case of names on its own."""
    return " ".join(line.split()).casefold()


def _normal(text: str) -> str:
    """``text`` without what makes no difference: spacing, case, a leftover ``Attribute VB_Name``."""
    return "\n".join(k for k in map(_key, text.split("\n")) if k and not k.startswith("attribute vb_name"))


def same_code(a: str, b: str) -> bool:
    return _normal(a) == _normal(b)


def diff(old: str, new: str) -> str:
    """Unified diff that leaves out lines which differ only in spacing or case."""
    before, after = old.rstrip("\n").split("\n"), new.rstrip("\n").split("\n")
    matcher = difflib.SequenceMatcher(None, [_key(x) for x in before], [_key(x) for x in after], autojunk=False)
    for i, j, size in matcher.get_matching_blocks():
        before[i : i + size] = after[j : j + size]
    return "\n".join(difflib.unified_diff(before, after, "a", "b", lineterm=""))


# -- ribbon ----------------------------------------------------------------------------------


def _editable_parts(draft: DocumentDraft):
    return [p for p in rs.ribbon_parts(draft) if p.editable]


def existing_button(draft: DocumentDraft, piece: Piece) -> str | None:
    """The label (or id) of a control that already runs this macro."""
    names = {n.casefold() for n in (piece.callback, piece.main, piece.main + CALLBACK_SUFFIX, piece.main + "Callback") if n}
    for part in rs.ribbon_parts(draft):
        for callback in rs.find_callbacks(part.text or "", part.path):
            if callback.attribute == "onAction" and callback.procedure_name.casefold() in names:
                return callback.label or callback.control_id or callback.name
    return None


def can_have_button(piece: Piece) -> bool:
    if piece.kind != STANDARD or not piece.main:
        return False
    if piece.callback:
        return True
    item = _parsed(piece.code)[3].get(piece.main.casefold())
    return bool(item) and not rs.takes_arguments(item[0].signature)


def places(draft: DocumentDraft, hints: Hints = NO_HINTS) -> tuple[list[Place], int]:
    """Where a button can go, and the index of the best one for ``hints``."""
    parts = _editable_parts(draft)
    if not parts:
        return ([] if ss.ribbon_blocker(draft) else [Place("New tab", None, True, True)]), 0
    out: list[Place] = []
    best = 0
    tab, group = hints.tab.casefold(), hints.group.casefold()
    for part in parts:
        text = part.text or ""
        for container in rs.find_containers(text, part.path):
            names = [n.casefold() for n in container.display.split(" › ")]
            if group and names[-1] == group and (not tab or names[0] == tab) and not best:
                best = len(out) + 1
            out.append(Place(container.display, container))
        for tab_box in rs.find_tabs(text, part.path):
            if group and not best and (not tab or tab_box.display.casefold() == tab):
                best = -(len(out) + 1)  # used only when no group matches
            out.append(Place(f"New group on {tab_box.display}", tab_box, True))
        for tabs in rs.find_tab_lists(text, part.path):
            if tab and not best:
                best = -(len(out) + 1)
            out.append(Place("New tab", tabs, True, True))
    if group:
        exact = next(
            (
                k for k, p in enumerate(out)
                if not p.new_group
                and p.display.casefold().split(" › ")[-1] == group
                and (not tab or p.display.casefold().split(" › ")[0] == tab)
            ),
            None,
        )
        if exact is not None:
            return out, exact
    return out, abs(best) - 1 if best else 0


def _add_button(draft: DocumentDraft, piece: Piece, callback: str, choice: ButtonChoice, done: Applied) -> None:
    place = choice.place
    ids = {value for p in rs.ribbon_parts(draft) for value, _o in rs.control_ids(p.text or "")}
    group = choice.group_label.strip() or "Macros"
    if place.container is None:
        part = ss.add_starter_ribbon(draft, ss.StarterRibbonSpec(choice.tab_label.strip() or "Macros", group))
        container = rs.find_containers(part.text or "", part.path)[0]
    else:
        container = place.container
        found = draft.xml_part_by_path(container.part_path)
        if found is None or found.text is None:
            raise PasteError("The ribbon changed. Paste the macro again.")
        part = found
        if place.new_group:
            group_id = rs.unique_control_id(ids, group, "grp")
            block = rs.build_group_xml(control_id=group_id, label=group)
            if place.new_tab:
                tab = choice.tab_label.strip() or "Macros"
                tab_id = rs.unique_control_id(ids | {group_id}, tab, "tab")
                inner = "\n".join("  " + line for line in block.split("\n"))
                block = f'<tab id="{rs.xml_attr(tab_id)}" label="{rs.xml_attr(tab)}">\n{inner}\n</tab>'
            parent = rs.element_by_start(part.text or "", container.open_start)
            if parent is None:
                raise PasteError("The ribbon changed. Paste the macro again.")
            part.text, _at, _n = rs.insert_child(part.text or "", parent, block)
            container = next(c for c in rs.find_containers(part.text, part.path) if c.control_id == group_id)
            ids.add(group_id)
    element = rs.build_button_xml(
        control_id=rs.unique_control_id(ids, piece.main),
        label=choice.label.strip() or rs.suggested_label(piece.main),
        on_action=callback,
        image_mso="" if choice.icon is not None else choice.image_mso.strip(),
        size=choice.size if container.element == "group" else "",
        screentip=choice.label.strip() if choice.tip.strip() else "",
        supertip=choice.tip.strip(),
    )
    part.text, done.offset, done.length = rs.insert_into_container(part.text or "", container, element)
    done.part_path = part.path
    if choice.icon is not None:
        try:
            icon_service.set_custom_icon(draft, part.path, done.offset, choice.icon)
        except icon_service.IconError as exc:
            done.icon_problem = str(exc)


# -- the edit ------------------------------------------------------------------------------


def apply_paste(draft: DocumentDraft, choices: list[Choice], button: ButtonChoice | None = None) -> Applied:
    """Write the pieces (and the button for the first macro that can have one) into ``draft``."""
    done = Applied()
    for choice in choices:
        piece = choice.piece
        code = piece.code
        runs = piece.callback
        wants_button = button is not None and not done.part_path and can_have_button(piece)
        if wants_button and not runs:
            runs = piece.main + CALLBACK_SUFFIX
            code = rs.append_procedure(code, rs.callback_stub(runs, "onAction", "button", calls=piece.main))[0]
        module = draft.module_by_id(choice.target_id) if choice.target_id else None
        if module is not None:
            module.body = merged_body(module, code, choice.keep)
        else:
            problem = validate_module_name(choice.name, draft)
            if problem:
                raise PasteError(problem)
            if piece.kind == FORM:
                module = fs.add_blank_form(draft, choice.name)
                module.body = code
            else:
                module = _new_module(choice.name, code, piece.kind == STANDARD)
                draft.modules.append(module)
        done.module_ids.append(module.id)
        if wants_button and button is not None:
            _add_button(draft, piece, runs, button, done)
    return done


def _new_module(name: str, body: str, standard: bool) -> ModuleDraft:
    return ModuleDraft(
        id=new_module_id(),
        origin_name=None,
        current_name=name,
        body=body,
        kind=ModuleDisplayKind.STANDARD if standard else ModuleDisplayKind.CLASS,
        pyopenvba_kind="standard" if standard else "other",
        is_new=True,
        is_deleted=False,
        destructive_ops_safe=True,
        can_delete=True,
        can_rename=True,
        project_item_kind="standard" if standard else "class",
    )


# -- what may go wrong ------------------------------------------------------------------------


def problems(draft: DocumentDraft, choices: list[Choice], button: ButtonChoice | None = None) -> list[str]:
    """What the user should know before this paste, in plain words. ``draft`` is not changed."""
    after = clone_draft(draft)
    done = apply_paste(after, choices, button)
    out: list[str] = []
    for module_id in done.module_ids:
        module = after.module_by_id(module_id)
        if module is not None:
            out += block_problems(module.body)
            out += _declared_twice(module)
            out += _not_encodable(after, module)
    before_project, after_project = _Project(draft), _Project(after)
    out += _lost(draft, before_project, after_project, choices)
    out += _ambiguous(after, after_project, done.module_ids)
    out += _missing(after, after_project, done.module_ids)
    old = {issue.key for issue in rs.check_ribbon(draft)}
    out += [i.message for i in rs.check_ribbon(after) if i.key not in old]
    return list(dict.fromkeys(out))


def _listed(names: list[str]) -> str:
    if len(names) > _MAX_LISTED:
        return ", ".join(names[:_MAX_LISTED]) + f" and {len(names) - _MAX_LISTED} more"
    return ", ".join(names)


def _declared_twice(module: ModuleDraft) -> list[str]:
    mod = _module(module.current_name, _module_kind(module), module.body)
    out = []
    for items in mod.by_name.values():
        plain = [
            i for i in items
            if not _is_op(_tokens(mod, i)[0], "#") and not re.search(r"\bproperty\b", i.signature, re.IGNORECASE)
        ]
        names = [i.names[next(k for k in i.names if i in mod.by_name[k])] for i in plain]
        if len(plain) > 1 and all(n.what != "member" for n in names):
            key = next(k for k, v in mod.by_name.items() if v is items)
            out.append(f"{plain[0].names[key].name} is declared {len(plain)} times in {module.current_name}.")
    return out


def _not_encodable(draft: DocumentDraft, module: ModuleDraft) -> list[str]:
    bad: dict[str, int] = {}
    for number, line in enumerate(module.body.split("\n"), 1):
        for char in line:
            if ord(char) > 127 and char not in bad:
                try:
                    char.encode(f"cp{draft.baseline.code_page}")
                except UnicodeEncodeError:
                    bad[char] = number
                except LookupError:
                    return []
    if not bad:
        return []
    where = _listed([f"{char} (line {number})" for char, number in bad.items()])
    return [f"VBA cannot store these characters in {module.current_name}: {where}. Replace them before saving."]


def _lost(draft: DocumentDraft, before: _Project, after: _Project, choices: list[Choice]) -> list[str]:
    """Procedures other modules use that the new version no longer has, or made Private."""
    out = []
    for choice in choices:
        module = draft.module_by_id(choice.target_id) if choice.target_id else None
        if module is None or _module_kind(module) != STANDARD:
            continue
        home = module.current_name.casefold()
        old = before.modules[home]
        public = {n.casefold(): n for n, _s, p in _procedures(old) if p}
        now = {n.casefold() for n, _s, p in _procedures(after.modules[home]) if p}
        gone = {key for key in public if key not in now}
        for key, user in _uses(before, module.current_name, gone).items():
            here = key in after.modules[home].by_name
            why = "is now Private" if here else "is no longer in the new version"
            if key not in after.public:
                out.append(f"{public[key]} {why}, but {user} uses it.")
    return out


def _ambiguous(draft: DocumentDraft, project: _Project, module_ids: list[str]) -> list[str]:
    out = []
    pasted = {m.current_name.casefold() for m in draft.modules if m.id in module_ids}
    for key, found in project.public.items():
        homes = {mod.name for mod, item in found if item.names[key].what == "proc"}
        ours = [h for h in homes if h.casefold() in pasted]
        if ours and len(homes) > 1:
            name = found[0][1].names[key].name
            other = next(h for h in sorted(homes) if h != ours[0])
            out.append(f"{name} is also in {other}, so Office cannot tell which one to run.")
    return out


def _declared(mod: _Module) -> set[str]:
    """Casefolded names of the variables, constants and arguments ``mod`` declares or assigns."""
    names: set[str] = set()
    for _number, toks in _lines(mod.body):
        if _proc_name(toks):
            inside = False
            for k, tok in enumerate(toks):
                if _is_op(tok, "("):
                    inside = True
                elif inside and tok.kind == "id" and _word(toks[k - 1]) != "as":
                    names.add(tok.text.casefold())  # ByVal and the like too: no procedure has that name
        for words in _statements(toks):
            k = 0
            while k < len(words) and _word(words[k]) in (
                "dim", "static", "const", "private", "public", "global", "redim", "preserve", "withevents", "set", "let",
                "for", "each",
            ):
                k += 1
            if k and _proc_name(toks) is None:
                for segment in _segments(words[k:]):
                    if segment[0].kind == "id":
                        names.add(segment[0].text.casefold())
            elif not k and len(words) > 1 and words[0].kind == "id" and _is_op(words[1], "="):
                names.add(words[0].text.casefold())
    return names


def _missing(draft: DocumentDraft, project: _Project, module_ids: list[str]) -> list[str]:
    """Procedures and UserForms the pasted code uses that the add-in does not have."""
    calls: dict[str, str] = {}
    mods = [project.modules[m.current_name.casefold()] for m in draft.modules if m.id in module_ids]
    for mod in mods:
        if mod.kind == FORM:
            continue  # its controls and its own members (Hide, Repaint) are not in the code
        declared = _declared(mod)
        index = {tok.start: k for k, tok in enumerate(mod.toks)}
        inside = False  # outside procedures nothing is called (Type and Enum members look like calls)
        for _number, toks in _lines(mod.body):
            if _proc_name(toks):
                inside = not _ends_proc(toks)
                continue
            inside = inside and not _ends_proc(toks)
            if not inside or _is_op(toks[0], "#") or _word(toks[0]) == "attribute":
                continue
            found: list[_Tok] = []
            for position, words in enumerate(_statements(toks)):
                label = position == 0 and len(words) == 1 and len(toks) > 1 and _is_op(toks[1], ":")
                first = 1 if _word(words[0]) == "call" and len(words) > 1 else 0
                follow = words[first + 1] if len(words) > first + 1 else None
                called = follow is None or follow.kind in ("id", "str", "num") or _is_op(follow, "-")
                if called and not label and words[first].kind == "id" and (first or _word(words[0]) not in _STATEMENTS):
                    found.append(words[first])
                for k in range(1, len(words) - 1):
                    if words[k].kind == "id" and _is_op(words[k + 1], "(") and not (
                        _is_op(words[k - 1], ".") or _is_op(words[k - 1], "!") or _word(words[k - 1]) in ("as", "new")
                    ):
                        found.append(words[k])
            for tok in found:
                key = tok.text.casefold()
                if key in declared or key in _KNOWN or key in VBA_RESERVED or key in calls:
                    continue
                if not project.resolve(mod, index[tok.start]):
                    calls[key] = tok.text
    out = []
    if calls:
        names = list(calls.values())
        verb = "is" if len(names) == 1 else "are"
        out.append(f"{_listed(names)} {verb} used here but not found in this add-in. Check that the code is complete.")
    forms = _wanted_forms(mods, set(project.modules))
    if forms:
        verb = "is" if len(forms) == 1 else "are"
        out.append(f"{_listed(forms)} {verb} not in this add-in yet. Paste the UserForm's code next.")
    return out


_STATEMENTS = frozenset(
    re.split(r"\s+", """if else elseif end for next do loop while wend with select case exit goto gosub return on resume dim redim static
    const set let get put open close print write input line name kill mkdir rmdir chdir chdrive filecopy setattr erase
    error stop option declare type enum private public global friend implements event raiseevent lset rset mid seek lock
    unlock width reset load unload beep randomize appactivate sendkeys savesetting deletesetting date time attribute
    debug me call each to step until rem""")
)
_KNOWN = frozenset(
    re.split(r"\s+", """abs array asc ascb ascw atn beep callbyname cbool cbyte ccur cdate cdbl cdec choose chr chrb chrw chr$ cint clng
    clnglng clngptr command conversion cos createobject csng cstr curdir cvar cverr date dateadd datediff datepart
    dateserial datevalue day ddb dir doevents environ eof error exp fileattr filedatetime filelen filter fix format
    formatcurrency formatdatetime formatnumber formatpercent freefile fv getallsettings getattr getobject getsetting hex
    hour iif imestatus input inputb inputbox instr instrb instrrev int ipmt irr isarray isdate isempty iserror ismissing
    isnull isnumeric isobject join lbound lcase left leftb len lenb loadpicture loc lof log ltrim macid macscript mid
    midb minute mirr month monthname msgbox now nper npv objptr oct partition pmt ppmt pv qbcolor randomize rate replace
    rgb right rightb rnd round rtrim second seek sgn shell sin sln space spc split sqr str strcomp strconv string
    strptr strreverse switch syd tab tan time timer timeserial timevalue trim typename ubound ucase val varptr vartype
    weekday weekdayname year savesetting deletesetting appactivate sendkeys debug err
    activecell activechart activesheet activewindow activeworkbook addins application calculate cells charts columns
    commandbars evaluate intersect names range rows run selection sheets union windows workbooks worksheetfunction
    worksheets thisworkbook executeexcel4macro inches centimeterstopoints inputbox goto undo wait ontime onkey
    activepresentation presentations slideshowwindows vbproject vbe
    addressof typeof byval byref not and or xor eqv imp mod is like new to step""")
)


# -- what was pasted before ----------------------------------------------------------------------


def digest(body: str) -> str:
    return hashlib.sha256(_normal(body).encode("utf-8")).hexdigest()


def _log_path() -> Path:
    return appdata_root() / "pastes.json"


def _load_log() -> dict[str, list[str]]:
    try:
        data = json.loads(_log_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    if not isinstance(data, dict):
        return {}
    return {k: [str(x) for x in v] for k, v in data.items() if isinstance(v, list)}


def _log_key(path: Path, module_name: str) -> str:
    return f"{str(path).casefold()}|{module_name.casefold()}"


def remember(path: Path, versions: list[tuple[str, list[str]]]) -> None:
    """Note the module versions a paste replaced and made: (module name, bodies)."""
    log = _load_log()
    for name, bodies in versions:
        key = _log_key(path, name)
        log[key] = list(dict.fromkeys([*log.get(key, []), *(digest(b) for b in bodies)]))[-20:]
    try:
        write_json_atomic(_log_path(), dict(list(log.items())[-1000:]))
    except OSError:
        pass  # only a later warning depends on it


def changed_since_paste(path: Path, module: ModuleDraft) -> bool:
    """True when ``module`` was pasted before and edited here since: its source does not know."""
    known = _load_log().get(_log_key(path, module.current_name))
    return bool(known) and digest(module.body) not in known
