"""Port a ribbon control and the VBA behind it from one add-in into another.

The control (a button, toggle, menu, group, ...) is copied from a source
add-in's customUI into the open (target) add-in, together with every piece of
VBA it needs: its callbacks, the procedures they call, module-level
declarations (constants, variables, Declare statements, Types, Enums) and
whole class modules, followed transitively.

Both add-ins may be loaded in Office at the same time, so the copy must not
clash with the target or with the add-in it came from:

* ribbon callbacks, and procedures run by name (``Application.Run``,
  ``OnTime``, ``OnKey`` ...), always get a new name (``<name><suffix>``), so
  no macro name is shared between the two add-ins;
* other public names, module names and control ids are renamed only when the
  target already uses them;
* every reference in the copied code and XML follows the renames, including
  control ids in strings (``InvalidateControl "btnX"``) and macro names in
  strings (``Application.Run "'Source.xlam'!Proc"``);
* code the target already has, identically, is reused instead of duplicated;
* what an earlier export copied is brought up to date where it is
  (``export_links`` finds it): same module, same names, same place on the ribbon;
* a copied ``IRibbonUI`` variable is set from the target's ribbon onLoad
  (a small hook Sub is added, and called from the target's onLoad).

Each source module that contributes code becomes one new module in the target
(class modules are copied whole), so Private names keep their meaning. Pure
logic: nothing here touches Tk, and the target draft is only changed by
``apply_port``.
"""

from __future__ import annotations

import bisect
import dataclasses
import functools
import re
from dataclasses import dataclass, field
from itertools import pairwise
from pathlib import Path
from typing import TYPE_CHECKING

from vba_addin_editor.adapters.source_codec import fresh_designer_header, replace_vb_name
from vba_addin_editor.domain.capabilities import DOCUMENT
from vba_addin_editor.domain.document import (
    DocumentDraft,
    ModuleDisplayKind,
    ModuleDraft,
    clone_draft,
    new_module_id,
)
from vba_addin_editor.domain.file_types import HOST_LABELS
from vba_addin_editor.platform.office_word import AUTO_MACROS as WORD_AUTO_MACROS
from vba_addin_editor.services import export_links as links
from vba_addin_editor.services import icon_service
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import sheet_copy as sc
from vba_addin_editor.services import sheet_parts as sp
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.services.validation_service import VBA_RESERVED, validate_module_name

if TYPE_CHECKING:
    from vba_addin_editor.adapters.pyopenvba_adapter import DeclaredReference

MAX_MODULE_NAME = 31
MAX_IDENTIFIER = 255

# Controls a user can pick to port, and the containers they may sit in.
CONTROL_ELEMENTS = frozenset(
    {
        "button",
        "toggleButton",
        "checkBox",
        "editBox",
        "comboBox",
        "dropDown",
        "gallery",
        "menu",
        "dynamicMenu",
        "splitButton",
        "labelControl",
        "box",
        "buttonGroup",
    }
)
_CONTROL_PARENTS = frozenset({"group", "menu", "box", "buttonGroup"})
_BUTTON_GROUP_CHILDREN = frozenset(
    {"button", "toggleButton", "gallery", "menu", "splitButton", "dynamicMenu", "control"}
)
# Attributes that place a control relative to its old neighbours.
_POSITION_ATTRS = frozenset({"insertAfterMso", "insertBeforeMso", "insertAfterQ", "insertBeforeQ"})
# Words of a statement whose string arguments name a macro to run.
_MACRO_RUNNERS = frozenset(
    {"run", "ontime", "onkey", "onaction", "macrooptions", "onundo", "onrepeat"}
)
# A ribbon callback named in XML a procedure builds (dynamicMenu getContent): onAction="Proc".
# Never after "@": //job[@onAction='Proc'] is an XPath query, not markup.
_XML_CALLBACK_RE = re.compile(
    r"""(?<![\w:@])(?P<attr>on[A-Z]\w*|get[A-Z]\w*|loadImage)\s*=\s*(?P<q>["'])(?P<value>[A-Za-z][\w.]*)(?P=q)"""
)
# The end of a string that the name of a callback is joined to: '<button onAction="' & name.
_CALLBACK_ATTR_END_RE = re.compile(r"""(?<![\w:@])(?:on[A-Z]\w*|get[A-Z]\w*|loadImage)\s*=\s*["']?$""")
# The elements of the menu a dynamicMenu's getContent callback returns. Other markup
# (<batch><job onAction="Proc"/>, loaded with LoadXML) is data, not ribbon XML.
_MENU_ELEMENTS = frozenset({"menu", "item", *rs.MENU_CHILD_ELEMENTS})
# A ribbon element tag in a string: the string is menu markup (what a getContent callback builds).
_MARKUP_RE = re.compile(
    r"</?(?:[A-Za-z_][\w.-]*:)?(?:" + "|".join(sorted(_MENU_ELEMENTS)) + r")(?![\w.:-])"
)
# Any element tag: the attributes after it until the next tag are that element's.
_TAG_START_RE = re.compile(r"</?(?:[A-Za-z_][\w.-]*:)?(?P<name>[A-Za-z_][\w.-]*)")
_GET_CONTENT_RE = re.compile(r"(?<![\w:])getContent\s*=")
_MACRO_STRING_RE = re.compile(
    r"^(?:(?P<book>'[^']*'|[^'!\s\[\]]+)?!)?"
    r"(?:(?P<mod>[A-Za-z][A-Za-z0-9_]*)\.)?(?P<proc>[A-Za-z][A-Za-z0-9_]*)$"
)
_SUFFIX_RE = re.compile(r"^[A-Za-z0-9_]{1,24}$")
# Library references every Office project has; never worth a warning.
_STANDARD_REFERENCES = frozenset(
    {
        "{000204ef-0000-0000-c000-000000000046}",  # VBA
        "{00020430-0000-0000-c000-000000000046}",  # stdole (OLE Automation)
        "{2df8d04c-5bfa-101b-bde5-00aa0044de52}",  # Office
    }
)
# Each host's own object library: built into a file of that host, a reference like
# any other in a file of another host (an Excel add-in that drives PowerPoint).
_HOST_LIBRARIES = {
    "excel": "{00020813-0000-0000-c000-000000000046}",
    "powerpoint": "{91493440-5a91-11cf-8700-00aa0060263b}",
    "word": "{00020905-0000-0000-c000-000000000046}",
}
_MSFORMS_GUID = "{0d452ee1-e08f-101a-852e-02608c4d0bb4}"
_DEF_TYPES = frozenset(
    {
        "int", "lng", "bool", "byte", "cur", "sng", "dbl", "dec", "date", "str", "obj", "var",
        "lnglng", "lngptr",
    }
)
_VISIBILITY = frozenset({"public", "private", "friend", "global"})
_WHAT_LABELS = {
    "proc": "macro",
    "var": "variable",
    "const": "constant",
    "declare": "API declaration",
    "type": "type",
    "enum": "enum",
    "member": "enum member",
    "event": "event",
}


class PortError(ValueError):
    """The port cannot be planned; the message is for the user."""


# -- VBA lexing -----------------------------------------------------------------


@dataclass(frozen=True)
class _Tok:
    kind: str  # id | str | num | op | nl
    text: str  # for str: the decoded value
    start: int
    end: int


_IDENT_RE = re.compile(r"[A-Za-zÀ-￿][A-Za-z0-9_À-￿]*")
_NUMBER_RE = re.compile(r"(?:\d+\.?\d*|\.\d+)(?:[eEdD][+-]?\d+)?[%&!#@^]?")
_RADIX_RE = re.compile(r"&[HhOo][0-9A-Fa-f]+[%&^]?")


def _lex(text: str) -> list[_Tok]:
    """VBA tokens of ``text``; comments, continuations and blanks are dropped.

    Each logical line ends with an ``nl`` token (continued lines do not).
    """
    toks: list[_Tok] = []
    i, n = 0, len(text)

    def statement_start() -> bool:
        return not toks or toks[-1].kind == "nl" or _is_op(toks[-1], ":")

    while i < n:
        c = text[i]
        if c == "\n":
            toks.append(_Tok("nl", "\n", i, i + 1))
            i += 1
            continue
        if c in " \t\r\f\v":
            i += 1
            continue
        if c == "_" and (i == 0 or text[i - 1] in " \t"):
            j = i + 1
            while j < n and text[j] in " \t\r":
                j += 1
            if j >= n or text[j] == "\n":
                i = j + 1  # line continuation: the statement goes on
                continue
        if c == "'":
            while i < n and text[i] != "\n":
                i += 1
            continue
        if c == '"':
            j = i + 1
            value: list[str] = []
            while j < n and text[j] != "\n":
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        value.append('"')
                        j += 2
                        continue
                    break
                value.append(text[j])
                j += 1
            end = j + 1 if j < n and text[j] == '"' else j
            toks.append(_Tok("str", "".join(value), i, end))
            i = end
            continue
        if c == "[":
            j = text.find("]", i)
            line_end = text.find("\n", i)
            if j != -1 and (line_end == -1 or j < line_end):
                toks.append(_Tok("op", text[i : j + 1], i, j + 1))
                i = j + 1
                continue
        match = _IDENT_RE.match(text, i)
        if match:
            word = match.group(0)
            if word.casefold() == "rem" and statement_start():
                while i < n and text[i] != "\n":
                    i += 1
                continue
            toks.append(_Tok("id", word, i, match.end()))
            i = match.end()
            continue
        if c.isdigit() or (c == "." and i + 1 < n and text[i + 1].isdigit()):
            match = _NUMBER_RE.match(text, i)
            if match:
                toks.append(_Tok("num", match.group(0), i, match.end()))
                i = match.end()
                continue
        if c == "&":
            match = _RADIX_RE.match(text, i)
            if match:
                toks.append(_Tok("num", match.group(0), i, match.end()))
                i = match.end()
                continue
        if c == ":" and i + 1 < n and text[i + 1] == "=":
            toks.append(_Tok("op", ":=", i, i + 2))
            i += 2
            continue
        toks.append(_Tok("op", c, i, i + 1))
        i += 1
    return toks


def _is_op(tok: _Tok | None, text: str) -> bool:
    return tok is not None and tok.kind == "op" and tok.text == text


def _word(tok: _Tok | None) -> str:
    return tok.text.casefold() if tok is not None and tok.kind == "id" else ""


def _menu_attribute(text: str, match: re.Match) -> bool:
    """False when the attribute ``match`` found in ``text`` belongs to an element that is not
    in a menu (<job onAction="Proc">); an attribute with no tag before it in ``text`` may be
    one, depending on the markup the string is joined into."""
    owner = None
    for owner in _TAG_START_RE.finditer(text, 0, match.start()):
        pass
    return owner is None or owner.group("name").rpartition(":")[2] in _MENU_ELEMENTS


def _assignment(words: list[_Tok]) -> tuple[str, int] | None:
    """``name = ...`` or ``name(i) = ...`` (an array element): the name (casefolded) and the
    index of the first token after "="."""
    if len(words) < 2 or words[0].kind != "id":
        return None
    j = 1
    if _is_op(words[1], "("):
        depth = 0
        for j in range(1, len(words)):
            if _is_op(words[j], "("):
                depth += 1
            elif _is_op(words[j], ")"):
                depth -= 1
                if depth == 0:
                    break
        else:
            return None
        j += 1
    if j < len(words) and _is_op(words[j], "="):
        return words[0].text.casefold(), j + 1
    return None


# -- module structure ---------------------------------------------------------------


@dataclass
class _Name:
    name: str
    public: bool
    what: str  # proc | var | const | declare | type | enum | member | event


@dataclass
class _Item:
    """One top-level piece of a module: a procedure, a declaration, or a #If block."""

    index: int
    start: int  # body offset, attached comments included
    code_start: int  # start of the first code line
    end: int  # just past the last line
    last_line_start: int
    kind: str = "decl"  # option | decl | proc
    names: dict[str, _Name] = field(default_factory=dict)
    ribbon_vars: list[str] = field(default_factory=list)  # IRibbonUI variables it declares
    signature: str = ""


@dataclass
class _Line:
    start: int
    end: int
    toks: list[_Tok]


def _logical_lines(body: str, toks: list[_Tok]) -> list[_Line]:
    lines: list[_Line] = []
    begin, current = 0, []
    for tok in toks:
        if tok.kind == "nl":
            lines.append(_Line(begin, tok.end, current))
            begin, current = tok.end, []
        else:
            current.append(tok)
    if begin < len(body):
        lines.append(_Line(begin, len(body), current))
    return lines


def _segments(toks: list[_Tok]) -> list[list[_Tok]]:
    """Split a declaration list at its top-level commas."""
    out: list[list[_Tok]] = [[]]
    depth = 0
    for tok in toks:
        if _is_op(tok, "("):
            depth += 1
        elif _is_op(tok, ")"):
            depth -= 1
        elif _is_op(tok, ",") and depth == 0:
            out.append([])
            continue
        out[-1].append(tok)
    return [seg for seg in out if seg]


def _is_ribbon_type(seg: list[_Tok]) -> bool:
    words = [_word(t) for t in seg]
    if "as" not in words:
        return False
    rest = [w for w in words[words.index("as") + 1 :] if w and w != "new"]
    return bool(rest) and rest[-1] == "iribbonui" and (len(rest) == 1 or rest[0] == "office")


def _classify(toks: list[_Tok]) -> tuple[str, ...]:
    """What a top-level logical line is: (kind, *details)."""
    if not toks:
        return ("trivia",)
    if _is_op(toks[0], "#"):
        word = _word(toks[1]) if len(toks) > 1 else ""
        if word == "if":
            return ("pp_if",)
        if word == "end":
            return ("pp_end",)
        if word == "const":
            return ("option",)
        return ("pp_else",)
    words = [_word(t) for t in toks[:6]]
    first = words[0]
    if first == "option" or (first.startswith("def") and first[3:] in _DEF_TYPES):
        return ("option",)
    if first == "attribute":
        return ("attribute",)
    if first == "end" and len(words) > 1:
        if words[1] in ("sub", "function", "property"):
            return ("proc_end",)
        if words[1] in ("type", "enum"):
            return (f"{words[1]}_end",)
    i, vis = 0, ""
    if first in _VISIBILITY:
        i, vis = 1, first
    if words[i : i + 1] == ["static"]:
        i += 1
    kind = words[i] if i < len(words) else ""

    def ident(j: int) -> str | None:
        return toks[j].text if j < len(toks) and toks[j].kind == "id" else None

    if kind in ("sub", "function", "property"):
        name = ident(i + (2 if kind == "property" else 1))
        if name:
            return ("proc_start", name, vis)
    if kind == "declare":
        j = i + 1
        if _word(toks[j] if j < len(toks) else None) == "ptrsafe":
            j += 1
        name = ident(j + 1)
        if name:
            return ("declare", name, vis)
    if kind in ("type", "enum", "event") and ident(i + 1):
        return (f"{kind}_start" if kind != "event" else "event", toks[i + 1].text, vis)
    if kind == "const":
        return ("const", vis, str(i + 1))
    if first == "dim":
        return ("var", "dim", "1")
    if vis:
        return ("var", vis, str(i))
    return ("other",)


def _ends_procedure(toks: list[_Tok]) -> bool:
    """True when a logical line holds ``: End Sub`` (Function, Property) after other statements."""
    return any(
        _is_op(toks[i], ":")
        and _word(toks[i + 1]) == "end"
        and _word(toks[i + 2]) in ("sub", "function", "property")
        for i in range(len(toks) - 2)
    )


def _parse_items(body: str, toks: list[_Tok]) -> list[_Item]:
    items: list[_Item] = []
    cur: _Item | None = None
    pending: list[_Line] = []  # comment lines right above the next item
    depth = 0
    proc_open = False
    block: str | None = None
    block_public = True

    for line in _logical_lines(body, toks):
        cls = _classify(line.toks)
        kind = cls[0]
        if cur is None:
            if kind == "trivia":
                pending = pending + [line] if body[line.start : line.end].strip() else []
                continue
            if kind == "attribute" and re.match(r"\s*Attribute\s+VB_\w+\s*=", body[line.start : line.end], re.IGNORECASE):
                pending = []  # a leftover Attribute VB_Name = "...": it describes the module it is in
                continue
            if kind == "attribute" and items:
                items[-1].end = line.end  # e.g. Attribute gVar.VB_VarHelpID = -1
                items[-1].last_line_start = line.start
                pending = []
                continue
            start = pending[0].start if pending else line.start
            cur = _Item(len(items), start, line.start, line.end, line.start)
            pending = []
            depth, proc_open, block = 0, False, None
        cur.end = line.end
        cur.last_line_start = line.start
        if kind == "pp_if":
            depth += 1
        elif kind == "pp_end":
            depth = max(0, depth - 1)
        elif proc_open:
            if kind == "proc_end" or _ends_procedure(line.toks):
                proc_open = False
        elif block is not None:
            if kind == f"{block}_end":
                block = None
            elif block == "enum" and line.toks and line.toks[0].kind == "id":
                name = line.toks[0].text
                cur.names.setdefault(name.casefold(), _Name(name, block_public, "member"))
        elif kind == "proc_start":
            # Sub X(): ...: End Sub is a whole procedure on one line.
            proc_open = not _ends_procedure(line.toks)
            cur.kind = "proc"
            if not cur.signature:
                cur.signature = _header(body, line)
            cur.names.setdefault(cls[1].casefold(), _Name(cls[1], cls[2] != "private", "proc"))
        elif kind in ("type_start", "enum_start"):
            block = kind.split("_")[0]
            block_public = cls[2] != "private"
            cur.names.setdefault(cls[1].casefold(), _Name(cls[1], block_public, block))
        elif kind in ("declare", "event"):
            public = kind == "event" or cls[2] != "private"
            cur.names.setdefault(cls[1].casefold(), _Name(cls[1], public, kind))
        elif kind in ("const", "var"):
            public = cls[1] in ("public", "global")
            for seg in _segments(line.toks[int(cls[2]) :]):
                if _word(seg[0]) == "withevents":
                    seg = seg[1:]
                if not seg or seg[0].kind != "id":
                    continue
                cur.names.setdefault(seg[0].text.casefold(), _Name(seg[0].text, public, kind))
                if kind == "var" and _is_ribbon_type(seg):
                    cur.ribbon_vars.append(seg[0].text)
        elif kind == "option" and not cur.names and cur.kind == "decl":
            cur.kind = "option"
        if depth == 0 and not proc_open and block is None:
            items.append(cur)
            cur = None
    if cur is not None:
        items.append(cur)
    return items


def _type_member_starts(body: str, toks: list[_Tok]) -> set[int]:
    """Offsets of the member names inside Type ... End Type blocks."""
    found: set[int] = set()
    in_type = False
    for line in _logical_lines(body, toks):
        kind = _classify(line.toks)[0]
        if kind == "type_start":
            in_type = True
        elif kind == "type_end":
            in_type = False
        elif in_type and line.toks and line.toks[0].kind == "id":
            found.add(line.toks[0].start)
    return found


# -- the two projects ---------------------------------------------------------------------


@dataclass
class _Module:
    name: str
    kind: str  # standard | class | document | form
    draft: ModuleDraft
    body: str
    toks: list[_Tok]
    starts: list[int]  # token starts, for bisect
    items: list[_Item]
    by_name: dict[str, list[_Item]]
    type_members: set[int]

    def token_range(self, start: int, end: int) -> range:
        return range(bisect.bisect_left(self.starts, start), bisect.bisect_left(self.starts, end))


def _module_kind(module: ModuleDraft) -> str:
    if module.pyopenvba_kind == "standard":
        return "standard"
    if module.project_item_kind in ("class", "document"):
        return module.project_item_kind
    return "form"


def _model(module: ModuleDraft, body: str | None = None) -> _Module:
    """The structure of ``module``'s code (or of ``body``, an edited version of it)."""
    body = module.body if body is None else body
    return _Module(module.current_name, _module_kind(module), module, body, *_parsed(body))


@functools.lru_cache(maxsize=2048)
def _parsed(body: str) -> tuple:
    """The parts of a ``_Module`` that depend on its code alone; nothing changes them.

    Kept: the export window works a plan out again at every click, over the same modules.
    """
    toks = _lex(body)
    items = _parse_items(body, toks)
    by_name: dict[str, list[_Item]] = {}
    for item in items:
        for key in item.names:
            by_name.setdefault(key, []).append(item)
    return toks, [t.start for t in toks], items, by_name, _type_member_starts(body, toks)


@dataclass(frozen=True)
class _Ref:
    module: _Module
    item: _Item | None  # None: the module itself
    name: str  # casefolded symbol (or module) name


class _Project:
    def __init__(self, draft: DocumentDraft) -> None:
        self.draft = draft
        self.word = draft.baseline.project_name.casefold()
        self.modules: dict[str, _Module] = {
            m.current_name.casefold(): _model(m) for m in draft.modules if not m.is_deleted
        }
        self.public: dict[str, list[tuple[_Module, _Item]]] = {}
        for mod in self.modules.values():
            if mod.kind != "standard":
                continue
            for item in mod.items:
                for key, name in item.names.items():
                    if name.public:
                        self.public.setdefault(key, []).append((mod, item))

    def resolve(self, mod: _Module, k: int) -> list[_Ref]:
        """What identifier token ``k`` of ``mod`` refers to inside this project."""
        toks = mod.toks
        tok = toks[k]
        key = tok.text.casefold()
        if tok.start in mod.type_members:
            return []
        prev = toks[k - 1] if k > 0 else None
        if _is_op(prev, ".") or _is_op(prev, "!"):
            qual = toks[k - 2] if k > 1 else None
            if qual is None or qual.kind != "id":
                return []  # With-block member, or a member of an expression
            if _is_op(toks[k - 3] if k > 2 else None, "."):
                project = toks[k - 4] if k > 3 else None
                if _word(project) != self.word:
                    return []  # obj.Prop.Member
            qmod = self.modules.get(qual.text.casefold())
            if qmod is not None:
                if qmod.kind in ("standard", "document"):
                    return [_Ref(qmod, it, key) for it in qmod.by_name.get(key, [])]
                return []  # a class or form member: the module itself was resolved
            for ref in self.resolve(mod, k - 2):  # Enum.Member
                item = ref.item
                if item is not None and item.names[ref.name].what == "enum" and key in item.names:
                    return [_Ref(ref.module, item, key)]
            return []
        nxt = toks[k + 1] if k + 1 < len(toks) else None
        if _is_op(nxt, ":="):
            return []  # named argument
        own = mod.by_name.get(key)
        if own:
            return [_Ref(mod, it, key) for it in own]
        if key in self.public:
            return [_Ref(m, it, key) for m, it in self.public[key] if m is not mod]
        other = self.modules.get(key)
        if other is not None:
            return [_Ref(other, None, key)]
        return []


def _normalized(text: str) -> str:
    lines = [line.rstrip() for line in text.replace("\r", "").split("\n")]
    return links.without_marker("\n".join(line for line in lines if line).strip()).strip()


def _item_code(mod: _Module, item: _Item) -> str:
    return _normalized(mod.body[item.code_start : item.end])


# -- picking a control ---------------------------------------------------------------------


@dataclass(frozen=True)
class PortableControl:
    part_path: str
    start: int  # offset of the element in the source part
    element: str  # local name
    control_id: str
    label: str
    display: str  # Tab › Group › Control
    callbacks: tuple[str, ...]
    end: int = 0  # just past the element in the source part
    # The built-in containers it sits in, root first: (element, idMso) pairs such as
    # ("ribbon", ""), ("tabs", ""), ("tab", "TabHome"). Empty inside a custom control.
    home: tuple[tuple[str, str], ...] = ()
    builtin: bool = False  # an idMso element (a repurposed command, a hidden group ...)

    @property
    def key(self) -> str:
        return f"{self.part_path}@{self.start}"

    def describe(self) -> str:
        text = f"{self.display}   ({self.element})"
        if self.callbacks:
            text += "   → " + ", ".join(dict.fromkeys(self.callbacks))
        return text


def _local(name: str) -> str:
    return name.rsplit(":", 1)[-1]


def _subtree(elements: list[rs.RibbonElement], top: rs.RibbonElement) -> list[rs.RibbonElement]:
    return [e for e in elements if e.complete and top.start <= e.start and e.end <= top.end]


def _callback_attrs(element: rs.RibbonElement) -> list[tuple[str, str]]:
    return [
        (name, value)
        for name, value, _offset in element.attrs
        if rs.is_callback_attribute(name) and value.strip()
    ]


_TAB_PARENTS = frozenset({"tabs", "tabSet", "backstage"})
_CONTEXT_MENU_CHILDREN = frozenset(rs.MENU_CHILD_ELEMENTS | {"button", "checkBox", "control"})
# Attributes that make a built-in (idMso) element worth copying.
_BUILTIN_TWEAKS = frozenset({"visible", "getVisible", "enabled", "getEnabled"})
# Children whose order the customUI schema fixes, for containers this module creates.
_CHILD_ORDER = {
    "customUI": ("commands", "ribbon", "backstage", "contextMenus"),
    "ribbon": ("officeMenu", "qat", "tabs", "contextualTabs"),
}
# Elements only the 2009 schema (customUI14.xml) has.
_SCHEMA_2009 = frozenset({"backstage", "contextMenus"})


def _home(elements: list[rs.RibbonElement], e: rs.RibbonElement) -> tuple[tuple[str, str], ...] | None:
    """The built-in containers ``e`` sits in, root first; None inside a custom control."""
    chain: list[tuple[str, str]] = []
    current = elements[e.parent] if e.parent >= 0 else None
    while current is not None and current.parent >= 0:  # the root customUI is not part of it
        if current.attr("id") or current.attr("idQ"):
            return None
        chain.append((_local(current.name), rs.unescape(current.attr("idMso") or "")))
        current = elements[current.parent]
    return tuple(reversed(chain))


def portable_controls(draft: DocumentDraft) -> list[PortableControl]:
    """What of ``draft``'s ribbon can be copied: custom tabs, groups and controls, and
    built-in commands it takes over."""
    found: list[PortableControl] = []
    for part in rs.ribbon_parts(draft):
        text = part.text or ""
        elements = rs.element_tree(text)
        for e in elements:
            parent = elements[e.parent] if e.parent >= 0 else None
            if parent is None or not e.complete:
                continue
            local, parent_local = _local(e.name), _local(parent.name)
            sub = _subtree(elements, e)
            callbacks = tuple(
                rs.split_callback_name(rs.unescape(value))[1]
                for element in sub
                for _name, value in _callback_attrs(element)
            )
            home = _home(elements, e)
            if e.attr("id") or e.attr("idQ"):
                is_tab = local == "tab" and parent_local in _TAB_PARENTS
                is_group = local == "group" and parent_local == "tab"
                is_menu_item = parent_local == "contextMenu" and local in _CONTEXT_MENU_CHILDREN
                is_stage_button = local == "button" and parent_local == "backstage"
                is_control = local in CONTROL_ELEMENTS and parent_local in _CONTROL_PARENTS
                if not (is_tab or is_group or is_menu_item or is_stage_button or is_control):
                    continue
                if is_control and not callbacks and not is_menu_item:
                    continue  # comes along with the group around it
                control_id = rs.unescape(e.attr("id") or e.attr("idQ") or "")
                builtin = False
            else:
                mso = e.attr("idMso")
                own = {name for name, _v, _o in e.attrs}
                if (
                    not mso
                    or home is None
                    or not (_callback_attrs(e) or own & _BUILTIN_TWEAKS)
                    or any(x.attr("id") or x.attr("idQ") for x in sub)
                ):
                    continue
                control_id = rs.unescape(mso)
                builtin = True
            found.append(
                PortableControl(
                    part_path=part.path,
                    start=e.start,
                    element=local,
                    control_id=control_id,
                    label=rs.unescape(e.attr("label") or ""),
                    display=rs.element_path(elements, e),
                    callbacks=callbacks,
                    end=e.end,
                    home=home or (),
                    builtin=builtin,
                )
            )
    return found


@dataclass(frozen=True)
class PortTarget:
    container: rs.RibbonContainer
    new_group: bool = False  # container is a tab: the control goes in a new group there
    new_ribbon: bool = False  # the add-in has no ribbon: the copy gives it one
    # Built-in containers from the root down to the place (see PortableControl.home);
    # the ones the ribbon does not have yet are added when the copy is written.
    path: tuple[tuple[str, str], ...] = ()
    exists: bool = True  # False: the place (path) is added by the copy
    new_tab: bool = False  # the control goes in a new tab (and group) of this file's own

    @property
    def element(self) -> str:
        """The element the control will be a direct child of."""
        if self.new_group:
            return "group"
        if self.new_tab:
            return "tab"
        return self.container.element

    def describe(self, show_part: bool = False) -> str:
        where = self.container.display
        if self.new_tab:
            text = "A new tab of this file" + (" (on a new ribbon)" if self.new_ribbon else "")
            if self.new_group:
                text = "A new group on a new tab of this file" + (
                    " (on a new ribbon)" if self.new_ribbon else ""
                )
            return text
        if self.path and (not self.exists or self.container.element not in ("tabs", "tab", "group")):
            text = _describe_path(self.path)
            if not self.exists:
                text += "   (added)"
            if show_part:
                text += f"   [{self.container.part_path.rsplit('/', 1)[-1]}]"
            return text
        if self.new_group:
            text = f"New group on tab {where}"
        elif self.new_ribbon:
            text = "New tab on a new ribbon (this file has none yet)"
        elif self.container.element == "tabs":
            text = "New tab on the ribbon"
        elif self.container.element == "tab":
            text = f"Tab {where}"
        elif self.container.element == "group":
            text = where
        else:
            text = f"{where}   ({self.container.element})"
        if show_part:
            text += f"   [{self.container.part_path.rsplit('/', 1)[-1]}]"
        return text


_PATH_LABELS = {
    "tabs": "Ribbon tabs",
    "tab": "Built-in tab",
    "contextualTabs": "Contextual tabs",
    "tabSet": "Contextual tab set",
    "contextMenus": "Right-click menus",
    "contextMenu": "Right-click menu",
    "commands": "Built-in commands",
    "backstage": "File menu (Backstage)",
    "officeMenu": "Office menu",
    "qat": "Quick Access Toolbar",
}


def _describe_path(path: tuple[tuple[str, str], ...]) -> str:
    name, mso = path[-1]
    label = _PATH_LABELS.get(name, name)
    return f"{label} {mso}" if mso else label


# What each built-in container may hold (the rest as for custom containers).
_ACCEPTS = {
    "tabs": frozenset({"tab"}),
    "tabSet": frozenset({"tab"}),
    "backstage": frozenset({"tab", "button"}),
    "tab": frozenset({"group"}),
    "commands": frozenset({"command"}),
    "contextMenu": _CONTEXT_MENU_CHILDREN,
}


def _accepts(container: str, element: str) -> bool:
    if container in _ACCEPTS:
        return element in _ACCEPTS[container]
    if element in ("tab", "group", "command"):
        return False
    if container == "menu":
        return element in rs.MENU_CHILD_ELEMENTS
    if container == "buttonGroup":
        return element in _BUTTON_GROUP_CHILDREN
    return True


def _find_child(
    elements: list[rs.RibbonElement], parent: rs.RibbonElement, name: str, mso: str
) -> rs.RibbonElement | None:
    for e in elements:
        if e.parent != parent.index or not e.complete or _local(e.name) != name:
            continue
        if rs.unescape(e.attr("idMso") or "") != mso:
            continue
        if not mso and (e.attr("id") or e.attr("idQ")):
            continue
        return e
    return None


def _find_path(text: str, path: tuple[tuple[str, str], ...]) -> rs.RibbonElement | None:
    elements = rs.element_tree(text)
    current = next((e for e in elements if e.parent < 0 and _local(e.name) == "customUI"), None)
    for name, mso in path:
        if current is None:
            return None
        current = _find_child(elements, current, name, mso)
    return current


def _ensure_path(
    text: str, path: tuple[tuple[str, str], ...], part_path: str
) -> tuple[str, rs.RibbonContainer]:
    """``text`` with every container of ``path`` present; and the last one, ready for children."""
    while True:
        elements = rs.element_tree(text)
        current = next((e for e in elements if e.parent < 0 and _local(e.name) == "customUI"), None)
        if current is None:
            raise PortError(f"{part_path} has no customUI element.")
        missing: int | None = None
        for i, (name, mso) in enumerate(path):
            child = _find_child(elements, current, name, mso)
            if child is None:
                missing = i
                break
            current = child
        if missing is None:
            break
        name, mso = path[missing]
        prefix = rs.element_prefix(current.name)
        tag = f"{prefix}:{name}" if prefix else name
        attrs = f' idMso="{rs.xml_attr(mso)}"' if mso else ""
        order = _CHILD_ORDER.get(_local(current.name), ())
        before = None
        if name in order:
            later = set(order[order.index(name) + 1 :])
            before = next(
                (e for e in elements if e.parent == current.index and _local(e.name) in later), None
            )
        text, _offset, _length = rs.insert_child(text, current, f"<{tag}{attrs}></{tag}>", before=before)
    if current.end == current.open_end:  # <tabs/>: open it up
        opening = re.sub(r"\s*/>$", ">", text[current.start : current.open_end])
        text = text[: current.start] + opening + f"</{current.name}>" + text[current.open_end :]
        current = _find_path(text, path)
        assert current is not None
    return text, rs.element_container(text, current, part_path, _describe_path(path) if path else "")


def _home_part(draft: DocumentDraft, home: tuple[tuple[str, str], ...]):
    """The ribbon part a control from ``home`` goes in: customUI14.xml when there is one."""
    parts = [p for p in rs.ribbon_parts(draft) if p.editable and p.text is not None]
    parts.sort(key=lambda p: not p.path.lower().endswith("customui14.xml"))
    for part in parts:
        if part.path.lower().endswith("/customui.xml") and any(n in _SCHEMA_2009 for n, _m in home):
            continue
        return part
    return None


def _home_target(draft: DocumentDraft, control: PortableControl) -> PortTarget | None:
    """The place in ``draft`` that matches where ``control`` sits in its own add-in."""
    home = control.home
    if not home:
        return None
    if ss.ribbon_blocker(draft) is None:
        part_path, text, new_ribbon = ss.RIBBON_PART_PATH, ss.blank_ribbon_xml(), True
    else:
        part = _home_part(draft, home)
        if part is None:
            return None
        part_path, text, new_ribbon = part.path, part.text or "", False
    element = _find_path(text, home)
    if element is not None and element.end != element.open_end:
        container = rs.element_container(text, element, part_path, _describe_path(home))
        if home[-1][0] == "tabs":
            container = dataclasses.replace(container, display="Ribbon tabs")
        return PortTarget(container, new_ribbon=new_ribbon, path=home)
    name, mso = home[-1]
    container = rs.RibbonContainer(
        part_path=part_path,
        element=name,
        control_id=mso,
        display=_describe_path(home),
        close_start=-1,
        indent="",
        child_indent="",
        open_start=-1,
    )
    return PortTarget(container, new_ribbon=new_ribbon, path=home, exists=element is not None)


def port_targets(draft: DocumentDraft, control: PortableControl) -> list[PortTarget]:
    """Where ``control`` can go in ``draft``'s ribbon: the same place first, then the others."""
    targets: list[PortTarget] = []
    home = _home_target(draft, control)
    if home is not None and _accepts(home.element, control.element):
        targets.append(home)
    if control.builtin:
        return targets  # a built-in command or tweak only means something where it was
    no_ribbon = ss.ribbon_blocker(draft) is None
    if no_ribbon:
        if control.element == "tab":
            if not targets:  # a tab of a contextual tab set or the backstage: a ribbon tab here
                tabs = rs.find_tab_lists(ss.blank_ribbon_xml(), ss.RIBBON_PART_PATH)
                targets.append(PortTarget(tabs[0], new_ribbon=True, path=(("ribbon", ""), ("tabs", ""))))
            return targets
        if control.element in CONTROL_ELEMENTS or control.element == "group":
            tabs = rs.find_tab_lists(ss.blank_ribbon_xml(), ss.RIBBON_PART_PATH)
            targets.append(
                PortTarget(
                    tabs[0],
                    new_ribbon=True,
                    path=(("ribbon", ""), ("tabs", "")),
                    new_tab=True,
                    new_group=control.element != "group",
                )
            )
        return targets

    def add(target: PortTarget) -> None:
        same = any(
            t.container.part_path == target.container.part_path
            and t.container.open_start == target.container.open_start
            and t.exists
            and t.new_group == target.new_group
            and not t.new_tab
            for t in targets
        )
        if not same and _accepts(target.element, control.element):
            targets.append(target)

    for part in rs.ribbon_parts(draft):
        if not part.editable:
            continue
        text = part.text or ""
        if control.element == "tab":
            for c in rs.find_tab_lists(text, part.path):
                add(PortTarget(c))
            continue
        tabs = rs.find_tabs(text, part.path)
        if control.element == "group":
            for tab in tabs:
                add(PortTarget(tab))
            continue
        for c in rs.find_containers(text, part.path):
            add(PortTarget(c))
        for tab in tabs:
            add(PortTarget(tab, new_group=True))
    return targets


def default_target(control: PortableControl, targets: list[PortTarget]) -> int:
    """Where ``control`` goes unless the user says.

    The same place it has in its own add-in (a tab among the tabs, a group on the
    same built-in tab, ...) when the target can have it; otherwise controls share
    one new group on the first tab.
    """
    if not targets:
        return -1
    for index, target in enumerate(targets):
        if control.home and target.path == control.home and not target.new_tab:
            return index
    if control.element not in ("tab", "group"):
        for index, target in enumerate(targets):
            if target.new_group:
                return index
    return 0


@dataclass(frozen=True)
class PortableMacro:
    """A procedure of a standard module that can be copied on its own."""

    module: str
    name: str
    signature: str
    ribbon: bool = False  # a ribbon control runs it

    @property
    def display(self) -> str:
        return f"{self.module}.{self.name}"

    def describe(self) -> str:
        return self.display + ("   (ribbon)" if self.ribbon else "")


def portable_macros(draft: DocumentDraft) -> list[PortableMacro]:
    """Procedures of ``draft``'s standard modules, in module order."""
    linked = {
        rs.split_callback_name(entry.callback.name)[1].casefold()
        for entry in rs.ribbon_entries(draft)
    }
    found: list[PortableMacro] = []
    for module in draft.modules:
        if module.is_deleted or _module_kind(module) != "standard":
            continue
        model = _model(module)
        for item in model.items:
            if item.kind != "proc":
                continue
            for key, name in item.names.items():
                if name.what == "proc":
                    found.append(
                        PortableMacro(module.current_name, name.name, item.signature, key in linked)
                    )
    return found


@dataclass(frozen=True)
class PortableModule:
    """A module of a source add-in that can be copied whole."""

    name: str
    kind: str  # standard | class | form

    def describe(self) -> str:
        label = {"standard": "module", "class": "class module"}.get(self.kind, "UserForm")
        return f"{self.name}   ({label})"


def portable_modules(draft: DocumentDraft) -> list[PortableModule]:
    """Standard modules, class modules and UserForms of ``draft`` (not sheets or ThisWorkbook)."""
    out: list[PortableModule] = []
    for module in draft.modules:
        if module.is_deleted:
            continue
        kind = _module_kind(module)
        if kind == "form" and not draft.is_form(module):
            continue
        if kind in ("standard", "class", "form"):
            out.append(PortableModule(module.current_name, kind))
    return out


@dataclass(frozen=True)
class ExportItem:
    """One thing to copy into another file.

    ``control``: a ribbon control, group or tab (with ``where`` it goes);
    ``macro``: one procedure of ``module`` (``procedure``); ``module``: a whole
    standard or class module; ``form``: a whole UserForm. What each needs comes along.
    """

    kind: str  # control | macro | module | form | startup | sheet | names
    control: PortableControl | None = None
    where: PortTarget | None = None
    module: str = ""
    procedure: str = ""

    @staticmethod
    def of_control(control: PortableControl, where: PortTarget | None = None) -> ExportItem:
        """``where`` None: where its earlier copy is, else its default place."""
        return ExportItem("control", control=control, where=where)

    @property
    def key(self) -> str:
        """One word for this thing, the same in every plan (``PortPlan.outcomes``)."""
        if self.control is not None:
            return f"c:{self.control.key}"
        if self.kind == "macro":
            return f"m:{self.module}.{self.procedure}"
        return {"module": "mod:", "form": "f:", "sheet": "w:"}.get(self.kind, "") + self.module or {
            "startup": "s:startup", "names": "n:names"
        }[self.kind]

    @staticmethod
    def of_macro(module: str, procedure: str) -> ExportItem:
        return ExportItem("macro", module=module, procedure=procedure)

    @staticmethod
    def of_module(module: str) -> ExportItem:
        return ExportItem("module", module=module)

    @staticmethod
    def of_form(form: str) -> ExportItem:
        return ExportItem("form", module=form)

    @staticmethod
    def of_startup() -> ExportItem:
        """What runs when the add-in opens and closes: ThisWorkbook's events, Auto_Open ..."""
        return ExportItem("startup")

    @staticmethod
    def of_sheet(name: str) -> ExportItem:
        """A worksheet of an Excel source: its cells, its code module, the names on it."""
        return ExportItem("sheet", module=name)

    @staticmethod
    def of_names() -> ExportItem:
        """Every defined name of an Excel source that can come along."""
        return ExportItem("names")

    def describe(self) -> str:
        if self.control is not None:
            return self.control.describe()
        if self.kind == "startup":
            return "Startup and shutdown code"
        if self.kind == "sheet":
            return f"Worksheet {self.module}"
        if self.kind == "names":
            return "Defined names"
        if self.kind == "macro":
            return f"Macro {self.module}.{self.procedure}"
        if self.kind == "form":
            return f"UserForm {self.module}"
        return f"Module {self.module}"


def default_suffix(target: DocumentDraft) -> str:
    stem = re.sub(r"[^A-Za-z0-9]", "", Path(target.baseline.path).stem)[:20]
    return "_" + (stem or "Ported")


def default_label_suffix(target: DocumentDraft) -> str:
    """What a copied tab's label gets, so the two add-ins' tabs can be told apart."""
    return f" ({Path(target.baseline.path).stem})"


# -- the plan ---------------------------------------------------------------------------------


# What happens to a thing that is copied (PortPlan.outcomes).
NEW, UPDATE, SAME = "new", "update", "same"


@dataclass
class PortPlan:
    draft: DocumentDraft | None  # the target with the port applied; None when blocked
    problems: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    summary: list[str] = field(default_factory=list)
    updates: list[str] = field(default_factory=list)  # what an earlier export copied, brought up to date
    unchanged: list[str] = field(default_factory=list)  # what it copied that is up to date already
    minor: list[str] = field(default_factory=list)  # the warnings that are only good to know
    outcomes: dict[str, str] = field(default_factory=dict)  # ExportItem.key -> NEW | UPDATE | SAME
    sheets: dict[str, str] = field(default_factory=dict)  # source worksheet that comes along -> NEW | ...
    places: dict[str, str] = field(default_factory=dict)  # ExportItem.key of a control -> where its copy is
    renames: list[tuple[str, str, str]] = field(default_factory=list)  # (what, old, new)
    new_module_ids: list[str] = field(default_factory=list)
    changed_module_ids: list[str] = field(default_factory=list)
    part_path: str = ""
    element_offset: int = 0
    element_length: int = 0

    @property
    def ok(self) -> bool:
        return self.draft is not None and not self.problems

    def describe(self) -> str:
        lines: list[str] = []
        if self.problems:
            lines.append("Cannot import:")
            lines += [f"  • {p}" for p in self.problems]
            lines.append("")
        if self.summary:
            lines.append("Adds:")
            lines += [f"  • {s}" for s in self.summary]
            lines.append("")
        if self.updates:
            lines.append("Updates the copy that is already here:")
            lines += [f"  • {s}" for s in self.updates]
            lines.append("")
        if self.unchanged:
            lines.append("Already up to date:")
            lines += [f"  • {s}" for s in self.unchanged]
            lines.append("")
        if self.renames:
            lines.append("Renamed so nothing clashes with this file or the one it came from:")
            lines += [f"  • {what} {old} → {new}" for what, old, new in self.renames]
            lines.append("")
        checks = [w for w in self.warnings if w not in self.minor]
        if checks:
            lines.append("Check after importing:")
            lines += [f"  • {w}" for w in checks]
            lines.append("")
        if self.minor:
            lines.append("Good to know:")
            lines += [f"  • {w}" for w in self.minor]
        return "\n".join(lines).rstrip()


def _blocked(*problems: str) -> PortPlan:
    return PortPlan(draft=None, problems=list(problems))


class _Namer:
    """Hands out names that are unique, case-insensitively, against everything taken."""

    def __init__(self, taken: set[str], suffix: str) -> None:
        self.taken = {t.casefold() for t in taken}
        self.suffix = suffix

    def take(self, name: str) -> None:
        self.taken.add(name.casefold())

    def fresh(
        self,
        name: str,
        *,
        force: bool = False,
        avoid: frozenset[str] | set[str] = frozenset(),
        limit: int = MAX_IDENTIFIER,
        suffix: str | None = None,
    ) -> str:
        """``name`` itself when free (and not ``force``), else ``name<suffix>[n]``."""

        def free(candidate: str) -> bool:
            key = candidate.casefold()
            return key not in self.taken and key not in avoid and key not in VBA_RESERVED

        if not force and free(name):
            self.take(name)
            return name
        base = (name + (self.suffix if suffix is None else suffix))[:limit]
        candidate, n = base, 2
        while not free(candidate) or candidate.casefold() == name.casefold():
            tail = str(n)
            candidate, n = base[: limit - len(tail)] + tail, n + 1
        self.take(candidate)
        return candidate


_reference_cache: dict[tuple[str, int], list[DeclaredReference]] = {}


def _references(draft: DocumentDraft) -> list[DeclaredReference]:
    """The references ``draft``'s file declares (Tools → References), in priority order."""
    from vba_addin_editor.adapters.pyopenvba_adapter import PyOpenVBAAdapter

    fp = draft.baseline.file_fingerprint
    key = (fp.sha256, fp.size)
    if key not in _reference_cache:
        _reference_cache[key] = PyOpenVBAAdapter().declared_references(
            draft.baseline.path, draft.baseline.package_bytes
        )
    return _reference_cache[key]


def plan_port(
    source: DocumentDraft,
    target: DocumentDraft,
    control: PortableControl,
    where: PortTarget,
    *,
    suffix: str,
    group_label: str = "",
    check_references: bool = True,
    label_suffix: str | None = None,
) -> PortPlan:
    """Work out the whole port on a copy of ``target``; ``target`` is not changed."""
    return plan_export(
        source,
        target,
        [ExportItem.of_control(control, where)],
        suffix=suffix,
        group_label=group_label,
        check_references=check_references,
        label_suffix=label_suffix,
    )


def plan_export(
    source: DocumentDraft,
    target: DocumentDraft,
    items: list[ExportItem],
    *,
    suffix: str,
    group_label: str = "",
    check_references: bool = True,
    label_suffix: str | None = None,
    update: bool = True,
    skip_sheets: frozenset[str] = frozenset(),
) -> PortPlan:
    """Copy ``items`` (and everything they need) from ``source`` into a copy of ``target``.

    The items are copied together: code several of them use is copied once,
    and names are decided for all of them at once. Controls bound for the same
    "new group" share one new group. ``target`` is not changed.

    ``label_suffix`` is added to the label of a copied tab, and of a group copied
    onto a built-in tab, so that with both add-ins loaded the two can be told
    apart; None means " (<target file name>)", "" adds nothing.

    ``update``: what an earlier export from ``source`` copied is brought up to
    date where it is; False adds another copy next to it. ``skip_sheets``:
    worksheets (casefolded) to leave behind although the code uses them.
    """
    if Path(source.baseline.path).resolve() == Path(target.baseline.path).resolve():
        return _blocked("Choose a different file: this is the file that is open.")
    if not _SUFFIX_RE.match(suffix):
        return _blocked("The name suffix must be 1-24 letters, digits or underscores.")
    if not items:
        return _blocked("Choose at least one thing to copy.")
    controls = [item for item in items if item.kind == "control"]
    if controls and target.baseline.package_safety.opc_signature_present:
        return _blocked(
            "This file has a package digital signature; editing its ribbon would break it."
        )
    if label_suffix is None:
        label_suffix = default_label_suffix(target)
    try:
        porter = _Porter(source, target, suffix, group_label, check_references, label_suffix, update, skip_sheets)
        checked: list[ExportItem] = []
        for item in items:
            if item.kind == "control":
                placed = porter.choose_place(item)
                if isinstance(placed, str):
                    return _blocked(placed)
                item = placed
            checked.append(item)
        return porter.run(checked)
    except PortError as exc:
        return _blocked(str(exc))


def earlier_copies(source: DocumentDraft, target: DocumentDraft, *, suffix: str) -> list[ExportItem]:
    """Everything of ``source`` an earlier export copied into ``target``: exporting these
    items again brings all of it up to date (see ``PortPlan.outcomes`` for what changed)."""
    if Path(source.baseline.path).resolve() == Path(target.baseline.path).resolve():
        return []
    porter = _Porter(source, target, suffix, "", False)
    earlier = porter.earlier
    if not earlier:
        return []
    controls = [
        control
        for control in portable_controls(source)
        if not control.builtin and porter.earlier_control(control) is not None
    ]
    items = [ExportItem.of_control(c) for c in controls]
    for key in earlier.modules:
        mod = porter.src.modules[key]
        items += [
            ExportItem.of_macro(mod.name, name.name)
            for item in mod.items
            if item.kind == "proc"
            for nk, name in item.names.items()
            if (key, nk) in earlier.names
        ]
    items += [ExportItem.of_module(porter.src.modules[key].name) for key in earlier.classes]
    items += [ExportItem.of_form(porter.src.modules[key].name) for key in earlier.forms]
    if porter.src_book is not None:
        items += [ExportItem.of_sheet(s.name) for s in porter.src_book.worksheets() if s.name.casefold() in earlier.sheets]
    if earlier.book_class is not None and startup_code(source):
        items.append(ExportItem.of_startup())
    return items


@dataclass(frozen=True)
class PortableForm:
    """A UserForm of a source add-in that can be copied."""

    name: str
    caption: str
    control_count: int
    problem: str | None = None

    def describe(self) -> str:
        text = f"{self.name}   “{self.caption}”   {self.control_count} control(s)"
        return text + (f"   — {self.problem}" if self.problem else "")


def portable_forms(draft: DocumentDraft) -> list[PortableForm]:
    """The UserForms of ``draft`` (an add-in opened to import from)."""
    out: list[PortableForm] = []
    for module in draft.modules:
        if module.is_deleted or not draft.is_form(module):
            continue
        storage = draft.form_storage_of(module)
        design = draft.baseline_form(module)
        problem = None
        if storage is None:
            problem = "its layout could not be read"
        elif design is not None and design.problem:
            problem = "its layout could not be parsed (it is still copied byte for byte)"
        out.append(
            PortableForm(
                name=module.current_name,
                caption=design.caption if design is not None else module.current_name,
                control_count=design.control_count() if design is not None else 0,
                problem=problem,
            )
        )
    return out


def startup_code(draft: DocumentDraft) -> str:
    """What runs when ``draft`` opens or closes, described; "" when nothing does."""
    project = _Project(draft)
    autos = auto_macros(draft)
    found: list[str] = []
    book = _workbook_module(project)
    if book is not None and any(it.kind != "option" for it in book.items):
        events = _event_names(book)
        found.append(f"{book.name} ({', '.join(events)})" if events else f"{book.name} code")
    for mod in project.modules.values():
        if mod.kind != "standard":
            continue
        for item in mod.items:
            for key, name in item.names.items():
                if key in autos and name.what == "proc":
                    found.append(f"{mod.name}.{name.name}")
    return ", ".join(found)


def everything(source: DocumentDraft, target: DocumentDraft) -> tuple[list[ExportItem], list[str]]:
    """Every part of ``source`` an export can copy, each going where it was; and notes.

    Its ribbon (each tab, each group it adds to a built-in tab, its right-click
    menu items and taken-over commands; from customUI14.xml when it has both
    ribbon parts), every standard and class module, every UserForm, and the code
    that runs when it opens and closes.
    """
    notes: list[str] = []
    here = {item.key for item in earlier_copies(source, target, suffix=default_suffix(target)) if item.control}
    controls = portable_controls(source)
    parts = sorted({c.part_path for c in controls}, key=lambda path: not path.lower().endswith("customui14.xml"))
    if len(parts) > 1:
        notes.append(
            f"{source.baseline.path.name} has {', '.join(parts[1:])} for Office 2007 as well; "
            f"only {parts[0]} (Office 2010 and later) is copied."
        )
    controls = [c for c in controls if parts and c.part_path == parts[0]]
    items: list[ExportItem] = []
    for control in controls:
        if any(
            other is not control and other.start <= control.start and control.end <= other.end
            for other in controls
        ):
            continue  # comes along with the control around it
        if f"c:{control.key}" in here:
            items.append(ExportItem.of_control(control))  # its copy is brought up to date where it is
            continue
        targets = port_targets(target, control)
        index = default_target(control, targets)
        if index < 0:
            notes.append(f"{control.display} ({control.element}) has no place in this file's ribbon.")
            continue
        items.append(ExportItem.of_control(control, targets[index]))
    items += [
        ExportItem.of_module(m.name) for m in portable_modules(source) if m.kind in ("standard", "class")
    ]
    items += [ExportItem.of_form(f.name) for f in portable_forms(source) if f.problem != "its layout could not be read"]
    if startup_code(source):
        items.append(ExportItem.of_startup())
    book = sc.book_of(source)
    if book is not None:
        used = [s for s in book.worksheets() if s.name in sheets_in_use(source)]
        names = [n for n in book.names if not n.placeholder]
        if (used or names) and sc.book_of(target) is None:
            notes.append(
                f"{source.baseline.path.name}'s worksheets and names cannot go into a PowerPoint file; "
                "they were left out."
            )
        elif used or names:
            items += [ExportItem.of_sheet(s.name) for s in used]
            items.append(ExportItem.of_names())
            empty = [s.name for s in book.worksheets() if s not in used]
            if empty:
                notes.append(f"Empty worksheet(s) not copied: {', '.join(empty)}.")
    return items, notes


def portable_sheets(draft: DocumentDraft) -> list[str]:
    """The worksheets of an Excel file an export can copy, in the workbook's order."""
    book = sc.book_of(draft)
    return [s.name for s in book.worksheets()] if book is not None else []


def sheets_in_use(draft: DocumentDraft) -> list[str]:
    """The worksheets with cells, code or a name on them: what "everything" copies."""
    book = sc.book_of(draft)
    return [s.name for s in book.worksheets() if _sheet_in_use(book, s, draft)] if book is not None else []


def defined_names(draft: DocumentDraft) -> list[str]:
    """The defined names of an Excel file an export can copy (not Excel's placeholders)."""
    book = sc.book_of(draft)
    return [n.name for n in book.names if not n.placeholder] if book is not None else []


def _has_code(body: str) -> bool:
    return any(
        line.strip() and not line.lstrip().startswith(("'", "Option ")) for line in body.splitlines()
    )


def _sheet_in_use(book: sc.Book, sheet: sc.Sheet, draft: DocumentDraft) -> bool:
    """A sheet with cells, code, or a name on it: worth bringing when everything is copied."""
    if re.search(r"<c\b", book.part_text(sheet.part)):
        return True
    module = draft.find_current(sheet.code_name) if sheet.code_name else None
    if module is not None and _has_code(module.body):
        return True
    return any(
        not n.placeholder
        and (n.local == sheet.index or (n.local is None and sheet.name.casefold() in sc.scan_formula(n.formula).sheets()))
        for n in book.names
    )


def plan_everything(
    source: DocumentDraft, target: DocumentDraft, *, suffix: str, check_references: bool = True
) -> PortPlan:
    """Copy all of ``source`` (see ``everything``) into a copy of ``target``."""
    items, notes = everything(source, target)
    if not items:
        return _blocked(f"{source.baseline.path.name} has nothing to copy.")
    plan = plan_export(source, target, items, suffix=suffix, check_references=check_references)
    plan.warnings[:0] = notes
    return plan


def plan_form_port(
    source: DocumentDraft,
    target: DocumentDraft,
    names: list[str],
    *,
    suffix: str,
    check_references: bool = True,
) -> PortPlan:
    """Copy UserForms from ``source`` into a copy of ``target``; ``target`` is not changed.

    Each form keeps its layout byte for byte (the designer storage is copied,
    not exported and re-imported, so pictures, fonts and every control property
    survive) and gets fresh class ids. The procedures, classes and other forms
    its code uses come along as for a ribbon button; names that clash are
    renamed with ``suffix``, and references follow the renames.
    """
    if not names:
        return _blocked("Choose at least one UserForm.")
    return plan_export(
        source,
        target,
        [ExportItem.of_form(name) for name in names],
        suffix=suffix,
        check_references=check_references,
    )


@dataclass
class _Placed:
    """A ribbon control being copied: where it is in the source, and where it goes."""

    control: PortableControl
    where: PortTarget
    text: str  # the source part
    elements: list[rs.RibbonElement]
    top: rs.RibbonElement
    subtree: list[rs.RibbonElement]
    key: str = ""  # of the ExportItem
    copy: _Copy | None = None  # the earlier copy, updated where it is
    moved: _Copy | None = None  # the earlier copy, which goes: another place was chosen


@dataclass(frozen=True)
class _Copy:
    """The control in the target's ribbon that an earlier export copied."""

    part_path: str
    element: str
    control_id: str
    display: str

    def find(self, text: str) -> rs.RibbonElement | None:
        return next(
            (
                e
                for e in rs.element_tree(text)
                if e.complete
                and _local(e.name) == self.element
                and rs.unescape(e.attr("id") or e.attr("idQ") or "").rsplit(":", 1)[-1] == self.control_id
            ),
            None,
        )


# One thing the export copies, for working out what changed: ("item", module, index),
# ("class" | "form", module), ("sheet", name), ("control", key) or ("startup",).
_Node = tuple


class _Porter:
    def __init__(
        self,
        source: DocumentDraft,
        target: DocumentDraft,
        suffix: str,
        group_label: str,
        check_references: bool,
        label_suffix: str = "",
        update: bool = True,
        skip_sheets: frozenset[str] = frozenset(),
    ) -> None:
        self.label_suffix = label_suffix
        self.source = source
        self.target = target
        self.placed: list[_Placed] = []
        # The new group a "new group on tab" placement makes, per (part, tab start).
        self.group_ids: dict[tuple[str, int], str] = {}
        self.suffix = suffix
        self.group_label = group_label
        self.check_references = check_references
        self.src = _Project(source)
        self.tgt = _Project(target)
        self.plan = PortPlan(draft=None)
        self.src_file = source.baseline.path.name
        self.tgt_file = target.baseline.path.name
        self.src_ids = {
            value.casefold()
            for part in rs.ribbon_parts(source)
            for value, _offset in rs.control_ids(part.text or "")
        }
        # Filled while collecting.
        self.selected: dict[str, set[int]] = {}  # source module -> item indexes to copy
        self.whole: set[str] = set()  # class modules copied whole
        self.reused: dict[tuple[str, int], str] = {}  # (module, item) -> target module
        self.reused_classes: set[str] = set()
        self._stateful_items: dict[tuple[str, int], bool] = {}
        self._implements_cache: dict[str, dict[str, str]] = {}
        self.forms: set[str] = set()  # UserForms copied whole, layout included
        self.reused_forms: set[str] = set()
        self._form_queue: list[tuple[_Module, _Item | None]] = []
        self.forced: set[tuple[str, str]] = set()  # (module, name) that must get a new name
        self.macro_strings: dict[tuple[str, int], tuple[_Module, str, str | None, str | None]] = {}
        self.xml_strings: dict[tuple[str, int], dict[str, tuple[_Module, str]]] = {}
        self.id_strings: set[tuple[str, int]] = set()
        self.loose_strings: set[tuple[str, str]] = set()
        # Only a dynamicMenu (getContent) runs callbacks named in XML the code builds.
        self.builds_menus = any(
            _GET_CONTENT_RE.search(rs._COMMENT_RE.sub("", part.text or "")) for part in rs.ribbon_parts(source)
        )
        # (module, string, procedure key): a callback attribute in a string not seen joined into markup.
        self.attr_strings: set[tuple[str, str, str]] = set()
        self._markup_vars: dict[tuple[str, int], set[str]] = {}
        self.notes: list[str] = []
        # Filled while naming / writing.
        self.module_names: dict[str, str] = {}
        self.symbol_names: dict[tuple[str, str], str] = {}
        self.id_names: dict[str, str] = {}  # raw source id/idQ -> new id
        self.missing_ids: set[str] = set()
        self.new_modules: dict[str, ModuleDraft] = {}
        self.new_tab_id = ""
        # Source code vs target code already compared by _same_item / _same_class.
        self._same_cache: dict[tuple[str, str, int, str, int], bool] = {}
        # Source auto macros (Auto_Open ...) this file's own one must call: (module, item, name).
        self.auto_chains: list[tuple[str, _Item, str]] = []
        # Text edits besides renames, per source module: (start, end, new text).
        self.extra_edits: dict[str, list[tuple[int, int, str]]] = {}
        # Strings naming state the two add-ins would share: (module, offset) -> (role, value).
        self.state_refs: dict[tuple[str, int], tuple[str, str]] = {}
        self.state_names: dict[tuple[str, int], str] = {}
        self.shortcuts: set[str] = set()
        # The source's workbook module (ThisWorkbook), copied as a class when its startup
        # code comes along; and the names its copy is given.
        self.book: _Module | None = None
        self.host_book = _HOST_BOOKS.get(source.baseline.host_kind, _HOST_BOOKS["excel"])
        self.book_class = ""
        self.book_module = ""
        self.book_holder = ""
        self.loader: str | None = None  # the source ribbon's loadImage, raw, when it comes along
        # Worksheets and defined names (Excel to Excel): what the code, formulas and names use.
        self.src_book = sc.book_of(source)
        self.tgt_book = sc.book_of(target)
        self.sheets: dict[str, sc.Sheet] = {}  # source sheets to copy, by name (casefold)
        self.sheet_modules: dict[str, sc.Sheet] = {}  # their code modules: source module key -> sheet
        self._sheet_queue: list[_Module] = []  # code modules of sheets not collected yet
        self._scanned: set[tuple] = set()
        self.def_names: dict[tuple[str, int | None], sc.DefinedName] = {}
        self.all_names = False  # everything: every name comes along
        # Strings that name a sheet or a name of the source workbook: (module, offset) -> (kind, value).
        self.book_strings: dict[tuple[str, int], tuple[str, str]] = {}
        # Sheets picked by their place, Worksheets(1): (module, offset) -> (source sheet, how the code says it).
        self.sheet_indexes: dict[tuple[str, int], tuple[sc.Sheet, str]] = {}
        self.whole_collections: set[tuple[str, str]] = set()  # (module, "ThisWorkbook.Worksheets") counted or looped
        self.sheet_names: dict[str, str] = {}  # source sheet name (casefold) -> its name here
        self.sheet_codes: dict[str, str] = {}  # source sheet name (casefold) -> its code name here
        self.name_names: dict[str, str] = {}  # source workbook name (casefold) -> its name here
        self._said_no_sheets = False
        self.skip_sheets = skip_sheets
        self.table_names: dict[str, str] = {}  # source table (casefold) -> its name here, when renamed
        # Sheets the code picks by a name it works out: (module, token index, how the code says it).
        self.computed: list[tuple[_Module, int, str]] = []
        self.seen_strings: list[tuple[_Module, int]] = []
        self.found_sheets: set[str] = set()  # sheets such code can find: named in cells or strings
        self.cell_sheets: set[str] = set()  # ... named in a cell of a copied sheet
        self._aliases: dict[tuple[str, int | None], set[str]] | None = None
        # What an earlier export left here, and what becomes of each piece of it.
        self.earlier = (
            links.find(self.src, self.tgt, self.src_file, suffix, self.src_book, self.tgt_book)
            if update
            else links.Earlier()
        )
        self._mapped = {
            (self.earlier.modules[module].name.casefold(), here.casefold())
            for (module, _name), here in self.earlier.names.items()
        }
        self._controls_here: dict[tuple[str, str], _Copy] | None = None  # (element, id) -> it, on the target's ribbon
        self._refreshed: set[str] = set()  # source modules whose earlier copy is written again
        self.old_hooks: dict[str, str] = {}  # source module -> the ribbon hook its copy has
        self.edges: dict[_Node, set[_Node]] = {}
        self.pieces: dict[_Node, str] = {}  # NEW | UPDATE | SAME
        self._node: _Node | None = None  # what is being collected
        self.minor: list[str] = []

    def note(self, text: str, *, minor: bool = False) -> None:
        if text not in self.notes:
            self.notes.append(text)
            if minor:
                self.minor.append(text)

    def _uses(self, node: _Node) -> None:
        """What is being collected needs ``node``."""
        if self._node is not None and self._node != node:
            self.edges.setdefault(self._node, set()).add(node)

    # -- earlier copies --------------------------------------------------------------------

    def earlier_control(self, control: PortableControl) -> _Copy | None:
        """The copy of ``control`` an earlier export put on the target's ribbon."""
        here = self.earlier.ids.get(control.control_id.rsplit(":", 1)[-1]) if not control.builtin else None
        if here is None:
            return None
        if self._controls_here is None:
            self._controls_here = {}
            for part in rs.ribbon_parts(self.target):
                elements = rs.element_tree(part.text) if part.editable and part.text is not None else []
                for e in elements:
                    own = rs.unescape(e.attr("id") or e.attr("idQ") or "").rsplit(":", 1)[-1]
                    if own and e.complete:
                        copy = _Copy(part.path, _local(e.name), own, rs.element_path(elements, e))
                        self._controls_here.setdefault((copy.element, own), copy)
        return self._controls_here.get((control.element, here))

    def choose_place(self, item: ExportItem) -> ExportItem | str:
        """``item`` with the place it goes, checked; or why it cannot go there."""
        control, where = item.control, item.where
        assert control is not None
        src_part = self.source.xml_part_by_path(control.part_path)
        if src_part is None or src_part.text is None:
            return f"{control.part_path} could not be read in {self.src_file}."
        if where is None and self.earlier_control(control) is None:
            targets = port_targets(self.target, control)
            index = default_target(control, targets)
            if index < 0:
                return f"{control.display} ({control.element}) has no place in this file's ribbon."
            where = targets[index]
        if where is None:
            return item
        tgt_part = self.target.xml_part_by_path(where.container.part_path)
        if where.new_ribbon:
            problem = ss.ribbon_blocker(self.target)
            if problem:
                return problem
        elif tgt_part is None or tgt_part.text is None or not tgt_part.editable:
            return f"{where.container.part_path} is not editable in this file."
        if not _accepts(where.element, control.element):
            return f"A {control.element} cannot go in a {where.element}."
        return dataclasses.replace(item, where=where)

    def _stays(self, copy: _Copy, where: PortTarget) -> bool:
        """The earlier copy already is in the place ``where``."""
        if where.new_tab:
            return True
        if copy.part_path != where.container.part_path:
            return False
        part = self.target.xml_part_by_path(copy.part_path)
        elements = rs.element_tree((part.text or "") if part is not None else "")
        current = copy.find((part.text or "") if part is not None else "")
        while current is not None and current.parent >= 0:
            current = elements[current.parent]
            if current.start == where.container.open_start:
                return True
        return False

    def _outcome(self, root: _Node) -> str:
        """What happens to ``root``: new here, changed (it or anything it uses), or the same."""
        state = self.pieces.get(root, SAME)
        if state == NEW:
            return NEW
        seen, queue = {root}, [root]
        while queue:
            for node in self.edges.get(queue.pop(), ()):
                if node not in seen:
                    seen.add(node)
                    queue.append(node)
                    if self.pieces.get(node, SAME) != SAME:
                        return UPDATE
        return state

    def _item_nodes(self, item: ExportItem) -> list[_Node]:
        """The pieces an export item stands for."""
        if item.control is not None:
            return [("control", item.key)]
        if item.kind in ("startup", "names"):
            return [(item.kind,)]
        key = item.module.casefold()
        if item.kind == "sheet":
            return [("sheet", key)]
        mod = self.src.modules.get(key)
        if mod is None:
            return []
        if mod.kind != "standard":
            return [("form" if mod.kind == "form" else "class", key)]
        return [
            ("item", key, it.index)
            for it in mod.items
            if it.kind != "option" and (item.kind != "macro" or item.procedure.casefold() in it.names)
        ]

    def _record_outcomes(self, items: list[ExportItem]) -> None:
        for item in items:
            states = {self._outcome(node) for node in self._item_nodes(item)}
            if states == {NEW}:
                self.plan.outcomes[item.key] = NEW
            else:
                self.plan.outcomes[item.key] = SAME if states <= {SAME} else UPDATE
        for key, sheet in self.sheets.items():
            self.plan.sheets[sheet.name] = self.pieces.get(("sheet", key), NEW)

    def _dependents(self) -> list[tuple[_Module, _Item]]:
        """Copies in other modules that call a copied procedure whose parameters changed: they
        are brought up to date too. Code of the target's own that does is mentioned."""
        roots: list[tuple[_Module, _Item]] = []
        for key in list(self._refreshed):
            here = self.earlier.modules[key]
            for index in self.selected.get(key, ()):
                item = self.src.modules[key].items[index]
                for nk in item.names if item.kind == "proc" else ():
                    name = self.earlier.names.get((key, nk), "").casefold()
                    old = next((it for it in here.by_name.get(name, []) if it.kind == "proc"), None)
                    if old is None or _call_shape(old.signature) == _call_shape(item.signature):
                        continue
                    for mod in self.tgt.modules.values():
                        if mod is here or not any(t.kind == "id" and t.text.casefold() == name for t in mod.toks):
                            continue
                        source = next((k for k, m in self.earlier.modules.items() if m is mod), None)
                        if source is None:
                            self.note(
                                f"{mod.name} uses {self.earlier.names[(key, nk)]}, whose parameters changed: "
                                "check that it still fits."
                            )
                        elif source not in self._refreshed:
                            theirs = self.src.modules[source]
                            roots += [(theirs, it) for it in theirs.items if self.earlier.holds(source, it)]
        return roots

    # -- 1. the XML subtree and its callbacks ----------------------------------------------

    def run(self, items: list[ExportItem]) -> PortPlan:
        roots: list[tuple[_Module, _Item]] = []
        form_roots: list[_Module] = []
        class_roots: list[_Module] = []
        callback_refs: dict[str, tuple[_Module, str] | None] = {}
        parsed: dict[str, tuple[str, list[rs.RibbonElement]]] = {}
        for item in items:
            if item.kind == "control":
                self._place(item, parsed, callback_refs)
                continue
            if item.kind == "startup":
                roots += self._startup_roots()
                continue
            if item.kind == "sheet":
                sheet = self.src_book.sheet_named(item.module) if self.src_book is not None else None
                if sheet is None:
                    raise PortError(f"{self.src_file} has no worksheet named {item.module}.")
                self._want_sheet(sheet)
                continue
            if item.kind == "names":
                self.all_names = self.src_book is not None and self.tgt_book is not None
                continue
            mod = self.src.modules.get(item.module.casefold())
            if mod is None:
                what = "UserForm" if item.kind == "form" else "module"
                raise PortError(f"{self.src_file} has no {what} named {item.module}.")
            if item.kind == "macro":
                if mod.kind != "standard":
                    raise PortError(
                        f"{item.module}.{item.procedure} is not in a standard module; copy the "
                        "whole module instead."
                    )
                key = item.procedure.casefold()
                found = [it for it in mod.by_name.get(key, []) if it.names[key].what == "proc"]
                if not found:
                    raise PortError(f"{item.module} has no procedure named {item.procedure}.")
                roots += [(mod, it) for it in found]
                # Run by name (Alt+F8, Application.Run, OnKey): a new name, as a callback gets.
                self.forced.add((mod.name.casefold(), key))
            elif item.kind == "form" or mod.kind == "form":
                if mod.kind != "form":
                    raise PortError(f"{self.src_file} has no UserForm named {item.module}.")
                form_roots.append(mod)
            elif mod.kind == "standard":
                for it in mod.items:
                    roots.append((mod, it))
                    if _is_macro(it):
                        self.forced |= {
                            (mod.name.casefold(), key)
                            for key, name in it.names.items()
                            if name.what == "proc" and name.public
                        }
            elif mod.kind == "class":
                class_roots.append(mod)
            else:
                raise PortError(
                    f"{item.module} is part of {self.src_file}'s document and cannot be "
                    "copied; copy its macros instead."
                )
        self._find_image_loader(callback_refs)
        for placed in self.placed:
            for e in placed.subtree:
                for _attr, raw in _callback_attrs(e):
                    ref = callback_refs.get(raw)
                    if ref is not None:
                        self.edges.setdefault(("control", placed.key), set()).update(
                            ("item", ref[0].name.casefold(), it.index) for it in ref[0].by_name.get(ref[1], [])
                        )
        for ref in callback_refs.values():
            if ref is not None:
                mod, key = ref
                roots += [(mod, it) for it in mod.by_name.get(key, [])]
                self.forced.add((mod.name.casefold(), key))
        whole = [self.book] if self.book is not None else []
        self._collect(roots, form_roots, class_roots, whole + self._take_sheet_queue())
        while True:
            # Sheets bring the sheets, names and worksheet functions their formulas use,
            # and their code modules what that code calls.
            more = self._sheet_closure()
            queued = self._take_sheet_queue()
            if not more and not queued:
                more = self._dependents()
                if not more:
                    break
            self._collect(more, (), (), queued)
        self._note_computed()
        self._decide_names([e for p in self.placed for e in p.subtree])
        draft = clone_draft(self.target)
        if any(p.where.new_ribbon for p in self.placed if p.copy is None):
            part = ss.add_ribbon_part(draft, ss.blank_ribbon_xml())
            self.plan.summary.append(f"A ribbon for this file ({part.path})")
        self._write_modules(draft)
        self._write_startup(draft)
        self._write_sheets(draft)
        for index, placed in enumerate(self.placed):
            self._write_ribbon(draft, placed, callback_refs, index)
        self._hook_ribbon_vars(draft)
        self._hook_image_loader(draft, callback_refs)
        self._chain_auto_macros(draft)
        self._locate_first(draft)
        self._record_outcomes(items)
        self._final_checks(draft)
        self.plan.draft = None if self.plan.problems else draft
        return self.plan

    def _place(self, item: ExportItem, parsed, callback_refs) -> None:
        control = item.control
        assert control is not None
        if control.part_path not in parsed:
            part = self.source.xml_part_by_path(control.part_path)
            text = (part.text or "") if part is not None else ""
            parsed[control.part_path] = (text, rs.element_tree(text))
        text, elements = parsed[control.part_path]
        top = next((e for e in elements if e.start == control.start and e.complete), None)
        if top is None:
            raise PortError(f"{control.display} is no longer in the source ribbon.")
        for other in self.placed:
            if other.control.part_path != control.part_path:
                continue
            if other.top.start <= top.start and top.end <= other.top.end:
                return  # already copied with a control around it
        # A control around ones already chosen replaces them.
        self.placed = [
            p
            for p in self.placed
            if not (
                p.control.part_path == control.part_path
                and top.start <= p.top.start
                and p.top.end <= top.end
            )
        ]
        subtree = _subtree(elements, top)
        copy = self.earlier_control(control)
        moved = None
        if copy is not None and item.where is not None and not self._stays(copy, item.where):
            copy, moved = None, copy
        where = item.where
        if where is None:
            assert copy is not None  # choose_place gave the others one
            here = self.target.xml_part_by_path(copy.part_path)
            here_text = (here.text or "") if here is not None else ""
            here_elements = rs.element_tree(here_text)
            element = copy.find(here_text)
            assert element is not None and element.parent >= 0
            parent = here_elements[element.parent]
            where = PortTarget(rs.element_container(here_text, parent, copy.part_path, rs.element_path(here_elements, parent)))
        self.placed.append(_Placed(control, where, text, elements, top, subtree, item.key, copy, moved))
        callback_refs.update(self._callbacks(subtree))

    def _find_image_loader(self, callback_refs) -> None:
        """Copied controls whose image="name" the source's loadImage callback supplies
        bring that callback along."""
        for placed in self.placed:
            root = rs.root_element(placed.text)
            loader = root.attr("loadImage") if root is not None else None
            if root is None or not loader or not any(e.attr("image") for e in placed.subtree):
                continue
            rels_part = self.source.xml_part_by_path(rs.relationships_path(placed.control.part_path))
            rids = {rid for rid, _k, _t in rs.relationships((rels_part.text or "") if rels_part else "")}
            if all(rs.unescape(e.attr("image") or "") in rids for e in placed.subtree if e.attr("image")):
                continue
            if loader not in callback_refs:
                fake = dataclasses.replace(root, attrs=(("loadImage", loader, 0),))
                callback_refs.update(self._callbacks([fake]))
            self.loader = loader
            return

    def _hook_image_loader(self, draft: DocumentDraft, callback_refs) -> None:
        if self.loader is None or not self.placed:
            return
        part = draft.xml_part_by_path(self.placed[0].where.container.part_path)
        root = rs.root_element(part.text or "") if part is not None else None
        if part is None or part.text is None or root is None:
            return
        new = self._callback_value(self.loader, callback_refs.get(self.loader))
        own = root.attr("loadImage")
        if own is None:
            tag = part.text[root.start : root.open_end]
            part.text = part.text[: root.start] + rs.set_tag_attr(tag, "loadImage", new) + part.text[root.open_end :]
            self.plan.summary.append(f'loadImage="{new}" on the ribbon, for the copied icons')
        elif rs.unescape(own).strip() != new:
            self.note(
                f'This ribbon\'s loadImage callback is {rs.unescape(own)}: the copied controls\' icons '
                f"come from {new}, so call it from there for their image names."
            )

    def _callbacks(self, subtree) -> dict[str, tuple[_Module, str] | None]:
        """Raw callback attribute value -> (source module, procedure key); None if missing."""
        index = rs.procedure_index(self.source)
        refs: dict[str, tuple[_Module, str] | None] = {}
        for e in subtree:
            for attr, raw in _callback_attrs(e):
                if raw in refs:
                    continue
                value = rs.unescape(raw).strip()
                resolution = rs.resolve(index, value)
                if resolution.status == rs.STATUS_MISSING:
                    refs[raw] = None
                    self.note(f'{attr}="{value}" has no macro in {self.src_file}; copied as it is.')
                    continue
                if resolution.status != rs.STATUS_OK or len(resolution.matches) != 1:
                    raise PortError(f'{attr}="{value}": {resolution.message}')
                match = resolution.matches[0]
                mod = self.src.modules[match.module_name.casefold()]
                if mod.kind != "standard":
                    raise PortError(
                        f'{attr}="{value}" runs a macro in {mod.name}, which is not a standard '
                        "module. Move the macro to a standard module first."
                    )
                refs[raw] = (mod, match.name.casefold())
        return refs

    # -- 2. what VBA to copy ------------------------------------------------------------------

    def _add_form(self, mod: _Module, *, root: bool = False) -> None:
        """Copy UserForm ``mod`` whole: its code, and its layout byte for byte."""
        key = mod.name.casefold()
        self._uses(("form", key))
        if key in self.forms or key in self.reused_forms:
            return
        storage = self.source.form_storage_of(mod.draft)
        if storage is None:
            self.plan.problems.append(
                f"The layout of UserForm {mod.name} in {self.src_file} could not be read, "
                "so it cannot be copied."
            )
            return
        if self.source.baseline.code_page != self.target.baseline.code_page:
            self.plan.problems.append(
                f"UserForm {mod.name} is stored in code page {self.source.baseline.code_page} "
                f"and this file uses {self.target.baseline.code_page}; its text would not "
                "read the same here."
            )
            return
        existing = self.tgt.modules.get(key)
        if (
            not root
            and key not in self.earlier.forms
            and existing is not None
            and existing.kind == "form"
            and _normalized(existing.body) == _normalized(mod.body)
            and self.target.form_storage_of(existing.draft) == storage
        ):
            self.reused_forms.add(key)
            return
        self.forms.add(key)
        self._form_queue.append((mod, None))

    def _collect(
        self,
        roots: list[tuple[_Module, _Item]],
        form_roots: list[_Module] | tuple = (),
        class_roots: list[_Module] | tuple = (),
        whole_roots: list[_Module] | tuple = (),
    ) -> None:
        queue: list[tuple[_Module, _Item | None]] = [(mod, None) for mod in whole_roots]
        root_keys = {(m.name.casefold(), i.index) for m, i in roots}

        def add_item(mod: _Module, item: _Item) -> None:
            if mod.kind == "class":
                add_class(mod)
                return
            if mod.kind != "standard":
                return
            key = (mod.name.casefold(), item.index)
            self._uses(("item", *key))
            chosen = self.selected.setdefault(key[0], set())
            if item.index in chosen or key in self.reused:
                return
            if key[0] in self.earlier.modules and key[0] not in self._refreshed:
                # An earlier export copied code of this module: all of that is brought up to date.
                self._refreshed.add(key[0])
                node, self._node = self._node, None
                for other in mod.items:
                    if other.kind != "option" and self.earlier.holds(key[0], other):
                        add_item(mod, other)
                self._node = node
                if item.index in chosen:
                    return
            held = self.earlier.holds(key[0], item)
            if key not in root_keys and not held and not self._stateful(mod, item):
                reuse = self._reusable(mod, item)
                if reuse is not None:
                    self.reused[key] = reuse
                    return
            chosen.add(item.index)
            queue.append((mod, item))

        def add_class(mod: _Module) -> None:
            key = mod.name.casefold()
            self._uses(("class", key))
            if key in self.whole or key in self.reused_classes:
                return
            existing = self.tgt.modules.get(key) if key not in self.earlier.classes else None
            if existing is not None and self._same_class(mod, existing):
                self.reused_classes.add(key)
                return
            self.whole.add(key)
            queue.append((mod, None))

        self._form_queue = queue
        self._node = None
        for mod, item in roots:
            add_item(mod, item)
        for mod in form_roots:
            self._add_form(mod, root=True)
        for mod in class_roots:
            add_class(mod)
        while queue:
            mod, item = queue.pop(0)
            self._node = self._node_of(mod, item)
            span = range(len(mod.toks)) if item is None else mod.token_range(item.start, item.end)
            for k in span:
                tok = mod.toks[k]
                if tok.kind == "id":
                    self._sheet_check(mod, k)
                    self._callback_constant(mod, k, add_item)
                    for ref in self.src.resolve(mod, k):
                        self._follow(ref, add_item, add_class)
                    self._state_ref(mod, k)
                elif tok.kind == "str":
                    self.seen_strings.append((mod, k))
                    self._string_ref(mod, k, add_item)
                    self._state_ref(mod, k)
        self._node = None
        # Option / Def* / #Const lines of each module code comes from; drop modules
        # that turned out to contribute nothing (all their code was reused).
        for key in list(self.selected):
            mod = self.src.modules[key]
            if not self.selected[key]:
                del self.selected[key]
                continue
            self.selected[key] |= {it.index for it in mod.items if it.kind == "option"}

    def _node_of(self, mod: _Module, item: _Item | None) -> _Node:
        key = mod.name.casefold()
        if item is not None and mod.kind == "standard":
            return ("item", key, item.index)
        if mod is self.book:
            return ("startup",)
        if key in self.sheet_modules:
            return ("sheet", self.sheet_modules[key].name.casefold())
        return ("form" if mod.kind == "form" else "class", key)

    def _follow(self, ref: _Ref, add_item, add_class) -> None:
        target = ref.module
        if target is self.book:
            return  # copied whole, as a class
        if ref.item is not None:
            if target.kind == "standard":
                add_item(target, ref.item)
            elif target.kind == "document" and not self._want_sheet_module(target):
                self.note(
                    f"The code calls {target.name}.{ref.item.names[ref.name].name}, which is "
                    f"in {self.src_file}'s {target.name} and was not copied."
                )
            return
        if target.kind == "class":
            add_class(target)
        elif target.kind == "form":
            self._add_form(target)
        elif (
            target.kind == "document"
            and not self._want_sheet_module(target)
            and target.name.casefold() not in self.tgt.modules
        ):
            self.note(
                f"The code uses {target.name} (a sheet of {self.src_file}), which this file "
                "does not have."
            )

    # -- worksheets and names ---------------------------------------------------------------------

    def _want_sheet(self, sheet: sc.Sheet) -> bool:
        """Copy ``sheet`` and its code module along; False when that cannot be done."""
        if self.tgt_book is None:
            if not self._said_no_sheets:
                self._said_no_sheets = True
                self.note(
                    f"The code uses worksheets of {self.src_file}; this file has none, so they "
                    "were not copied."
                )
            return False
        if sheet.kind != "worksheet" or not sheet.part:
            self.note(f"{sheet.name} is a {sheet.kind or 'sheet'} of {self.src_file}; only worksheets are copied.")
            return False
        key = sheet.name.casefold()
        if key in self.skip_sheets:
            return False
        self._uses(("sheet", key))
        if key in self.sheets:
            return True
        self.sheets[key] = sheet
        mod = self.src.modules.get(sheet.code_name.casefold()) if sheet.code_name else None
        if mod is not None and mod.kind == "document" and not _is_workbook_draft(mod.draft):
            self.sheet_modules[mod.name.casefold()] = sheet
            self._sheet_queue.append(mod)
        return True

    def _want_sheet_module(self, mod: _Module) -> bool:
        """``mod`` is a sheet's code module: its sheet comes along (True)."""
        if self.src_book is None or _is_workbook_draft(mod.draft):
            return False
        sheet = self.src_book.sheet_coded(mod.name)
        return sheet is not None and self._want_sheet(sheet)

    def _take_sheet_queue(self) -> list[_Module]:
        queued, self._sheet_queue = self._sheet_queue, []
        return queued

    def _book_context(self, mod: _Module, k: int) -> bool:
        """Token ``k`` (Worksheets, Sheets, Names) is a member of the source workbook itself."""
        toks = mod.toks
        if k >= 1 and _is_op(toks[k - 1], "."):
            obj = toks[k - 2] if k >= 2 else None
            if _word(obj) == "thisworkbook" or (_word(obj) == "me" and mod is self.book):
                return True
            if obj is not None and obj.kind == "id" and not (k >= 3 and _is_op(toks[k - 3], ".")):
                return _word(obj) in self._book_aliases(mod, toks[k].start)  # Set wb = ThisWorkbook
            if _is_op(obj, ")"):
                start = _call_start(toks, k - 2)
                return start is not None and self._own_book(mod, toks[start : k - 1])
            if obj is None or obj.kind == "nl" or (obj.kind == "op" and obj.text not in (")",)):
                return self._with_book(mod, k)  # .Worksheets(...) inside a With block
            return False
        return mod is self.book  # ThisWorkbook's own code: Worksheets(...) is its own

    def _own_book(self, mod: _Module, expr: list[_Tok]) -> bool:
        """``expr`` is the source workbook: ThisWorkbook, Workbooks("<its name>")."""
        words = [_word(t) or t.text for t in expr]
        if words[:2] == ["application", "."]:
            expr, words = expr[2:], words[2:]
        if words == ["thisworkbook"] or (words == ["me"] and mod is self.book):
            return True
        if words[:2] != ["workbooks", "("] or words[-1] != ")":
            return False
        if words[2:-1] == ["thisworkbook", ".", "name"]:
            return True
        return len(expr) == 4 and expr[2].kind == "str" and expr[2].text.casefold() == self.src_file.casefold()

    def _book_aliases(self, mod: _Module, pos: int) -> set[str]:
        """Names (casefolded) that stand for the source workbook at ``pos`` of ``mod``: variables
        and functions only ever set to it (``Set wb = ThisWorkbook``)."""
        if self._aliases is None:
            self._aliases = self._find_aliases()
        item = next((it for it in mod.items if it.start <= pos < it.end), None)
        key = mod.name.casefold()
        found = self._aliases.get(("", None), set()) | self._aliases.get((key, None), set())
        return found | (self._aliases.get((key, item.index), set()) if item is not None else set())

    def _find_aliases(self) -> dict[tuple[str, int | None], set[str]]:
        found: dict[tuple[str, int | None], set[str]] = {}
        other: set[tuple[tuple[str, int | None], str]] = set()
        sets: list[tuple[str, _Module, int, int, str, bool]] = []
        for key, mod in self.src.modules.items():
            for k, tok in enumerate(mod.toks[:-3]):
                if tok.kind != "id" or tok.text.casefold() != "set" or mod.toks[k + 1].kind != "id" or not _is_op(mod.toks[k + 2], "="):
                    continue
                if k and mod.toks[k - 1].kind != "nl" and not _is_op(mod.toks[k - 1], ":") and (
                    _word(mod.toks[k - 1]) not in ("then", "else")
                ):
                    continue
                end = k + 3
                while end < len(mod.toks) and mod.toks[end].kind != "nl" and not _is_op(mod.toks[end], ":"):
                    end += 1
                own = self._own_book(mod, mod.toks[k + 3 : end])
                if own or [_word(t) for t in mod.toks[k + 3 : end]] != ["nothing"]:
                    sets.append((key, mod, k, end, _word(mod.toks[k + 1]), own))
        books = {name for *_rest, name, own in sets if own}
        for key, mod, k, _end, name, own in sets:
            if name not in books:
                continue
            at = mod.toks[k].start
            item = next((it for it in mod.items if it.start <= at < it.end), None)
            scope: tuple[str, int | None] = (key, item.index if item is not None else None)
            if item is not None and name not in _local_names(mod, item):
                # A module's variable, or what the function returns.
                owner = next((it for it in mod.by_name.get(name, [])), None)
                public = name in self.src.public if owner is None else owner.names[name].public
                scope = ("" if public else key, None)
            if own:
                found.setdefault(scope, set()).add(name)
            else:
                other.add((scope, name))
        for where, name in other:
            found.get(where, set()).discard(name)
        return found

    def _with_book(self, mod: _Module, k: int) -> bool:
        """The innermost With block around token ``k`` is ``With ThisWorkbook``."""
        toks = mod.toks

        def statement_start(j: int) -> int:
            while j > 0 and toks[j - 1].kind != "nl" and not _is_op(toks[j - 1], ":"):
                j -= 1
            return j

        depth = 0
        j = statement_start(k) - 1
        while j >= 0:
            start = statement_start(j)
            first = _word(toks[start])
            second = _word(toks[start + 1]) if start + 1 < len(toks) else ""
            if first == "end" and second == "with":
                depth += 1
            elif first == "with":
                if depth == 0:
                    return (
                        any(_word(t) == "thisworkbook" for t in toks[start:j + 1])
                        or (mod is self.book and _word(toks[start + 1]) == "me")
                        or self._own_book(mod, toks[start + 1 : j + 1])
                        or (j == start + 1 and _word(toks[j]) in self._book_aliases(mod, toks[k].start))
                    )
                depth -= 1
            elif first in ("sub", "function", "property") or second in ("sub", "function", "property"):
                return False
            j = start - 1
        return False

    def _sheet_check(self, mod: _Module, k: int) -> None:
        """ThisWorkbook.Worksheets("Data") and ThisWorkbook.Names("Rate") are the source's own:
        that sheet or name comes along, and the string follows it if it is renamed.

        ThisWorkbook.Worksheets(1) picks a sheet by its place, which is not the same
        here (the copied sheets come after this file's own): the number becomes
        the copied sheet's name.
        """
        word = _word(mod.toks[k])
        if word not in ("worksheets", "sheets", "names") or not self._book_context(mod, k):
            return
        toks = mod.toks
        book = self.src_book
        if book is None:
            return
        collection = f"ThisWorkbook.{toks[k].text}"
        literal: tuple[_Module, _Tok] | None = None
        place: int | None = None  # a sheet picked by number: which one
        called = k + 1 < len(toks) and _is_op(toks[k + 1], "(")
        if called and k + 3 < len(toks) and _is_op(toks[k + 3], ")"):
            arg = toks[k + 2]
            if arg.kind in ("str", "num"):
                literal = (mod, arg)
            elif arg.kind == "id":
                literal = self._const_literal(mod, k + 2)
                if literal is None:
                    # Const N = 1 + 1: worked out here, never read as its first number.
                    place = self._const_integer(mod, k + 2)
        if literal is not None and literal[1].kind == "num":
            number = re.fullmatch(r"(\d+)[%&^]?", literal[1].text)
            place = int(number.group(1)) if number else -1
        if place is not None:
            if word == "names":
                return
            pool = book.sheets if word == "sheets" else [s for s in book.sheets if s.kind == "worksheet"]
            sheet = pool[place - 1] if 0 < place <= len(pool) else None
            if sheet is None:
                self.note(
                    f"{mod.name} reads {collection}({toks[k + 2].text}), which {self.src_file} does not have."
                )
            elif self._want_sheet(sheet):
                # The call's own token is rewritten (a constant may be used as a number elsewhere).
                at = toks[k + 2]
                self.sheet_indexes[(mod.name, at.start)] = (sheet, f"{collection}({at.text})")
            return
        if literal is None:
            if not called:
                if word != "names":
                    self.whole_collections.add((mod.name, collection))  # said if sheets are copied
                return
            if word != "names":
                self.computed.append((mod, k, collection))  # see _find_computed
            elif not self.all_names:
                self._note_worked_out(mod, collection)
            return
        owner, tok = literal
        if word == "names":
            found = next((n for n in book.names if n.local is None and n.name.casefold() == tok.text.casefold()), None)
            if found is not None and self.tgt_book is not None:
                self.def_names.setdefault((found.name.casefold(), None), found)
                self.book_strings[(owner.name, tok.start)] = ("name", tok.text)
            return
        sheet = book.sheet_named(tok.text)
        if sheet is not None and self._want_sheet(sheet):
            self.book_strings[(owner.name, tok.start)] = ("sheet", tok.text)

    def _note_worked_out(self, mod: _Module, collection: str) -> None:
        self.note(
            f"{mod.name} reads {collection} with a name worked out as it runs: "
            f"only the sheets and names the code spells out are copied (export everything "
            f"from {self.src_file} to bring them all)."
        )

    def _find_computed(self) -> bool:
        """The sheets code can mean that picks one by a name it works out: those named in a
        cell of a copied sheet (an index of templates), in a string of the copied code, or
        with the beginning the code spells out (``Worksheets("TPL_" & id)``)."""
        book = self.src_book
        if book is None or self.tgt_book is None or not (self.computed or self.whole_collections):
            return False
        before = len(self.sheets)
        named = {s.name.casefold(): s for s in book.worksheets()}

        def take(key: str) -> bool:
            if key not in self.sheets and not self._want_sheet(named[key]):
                return False
            self.found_sheets.add(key)
            return True

        for mod, k in list(self.seen_strings):
            tok = mod.toks[k]
            key = tok.text.casefold()
            if key in named and (mod.name, tok.start) not in self.book_strings and not _names_a_sheet_elsewhere(mod, k):
                self._node = self._node_of(mod, next((i for i in mod.items if i.start <= tok.start < i.end), None))
                if take(key):
                    self.book_strings[(mod.name, tok.start)] = ("sheet", tok.text)
        for mod, k, _collection in self.computed:
            toks = mod.toks
            first = toks[k + 2] if k + 3 < len(toks) and _is_op(toks[k + 3], "&") else None
            literal = None
            if first is not None and first.kind == "str":
                literal = first
            elif first is not None and first.kind == "id":
                found = self._const_literal(mod, k + 2)
                literal = found[1] if found is not None and found[1].kind == "str" else None
            if literal is not None and len(literal.text) > 1:
                self._node = self._node_of(mod, next((i for i in mod.items if i.start <= toks[k].start < i.end), None))
                for key in named:
                    if key.startswith(literal.text.casefold()):
                        take(key)
        if any(not _numeric_argument(mod, k) for mod, k, _collection in self.computed):
            for key, sheet in list(self.sheets.items()):
                self._node = ("sheet", key)
                for name in sorted((sc.cell_texts(book, sheet) & set(named)) - {key}):
                    if take(name):
                        self.cell_sheets.add(name)
        self._node = None
        return len(self.sheets) > before

    def _note_computed(self) -> None:
        """Say so when nothing tells which sheets a computed name can mean."""
        if self.tgt_book is None:
            return
        for mod, k, collection in self.computed:
            if self.found_sheets and not _numeric_argument(mod, k):
                continue
            own = len(self.tgt_book.sheets)
            self.note(
                f"{mod.name} picks a sheet with {collection}(…) worked out as it runs: if that is a number, "
                f"it counts {self.tgt_file}'s own {own} sheet(s) first here, so it finds a different sheet."
            )
            if not self.all_names:
                self._note_worked_out(mod, collection)

    def _sheet_closure(self) -> list[tuple[_Module, _Item]]:
        """What the copied sheets and names refer to: more sheets and names (taken here)
        and the worksheet functions their formulas call (returned, to collect)."""
        roots: list[tuple[_Module, _Item]] = []
        book = self.src_book
        if book is None or self.tgt_book is None:
            return roots
        changed = True
        while changed:
            changed = self._find_computed()
            for sheet in list(self.sheets.values()):
                if ("sheet", sheet.name.casefold()) not in self._scanned:
                    self._scanned.add(("sheet", sheet.name.casefold()))
                    self._node = ("sheet", sheet.name.casefold())
                    deps = sc.sheet_dependencies(book.part_text(sheet.part), sp.part_formulas(book.draft, sheet.part))
                    changed |= self._take(deps, roots, sheet.index)
                    # Macros the shapes on the sheet run are run by name, as a callback is.
                    for word in sp.part_macros(book.draft, sheet.part):
                        for mod, item in self.src.public.get(word, []):
                            if item.names[word].what == "proc":
                                self._uses(("item", mod.name.casefold(), item.index))
                                self.forced.add((mod.name.casefold(), word))
                                roots.append((mod, item))
                    self._node = None
            for key, name in list(self.def_names.items()):
                if ("name", key) not in self._scanned:
                    self._scanned.add(("name", key))
                    changed |= self._take(sc.scan_formula(name.formula), roots, name.local)
            wanted = set(self.sheets)
            for name in book.names:
                key = (name.name.casefold(), name.local)
                if key in self.def_names or name.placeholder:
                    continue
                if name.local is not None:
                    owner = book.sheets[name.local] if name.local < len(book.sheets) else None
                    take = owner is not None and owner.name.casefold() in wanted
                else:
                    info = sc.scan_formula(name.formula)
                    refs = info.sheets()
                    take = not info.external and (self.all_names or bool(refs and refs <= wanted))
                if take:
                    self.def_names[key] = name
                    changed = True
        return roots

    def _take(self, info: sc.FormulaInfo, roots: list[tuple[_Module, _Item]], local: int | None) -> bool:
        book = self.src_book
        assert book is not None
        changed = False
        for name in info.sheets():
            sheet = book.sheet_named(name)
            if sheet is not None and name not in self.sheets and self._want_sheet(sheet):
                changed = True
        for word in info.names():
            found = next(
                (n for n in book.names if n.name.casefold() == word and n.local == local and local is not None),
                None,
            ) or next((n for n in book.names if n.name.casefold() == word and n.local is None), None)
            if found is not None and not found.placeholder:
                key = (found.name.casefold(), found.local)
                if key not in self.def_names:
                    self.def_names[key] = found
                    changed = True
        for word in info.functions():
            if ("function", word) in self._scanned:
                continue
            self._scanned.add(("function", word))
            for mod, item in self.src.public.get(word, []):
                if item.names[word].what == "proc":
                    self._uses(("item", mod.name.casefold(), item.index))
                    roots.append((mod, item))
        return changed

    def _decide_sheet_names(self, modules: _Namer) -> None:
        """Names here for the copied sheets, their code names, and the copied names."""
        if (not self.sheets and not self.def_names) or self.tgt_book is None:
            return
        taken = {s.name.casefold() for s in self.tgt_book.sheets}
        for key, here in self.earlier.sheets.items():
            if key in self.sheets:
                self.sheet_names[key], self.sheet_codes[key] = here.name, here.code_name
        stem = re.sub(r"[\[\]:*?/\\']", "", Path(self.src_file).stem).strip() or "Copy"
        for sheet in sorted(self.sheets.values(), key=lambda s: s.index):
            if sheet.name.casefold() in self.sheet_names:
                continue  # its earlier copy
            new, n = sheet.name, 1
            while new.casefold() in taken or sc.valid_sheet_name(new) is not None:
                tail = f" ({stem})" if n == 1 else f" ({stem} {n})"
                tail = tail[-(sc.MAX_SHEET_NAME - 1):]
                new = sheet.name[: sc.MAX_SHEET_NAME - len(tail)].rstrip() + tail
                n += 1
            taken.add(new.casefold())
            self.sheet_names[sheet.name.casefold()] = new
            if new != sheet.name:
                self.plan.renames.append(("sheet", sheet.name, new))
        by_sheet = {s.name.casefold(): key for key, s in self.sheet_modules.items()}
        for sheet in sorted(self.sheets.values(), key=lambda s: s.index):
            key = by_sheet.get(sheet.name.casefold())
            if sheet.name.casefold() in self.sheet_codes:
                continue
            if key is not None:
                self.sheet_codes[sheet.name.casefold()] = self.module_names[key]
                continue
            stem_code = re.sub(r"[^A-Za-z0-9_]", "", sheet.code_name or sheet.name)
            stem_code = stem_code if stem_code[:1].isalpha() else "Sheet" + stem_code
            code = modules.fresh(stem_code, limit=MAX_MODULE_NAME)
            self.sheet_codes[sheet.name.casefold()] = code
            if code != (sheet.code_name or code):
                self.plan.renames.append(("sheet code name", sheet.code_name, code))
        self._decide_table_names()
        taken_names = {n.name.casefold() for n in self.tgt_book.names if n.local is None}
        for (key, local), name in list(self.def_names.items()):
            if local is not None:
                continue
            if name.builtin:
                if key in taken_names:
                    del self.def_names[(key, local)]  # this workbook's own setting stays
                continue
            here = self._earlier_name(name)
            if here is not None:
                if here != name.name:
                    self.name_names[key] = here
                continue
            new, n = name.name, 1
            while new.casefold() in taken_names:
                new = f"{name.name}{self.suffix}" if n == 1 else f"{name.name}{self.suffix}{n}"
                n += 1
            taken_names.add(new.casefold())
            if new != name.name:
                self.name_names[key] = new
                self.plan.renames.append(("name", name.name, new))

    def _earlier_name(self, name: sc.DefinedName) -> str | None:
        """What the copy of defined name ``name`` that an earlier export made is called here."""
        assert self.tgt_book is not None
        if not self.earlier:
            return None
        sheets = {here.name.casefold() for here in self.earlier.sheets.values()}
        found: list[str] = []
        for here in self.tgt_book.names:
            same = here.name.casefold() == name.name.casefold()
            if here.local is not None or not (
                same or re.fullmatch(re.escape(name.name + self.suffix) + r"\d*", here.name, re.IGNORECASE)
            ):
                continue
            refs = sc.scan_formula(here.formula).sheets()
            plain = re.sub(re.escape(self.suffix) + r"\d*\b", "", here.formula)  # as it was before renames
            if (refs and refs <= sheets) or (not refs and (not same or plain == name.formula)):
                found.append(here.name)
        if len(found) > 1:  # several copies: the one that the copy to update uses
            used = self._names_in_earlier()
            found = [n for n in found if n.casefold() in used] or found
        return min(found, key=len, default=None)

    def _names_in_earlier(self) -> set[str]:
        """The words in the code and on the sheets of the earlier copy, casefolded."""
        assert self.tgt_book is not None
        earlier = self.earlier
        modules = [*earlier.modules.values(), *earlier.classes.values(), *earlier.forms.values()]
        used = {tok.text.casefold() for mod in modules for tok in mod.toks if tok.kind in ("id", "str")}
        for sheet in earlier.sheets.values():
            used |= {word.casefold() for word in re.findall(r"[^\W\d][\w.]*", self.tgt_book.part_text(sheet.part))}
        return used

    def _decide_table_names(self) -> None:
        """A table's name is unique in a workbook: a clash gets a new one, which code and formulas follow."""
        assert self.tgt_book is not None and self.src_book is not None
        ours = {here.part for key, here in self.earlier.sheets.items() if key in self.sheets}
        taken = {n.name.casefold() for n in self.tgt_book.names if n.local is None}
        for sheet in self.tgt_book.sheets:
            if sheet.part and sheet.part not in ours:
                taken |= {t.casefold() for t in sp.sheet_tables(self.target, sheet.part)}
        for sheet in sorted(self.sheets.values(), key=lambda s: s.index):
            for table in sp.sheet_tables(self.source, sheet.part):
                new, n = table, 1
                while new.casefold() in taken:
                    new, n = f"{table}{self.suffix}{n if n > 1 else ''}", n + 1
                taken.add(new.casefold())
                if new != table:
                    self.table_names[table.casefold()] = new
                    self.plan.renames.append(("table", table, new))

    def _write_sheets(self, draft: DocumentDraft) -> None:
        """The copied worksheets and defined names (names come along without any sheet too)."""
        if (not self.sheets and not self.def_names) or self.src_book is None:
            return
        target_book = sc.book_of(draft)
        if target_book is None:
            return
        by_sheet = {s.name.casefold(): key for key, s in self.sheet_modules.items()}
        names = [
            (n, self.name_names.get(n.name.casefold(), n.name) if n.local is None else n.name)
            for n in self.def_names.values()
        ]
        functions = {
            nk: new for (k, nk), new in self.symbol_names.items() if self.src.modules[k].kind == "standard"
        }
        copies: list[sc.SheetCopy] = []
        kept: dict[str, str] = {}
        for sheet in sorted(self.sheets.values(), key=lambda s: s.index):
            sheet_key = sheet.name.casefold()
            code, name = self.sheet_codes[sheet_key], self.sheet_names[sheet_key]
            here = target_book.sheet_named(name) if sheet_key in self.earlier.sheets else None
            digest = sc.sheet_digest(self.src_book, sheet, self._sheet_renames(sheet, functions))
            key = by_sheet.get(sheet_key)
            body, header = "", ""
            if key is not None:
                mod = self.src.modules[key]
                body = self._rewrite(mod, 0, len(mod.body)).lstrip("\n")
                header = mod.draft.hidden_header or ""
            body = f"{links.marker(self.src_file, links.SHEET, sheet.name, digest)}\n{body}"
            was = f" (from {sheet.name})" if name != sheet.name else ""
            existing = draft.find_current(code) if here is not None else None
            if here is not None and existing is not None:
                same = self.earlier.digests.get(sheet_key) == digest
                changed = self._rewrite_module(existing, body) or not same
                self.pieces[("sheet", sheet_key)] = UPDATE if changed else SAME
                (self.plan.updates if changed else self.plan.unchanged).append(f"Worksheet {name}{was}")
                if same:
                    kept[sheet_key] = name
                    continue
            else:
                if "attribute vb_base" not in header.casefold():
                    header = _SHEET_HEADER
                module = _new_sheet_module(code, body, replace_vb_name(header, code))
                draft.modules.append(module)
                self.new_modules[key or f"sheet:{sheet_key}"] = module
                self.pieces[("sheet", sheet_key)] = NEW
                self.plan.summary.append(f"Worksheet {name}{was}, code module {code}")
            copies.append(sc.SheetCopy(sheet, name, code, here))
        renamed = {key: new for key, new in self.sheet_names.items() if key in self.cell_sheets}
        try:
            notes = sc.copy_into(
                self.src_book, target_book, copies, names, functions=functions, known=kept,
                macros=functions, tables=self.table_names,
                cells={k: v for k, v in renamed.items() if v.casefold() != k},
            )
        except (sc.SheetCopyError, rs.RibbonEditError) as exc:
            self.plan.problems.append(str(exc))
            return
        for text in notes:
            self.note(text)
        for name, collection in sorted(self.whole_collections) if self.sheets else ():
            self.note(
                f"{name} goes through {collection} as a whole (a count or a loop): here that also "
                f"includes {self.tgt_file}'s own sheets."
            )
        have = {(n.name.casefold(), n.local) for n in target_book.names}
        shown = sorted(
            (new for n, new in names if not n.builtin and (n.local is not None or (new.casefold(), None) not in have)),
            key=str.casefold,
        )
        if shown and (copies or any(n.local is None for n, _new in names)):
            self.pieces[("names",)] = NEW
            self.plan.summary.append(f"Defined names: {', '.join(shown)}")
        self.plan.new_module_ids += [
            m.id for m in self.new_modules.values()
            if m.id not in self.plan.new_module_ids and self.target.module_by_id(m.id) is None
        ]

    def _sheet_renames(self, sheet: sc.Sheet, functions: dict[str, str]) -> str:
        """How the formulas and shapes of ``sheet`` are rewritten here, as one text."""
        assert self.src_book is not None
        info = sc.sheet_dependencies(self.src_book.part_text(sheet.part), sp.part_formulas(self.source, sheet.part))
        maps = {**self.table_names, **self.name_names}
        words = [(w, maps[w]) for w in sorted(info.names()) if w in maps]
        words += [(w, self.sheet_names[w]) for w in sorted(info.sheets()) if w in self.sheet_names]
        used = set(info.functions()) | sp.part_macros(self.source, sheet.part)
        words += [(w, functions[w]) for w in sorted(used) if w in functions]
        if self.cell_sheets:
            words += [(w, self.sheet_names[w]) for w in sorted(self.cell_sheets & sc.cell_texts(self.src_book, sheet))]
        return ";".join(f"{old}={new}" for old, new in words if old != new.casefold())

    def _rewrite_module(self, module: ModuleDraft, body: str) -> bool:
        """Give a module that is here already this code; True when that changes it."""
        if module.body == body:
            return False
        module.body = body
        if module.id not in self.plan.changed_module_ids:
            self.plan.changed_module_ids.append(module.id)
        return True

    def _statement_words(self, mod: _Module, k: int) -> set[str]:
        words: set[str] = set()
        j = k - 1
        while j >= 0 and mod.toks[j].kind != "nl" and not _is_op(mod.toks[j], ":"):
            if mod.toks[j].kind == "id":
                words.add(mod.toks[j].text.casefold())
            j -= 1
        return words

    def _string_ref(self, mod: _Module, k: int, add_item) -> None:
        tok = mod.toks[k]
        value = tok.text
        if not value or (mod.name, tok.start) in self.macro_strings:
            return  # empty, or already known to name a macro (a constant joined into ribbon XML)
        if _argument_of(mod, k)[0] == "listobjects":
            self.book_strings.setdefault((mod.name, tok.start), ("table", value))
            return
        if value.casefold() in self.src_ids:
            self.id_strings.add((mod.name, tok.start))
            return
        markup = self.builds_menus and (bool(_MARKUP_RE.search(value)) or self._joined_into_markup(mod, k))
        kept = self._xml_callback_targets(mod, value, data=True)  # XML data: <job onAction="Proc">
        if not markup:
            kept |= self._xml_callback_targets(mod, value)  # an XPath query, or no menu to run it
        for _owner, proc_key, _items in kept.values():
            self.attr_strings.add((mod.name, value, proc_key))
        if markup and self._xml_callbacks(mod, tok, add_item):
            return  # menu XML, or just an attribute of it (' onAction="Pick"'), naming a callback
        match = _MACRO_STRING_RE.match(value)
        if match is not None and self._after_callback_attr(mod, k) and self._macro_string(mod, tok, match, add_item):
            return  # a callback name joined into built ribbon XML after onAction="
        book = match.group("book") if match else None
        runs = match is not None and (
            book is not None or bool(self._statement_words(mod, k) & _MACRO_RUNNERS)
        )
        if runs and match is not None and self._macro_string(mod, tok, match, add_item):
            return
        if self.src_file.casefold() in value.casefold():
            self.note(f'{mod.name} has the string "{value}", which still names {self.src_file}.')
        elif match is not None and match.group("mod") is None and book is None:
            key = value.casefold()
            candidates = mod.by_name.get(key, []) + [it for _m, it in self.src.public.get(key, [])]
            if any(it.names[key].what == "proc" for it in candidates):
                self.loose_strings.add((mod.name, value))

    def _xml_callbacks(self, mod: _Module, tok: _Tok, add_item) -> bool:
        """Ribbon XML in a string (what a getContent callback returns): its callbacks come
        along and get new names like every callback; True when it names one."""
        found: dict[str, tuple[_Module, str]] = {}
        for key, (owner, proc_key, items) in self._xml_callback_targets(mod, tok.text).items():
            for item in items:
                add_item(owner, item)
            self.forced.add((owner.name.casefold(), proc_key))
            found[key] = (owner, proc_key)
        if found:
            self.xml_strings[(mod.name, tok.start)] = found
        return bool(found)

    def _xml_callback_targets(
        self, mod: _Module, text: str, *, data: bool = False
    ) -> dict[str, tuple[_Module, str, list[_Item]]]:
        """The source procedures that callback attributes in ``text`` name (onAction="Proc"),
        by the attribute's value (casefolded): those of menu markup, or with ``data`` the
        others (an XPath query, an attribute of a <job> element)."""
        found: dict[str, tuple[_Module, str, list[_Item]]] = {}
        for match in _XML_CALLBACK_RE.finditer(text):
            if _menu_attribute(text, match) == data:
                continue
            value = match.group("value")
            mod_name, _dot, proc = value.rpartition(".")
            proc_key = proc.casefold()
            if mod_name:
                owner = self.src.modules.get(mod_name.casefold())
                items = owner.by_name.get(proc_key, []) if owner is not None else []
            else:
                owner, items = mod, mod.by_name.get(proc_key, [])
                if not items:
                    public = self.src.public.get(proc_key, [])
                    owner = public[0][0] if public else None
                    items = [it for m, it in public if m is owner]
            items = [it for it in items if it.names[proc_key].what == "proc"]
            if owner is None or owner.kind != "standard" or not items:
                continue
            found[value.casefold()] = (owner, proc_key, items)
        return found

    def _joined_into_markup(self, mod: _Module, k: int) -> bool:
        """True when the string at token ``k`` becomes part of XML markup its procedure builds.

        It is joined (``&``) with a string holding an element tag, or with (or assigned to) a
        variable the procedure puts markup in: the VBA string ``' onAction="Pick"'`` between
        ``"<button"`` and ``"/>"``, or appended with ``xml = xml & ...``. A string used any other way,
        such as an XPath query passed to ``SelectNodes``, is not markup, whatever it says.
        """
        toks = mod.toks
        lo = k
        while lo > 0 and toks[lo - 1].kind != "nl" and not _is_op(toks[lo - 1], ":"):
            lo -= 1
        hi = k + 1
        while hi < len(toks) and toks[hi].kind != "nl" and not _is_op(toks[hi], ":"):
            hi += 1
        # The operand list around k: up to the enclosing bracket, a "," or an "=".
        a, depth = k, 0
        while a > lo:
            tok = toks[a - 1]
            if _is_op(tok, ")"):
                depth += 1
            elif _is_op(tok, "("):
                if depth == 0:
                    break
                depth -= 1
            elif depth == 0 and (_is_op(tok, ",") or _is_op(tok, "=") or _is_op(tok, ":=")):
                break
            a -= 1
        b, depth = k + 1, 0
        while b < hi:
            tok = toks[b]
            if _is_op(tok, "("):
                depth += 1
            elif _is_op(tok, ")"):
                if depth == 0:
                    break
                depth -= 1
            elif depth == 0 and (_is_op(tok, ",") or _is_op(tok, "=")):
                break
            b += 1
        joined = any(_is_op(toks[j], "&") for j in range(a, b))
        # An element of ``Array(...)``: the elements are joined (``Join(Array(...), "")``).
        opened, depth = k, 0
        while opened > lo and depth >= 0:
            opened -= 1
            depth += _is_op(toks[opened], ")") - _is_op(toks[opened], "(")
        if depth < 0 and opened > lo and _word(toks[opened - 1]) == "array":
            a, b, depth = opened + 1, opened + 1, 0
            while b < hi and depth >= 0:
                depth += _is_op(toks[b], "(") - _is_op(toks[b], ")")
                b += 1
            if depth < 0:
                b -= 1  # stop before the closing bracket
            joined = True
        # ``[Set|Let] target = <the operands>``, ``target(i) = ...``
        head = [t for t in toks[lo:a] if _word(t) not in ("let", "set")]
        assigned = _assignment(head)
        target = assigned[0] if assigned is not None and assigned[1] == len(head) else ""
        if not joined and not target:
            return False  # a string by itself: an argument, a comparison
        if any(toks[j].kind == "str" and _MARKUP_RE.search(toks[j].text) for j in range(a, b)):
            return True
        names = {target} if target else set()
        names |= {
            toks[j].text.casefold()
            for j in range(a, b)
            if toks[j].kind == "id" and not (j + 1 < b and (_is_op(toks[j + 1], "(") or _is_op(toks[j + 1], "$")))
        }
        return bool(names & self._markup_variables(mod, toks[k].start))

    def _markup_variables(self, mod: _Module, pos: int) -> set[str]:
        """Names (casefolded) the procedure at ``pos`` assigns XML markup to: ``xml = "<menu>"``,
        and, in turn, ``content = xml & "</menu>"``."""
        item = next((it for it in mod.items if it.start <= pos < it.end), None)
        if item is None:
            return set()
        key = (mod.name, item.index)
        known = self._markup_vars.get(key)
        if known is not None:
            return known
        assignments: list[tuple[str, list[_Tok]]] = []
        statement: list[_Tok] = []
        for k in list(mod.token_range(item.start, item.end)) + [None]:
            tok = mod.toks[k] if k is not None else None
            if tok is not None and tok.kind != "nl" and not _is_op(tok, ":"):
                statement.append(tok)
                continue
            words = [t for t in statement if _word(t) not in ("let", "set")] if statement[:1] else []
            assigned = _assignment(words)
            if assigned is not None and assigned[1] < len(words):
                assignments.append((assigned[0], words[assigned[1]:]))  # xml = ..., parts(0) = ...
            statement = []
        found: set[str] = set()
        changed = True
        while changed:
            changed = False
            for name, rhs in assignments:
                if name in found:
                    continue
                if any(
                    (t.kind == "str" and _MARKUP_RE.search(t.text)) or (t.kind == "id" and t.text.casefold() in found)
                    for t in rhs
                ):
                    found.add(name)
                    changed = True
        self._markup_vars[key] = found
        return found

    def _after_callback_attr(self, mod: _Module, k: int) -> bool:
        """True when token ``k`` is joined (``&``) right after a string that ends in a ribbon
        callback attribute (``<button onAction="``), with any ``Chr(34)`` or quote strings
        between, and that string is markup (see ``_joined_into_markup``): what ``k`` holds is
        the name of the callback that XML runs. ``"//job[onAction='" & name`` is a query."""
        toks = mod.toks
        j = k - 1
        while j > 0 and _is_op(toks[j], "&"):
            j -= 1
            tok = toks[j]
            if tok.kind == "str":
                attr = _CALLBACK_ATTR_END_RE.search(tok.text)
                if attr is not None:
                    if not self.builds_menus or not _menu_attribute(tok.text, attr):
                        return False
                    return bool(_MARKUP_RE.search(tok.text)) or self._joined_into_markup(mod, j)
                if tok.text not in ('"', "'"):
                    return False
                j -= 1
                continue
            # Chr(34) / Chr$(34) / ChrW(39)
            if not (_is_op(tok, ")") and j >= 3 and _is_op(toks[j - 2], "(")):
                return False
            number, name = toks[j - 1], toks[j - 3]
            if _is_op(name, "$") and j >= 4:
                name = toks[j - 4]
                j -= 1
            if number.kind != "num" or number.text not in ("34", "39") or _word(name) not in ("chr", "chrw"):
                return False
            j -= 4
        return False

    def _callback_constant(self, mod: _Module, k: int, add_item) -> None:
        """A constant joined into built ribbon XML after ``onAction="`` names the callback."""
        if _word(mod.toks[k]) in ("chr", "chrw") or not self._after_callback_attr(mod, k):
            return  # Chr(34): the quote before the name
        literal = self._const_literal(mod, k)
        match = _MACRO_STRING_RE.match(literal[1].text) if literal and literal[1].kind == "str" else None
        if literal is not None and match is not None and self._macro_string(literal[0], literal[1], match, add_item):
            self.loose_strings.discard((literal[0].name, literal[1].text))  # seen before this use
            return
        self.note(
            f"{mod.name} builds ribbon XML whose callback name is worked out as it runs "
            f"({mod.toks[k].text}): if it names a copied macro, give it the macro's new name."
        )

    def _macro_string(self, mod: _Module, tok: _Tok, match: re.Match, add_item) -> bool:
        """A string that runs a source macro by name; True when it was recognised."""
        proc_key = match.group("proc").casefold()
        mod_name = match.group("mod")
        owner: _Module | None = mod
        if mod_name is not None:
            owner = self.src.modules.get(mod_name.casefold())
            items = owner.by_name.get(proc_key, []) if owner is not None else []
        else:
            items = mod.by_name.get(proc_key, [])
            if not items:
                found = self.src.public.get(proc_key, [])
                owner = found[0][0] if found else None
                items = [it for m, it in found if m is owner]
        items = [it for it in items if it.names[proc_key].what == "proc"]
        if owner is None or not items or owner.kind != "standard":
            return False
        for item in items:
            add_item(owner, item)
        self.forced.add((owner.name.casefold(), proc_key))
        self.macro_strings[(mod.name, tok.start)] = (owner, proc_key, match.group("book"), mod_name)
        return True

    def _stateful(self, mod: _Module, item: _Item) -> bool:
        """True when ``item`` holds or reaches module-level state: a variable, a ``Static``
        local, or a procedure (followed transitively) that uses one.

        Such code is never swapped for an identical copy the target already has: the copy
        would read and write the target's state (or an earlier copy's), not its own.
        """
        key = (mod.name.casefold(), item.index)
        known = self._stateful_items.get(key)
        if known is not None:
            return known
        self._stateful_items[key] = False  # a cycle adds nothing
        if item.kind == "decl":
            found = any(n.what == "var" for n in item.names.values())
        else:
            span = mod.token_range(item.start, item.end)
            found = any(_word(mod.toks[k]) == "static" for k in span) or self._uses_state(mod, span)
        self._stateful_items[key] = found
        return found

    def _uses_state(self, mod: _Module, span: range) -> bool:
        """True when the code in ``span`` uses a standard module's state (see ``_stateful``)."""
        for k in span:
            if mod.toks[k].kind != "id":
                continue
            for ref in self.src.resolve(mod, k):
                if ref.item is None or ref.module.kind != "standard" or ref.item.kind == "option":
                    continue
                if self._stateful(ref.module, ref.item):
                    return True
        return False

    def _same_here(self, mod: _Module, span: range, tmod: _Module, tspan: range, alias: tuple[str, str] = ("", "")) -> bool:
        """True when the source code at ``span`` of ``mod`` does the same in the target at
        ``tspan`` of ``tmod``: the same tokens, and every procedure, constant, type or class
        of the source they use is the same code in the target (followed through what that
        uses in turn). ``Quote = BaseRate`` is not the same where BaseRate is another number.

        ``alias`` (source name, target name, casefolded) is one name allowed to differ: an
        earlier export's copy of the code under its new name.
        """
        if len(span) != len(tspan):
            return False
        for k, tk in zip(span, tspan):
            s, t = mod.toks[k], tmod.toks[tk]
            if s.kind != t.kind:
                return False
            if s.kind == "str":
                if s.text != t.text:
                    return False
                value = s.text.casefold()
                named = _MACRO_STRING_RE.match(s.text)
                if (
                    value in self.src_ids
                    or _XML_CALLBACK_RE.search(s.text)
                    or (named and named.group("proc").casefold() in self.src.public)
                    or (named and any(it.kind == "proc" for it in mod.by_name.get(named.group("proc").casefold(), [])))
                ):
                    return False  # names a macro or control the export may rename
                continue
            if s.text.casefold() != t.text.casefold() and (s.text.casefold(), t.text.casefold()) != alias:
                return False
            if s.kind != "id" or s.text.casefold() == alias[0]:
                continue
            for ref in self.src.resolve(mod, k):
                theirs = self.tgt.resolve(tmod, tk)
                if ref.item is None:
                    if ref.module.kind == "class":
                        if not any(r.item is None and self._same_class(ref.module, r.module) for r in theirs):
                            return False
                    elif ref.module.kind != "standard" or not any(r.item is None and r.module.kind == "standard" for r in theirs):
                        return False  # a sheet, a form, the workbook: not the target's
                elif ref.module.kind == "standard":
                    if not any(
                        r.item is not None and r.module.kind == "standard" and self._same_item(ref.module, ref.item, r.module, r.item)
                        for r in theirs
                    ):
                        return False
                elif not (ref.module is mod and any(r.module is tmod and r.item is not None and r.item.index == ref.item.index for r in theirs)):
                    return False  # a member of a sheet, form or the workbook, or not the same one here
        return True

    def _same_item(self, mod: _Module, item: _Item, tmod: _Module, titem: _Item) -> bool:
        """Source ``item`` and target ``titem`` are the same code, using the same code (see ``_same_here``)."""
        key = ("item", mod.name.casefold(), item.index, tmod.name.casefold(), titem.index)
        known = self._same_cache.get(key)
        if known is not None:
            return known
        self._same_cache[key] = True  # a cycle: as the same so far
        same = (
            item.kind == titem.kind
            and set(item.names) == set(titem.names)
            and _item_code(mod, item) == _item_code(tmod, titem)
            and not self._stateful(mod, item)
            and self._same_here(
                mod, mod.token_range(item.code_start, item.end), tmod, tmod.token_range(titem.code_start, titem.end)
            )
        )
        self._same_cache[key] = same
        return same

    def _same_class(self, mod: _Module, tmod: _Module) -> bool:
        """Source class ``mod`` and target class ``tmod`` are the same code, using the same code."""
        key = ("class", mod.name.casefold(), -1, tmod.name.casefold(), -1)
        known = self._same_cache.get(key)
        if known is not None:
            return known
        self._same_cache[key] = True
        same = (
            tmod.kind == "class"
            and _normalized(tmod.body) == _normalized(mod.body)
            and not self._uses_state(mod, range(len(mod.toks)))
            and self._same_here(mod, range(len(mod.toks)), tmod, range(len(tmod.toks)))
        )
        self._same_cache[key] = same
        return same

    def _reusable(self, mod: _Module, item: _Item) -> str | None:
        """Target module holding an identical public copy of ``item``, if any: the same code,
        using the same code (``_same_here``)."""
        if item.kind == "option" or not item.names or not all(n.public for n in item.names.values()):
            return None
        code = _item_code(mod, item)
        key = next(iter(item.names))
        for tmod, titem in self.tgt.public.get(key, []):
            if (tmod.name.casefold(), key) not in self._mapped and self._same_item(mod, item, tmod, titem):
                return tmod.name
        if len(item.names) != 1:
            return None
        # A copy an earlier export made: the same code under its new name (Name_Suffix).
        name = item.names[key].name
        for tkey, entries in self.tgt.public.items():
            if tkey == key or not tkey.startswith(key):
                continue
            for tmod, titem in entries:
                if set(titem.names) != {tkey} or (tmod.name.casefold(), tkey) in self._mapped:
                    continue
                other = titem.names[tkey].name
                renamed = re.sub(
                    rf"(?<![\w]){re.escape(other)}(?![\w])", name, _item_code(tmod, titem), flags=re.IGNORECASE
                )
                if _normalized(renamed) == code and self._same_here(
                    mod,
                    mod.token_range(item.code_start, item.end),
                    tmod,
                    tmod.token_range(titem.code_start, titem.end),
                    alias=(key, tkey),
                ):
                    self.symbol_names[(mod.name.casefold(), key)] = other
                    return tmod.name
        return None

    def _state_ref(self, mod: _Module, k: int) -> None:
        """Note a string (or a constant holding one) that names state both add-ins would
        share: registry settings, toolbars and their tags, keyboard shortcuts."""
        role = _state_role(mod, k)
        if role is None:
            return
        tok = mod.toks[k]
        if tok.kind == "id":
            literal = self._const_literal(mod, k)
            if literal is None:
                return
            owner, tok = literal
        else:
            owner = mod
        if role == "onkey":
            self.shortcuts.add(tok.text)
            return
        self.state_refs[(owner.name, tok.start)] = (role, tok.text)

    def _const_value(self, mod: _Module, k: int) -> tuple[_Module, list[_Tok]] | None:
        """The tokens of the expression a constant used at token ``k`` is set to."""
        for ref in self.src.resolve(mod, k):
            item = ref.item
            if item is None or item.names[ref.name].what != "const":
                continue
            toks = [ref.module.toks[j] for j in ref.module.token_range(item.code_start, item.end)]
            for j, t in enumerate(toks):
                if t.kind == "id" and t.text.casefold() == ref.name:
                    rest = toks[j + 1 :]
                    eq = next((i for i, x in enumerate(rest) if _is_op(x, "=")), None)
                    if eq is None:
                        return None
                    value: list[_Tok] = []
                    depth = 0
                    for x in rest[eq + 1 :]:
                        if x.kind == "nl" or _is_op(x, ":") or (depth == 0 and _is_op(x, ",")):
                            break
                        depth += _is_op(x, "(") - _is_op(x, ")")
                        value.append(x)
                    return ref.module, value
        return None

    def _const_literal(self, mod: _Module, k: int) -> tuple[_Module, _Tok] | None:
        """The string (or number) a constant used at token ``k`` is set to, when it is
        set to that literal alone (``Const N = 1 + 1`` is not the literal 1)."""
        found = self._const_value(mod, k)
        if found is None:
            return None
        owner, value = found
        if len(value) == 1 and value[0].kind in ("str", "num"):
            return owner, value[0]
        return None

    def _const_integer(self, mod: _Module, k: int, depth: int = 0) -> int | None:
        """The whole number a constant used at token ``k`` works out to, when its value is
        integer arithmetic (``+ - * \\``, brackets) on numbers and such constants."""
        found = self._const_value(mod, k) if depth < 8 else None
        if found is None:
            return None
        owner, value = found
        pieces: list[int | str] = []
        for x in value:
            if x.kind == "num":
                number = re.fullmatch(r"(\d+)[%&^]?", x.text)
                if number is None:
                    return None
                pieces.append(int(number.group(1)))
            elif x.kind == "op" and x.text in ("+", "-", "*", "\\", "(", ")"):
                pieces.append(x.text)
            elif x.kind == "id":
                inner = self._const_integer(owner, bisect.bisect_left(owner.starts, x.start), depth + 1)
                if inner is None:
                    return None
                pieces.append(inner)
            else:
                return None
        return _integer_arithmetic(pieces)

    def _decide_state_names(self) -> None:
        stem = Path(self.tgt_file).stem
        bars = {value.casefold() for role, value in self.state_refs.values() if role == "bar_new"}
        chosen: dict[tuple[str, str], str] = {}
        here = [t for m in self.earlier.modules.values() for t in m.toks]
        for key, (role, value) in self.state_refs.items():
            if not value or (role == "bar_ref" and value.casefold() not in bars):
                continue  # a built-in toolbar ("Cell", "Worksheet Menu Bar" ...)
            kind = "toolbar" if role in ("bar_new", "bar_ref") else role
            if (kind, value.casefold()) not in chosen:
                new = f"{value} ({stem})" if kind == "toolbar" else value + self.suffix
                chosen[(kind, value.casefold())] = new
                label = {"setting": "registry settings", "toolbar": "toolbar", "tag": "control tag"}[kind]
                if not (self.earlier and any(t.kind == "str" and t.text == new for t in here)):
                    self.plan.renames.append((label, value, new))
            self.state_names[key] = chosen[(kind, value.casefold())]
        for key in sorted(self.shortcuts, key=str.casefold):
            mine = any(key in _shortcuts_of(mod) for mod in self.tgt.modules.values())
            self.note(
                f'The copied code sets the keyboard shortcut "{key}", as {self.src_file} does'
                + (" and this file already does" if mine else "")
                + ": with both loaded, the add-in loaded last gets it."
            )

    # -- 3. names -----------------------------------------------------------------------------------

    def _decide_names(self, subtree: list[rs.RibbonElement]) -> None:
        tgt_public = set(self.tgt.public)
        tgt_modules = set(self.tgt.modules)
        tgt_callbacks = {
            rs.split_callback_name(entry.callback.name)[1].casefold()
            for entry in rs.ribbon_entries(self.target)
        }
        tgt_codes = {s.code_name.casefold() for s in self.tgt_book.sheets if s.code_name} if self.tgt_book else set()
        modules = _Namer(tgt_modules | tgt_public | tgt_callbacks | tgt_codes, self.suffix)
        interfaces = self._interfaces()
        self._keep_names()
        for key in [*self.selected, *sorted(self.whole), *sorted(self.forms), *sorted(self.sheet_modules)]:
            mod = self.src.modules[key]
            if key in self.module_names:
                continue  # its earlier copy
            # VBA splits Interface_Member at the first underscore: an interface's new name has none.
            suffix = self.suffix.replace("_", "") if key in interfaces else None
            new = modules.fresh(mod.name, limit=MAX_MODULE_NAME, suffix=suffix)
            for _attempt in range(5):
                if validate_module_name(new, self.target) is None:
                    break
                new = modules.fresh(mod.name, force=True, limit=MAX_MODULE_NAME, suffix=suffix)
            self.module_names[key] = new
            if new != mod.name:
                self.plan.renames.append(("module", mod.name, new))

        stem = ""
        if self.book is not None:
            stem = re.sub(r"[^A-Za-z0-9]", "", Path(self.src_file).stem)[:18] or "Imported"
            stem = stem if stem[0].isalpha() else "A" + stem
            avoid = set(self.src.modules) | set(self.src.public)
            if self.earlier.book_class is not None:
                self.book_class = self.earlier.book_class.name
            if self.earlier.book_class is not None and self.earlier.book_module is not None:
                self.book_module = self.earlier.book_module.name
        if self.book is not None and not self.book_class:
            self.book_class = modules.fresh(stem + self.host_book.class_end, limit=MAX_MODULE_NAME)
        if self.book is not None and not self.book_module:
            self.book_module = modules.fresh(stem + "Startup", limit=MAX_MODULE_NAME)
        if self.book is not None and self.earlier.book_class is None:
            for name in (self.book_class, self.book_module):
                if name.casefold() in avoid:
                    raise PortError(f"{name} is used in {self.src_file}; rename it there first.")
        self._decide_sheet_names(modules)

        # A renamed symbol must not equal anything in the target, any new module, or
        # any name the copied code declares; a forced one not anything in the source either.
        copied = {
            nk for key, chosen in self.selected.items()
            for idx in chosen for nk in self.src.modules[key].items[idx].names
        }
        symbols = _Namer(
            tgt_public | tgt_modules | tgt_callbacks | set(self.module_names.values()), self.suffix
        )
        for taken in (self.book_class, self.book_module):
            if taken:
                symbols.take(taken)
        source_names = set(self.src.public) | set(self.src.modules)
        # Auto_Open & co. run by name when the add-in opens or closes: a copy keeps the
        # name unless this file has its own, which then calls the renamed copy.
        # Only what both programs run by itself: Auto_Open means nothing to Word.
        autos = auto_macros(self.source) & auto_macros(self.target)
        tgt_autos = {
            key
            for mod in self.tgt.modules.values()
            if mod.kind == "standard"
            for key in autos
            if any(it.names[key].what == "proc" for it in mod.by_name.get(key, []))
        }
        rows: list[tuple[str, _Item, str, _Name, bool]] = []
        kept_autos: set[str] = set()
        for key, chosen in self.selected.items():
            for idx in sorted(chosen):
                item = self.src.modules[key].items[idx]
                for name_key, name in item.names.items():
                    # Every public Sub and Function gets a new name: Excel finds them by
                    # name from any loaded add-in (Alt+F8, Application.Run, OnKey,
                    # worksheet formulas), so none may be shared with the source.
                    force = (key, name_key) in self.forced or (
                        name.what == "proc" and name.public and _is_routine(item)
                    )
                    if (key, name_key) in self.earlier.names:
                        if name.what == "proc" and name_key in autos:
                            if self.symbol_names[(key, name_key)].casefold() == name_key:
                                kept_autos.add(name_key)
                            else:
                                self.auto_chains.append((key, item, name_key))
                        continue
                    if name.what == "proc" and name_key in autos:
                        if name_key in tgt_autos or name_key in kept_autos:
                            force = True
                            self.auto_chains.append((key, item, name_key))
                        else:
                            kept_autos.add(name_key)
                            continue
                    rows.append((key, item, name_key, name, force))
        # Forced names (callbacks, run by name) first, so they get the plain suffix.
        rows.sort(key=lambda row: not row[4])
        for key, _item, name_key, name, force in rows:
            if (key, name_key) in self.symbol_names:
                continue
            if not force and not name.public:
                continue
            avoid = (copied | source_names) if force else (copied - {name_key})
            new = symbols.fresh(name.name, force=force, avoid=avoid)
            if new != name.name:
                self.symbol_names[(key, name_key)] = new
                self.plan.renames.append((_WHAT_LABELS.get(name.what, name.what), name.name, new))
        if self.book is not None and self.earlier.book_holder:
            self.book_holder = self.earlier.book_holder
        elif self.book is not None:
            self.book_holder = symbols.fresh(
                self.book_class.removesuffix(self.host_book.class_end) + self.host_book.holder_end,
                avoid=copied | source_names | {self.book_class.casefold(), self.book_module.casefold()},
            )
        for key, item, _name_key in self.auto_chains:
            # Called from this file's own Auto_Open, in another module: it must be Public.
            mod = self.src.modules[key]
            first = mod.toks[mod.token_range(item.code_start, item.end)[0]]
            if _word(first) == "private":
                self.extra_edits.setdefault(key, []).append((first.start, first.end, "Public"))
        self._decide_state_names()

        # Ribbon control ids (custom ids are per file, so only clashes are renamed).
        tgt_ids = {
            value
            for part in rs.ribbon_parts(self.target)
            for value, _offset in rs.control_ids(part.text or "")
        }
        ids = _Namer(tgt_ids, self.suffix)
        for e in subtree:
            for attr in ("id", "idQ"):
                raw = e.attr(attr)
                if raw is None or raw in self.id_names:
                    continue
                old = rs.unescape(raw)
                new = ids.fresh(old.rsplit(":", 1)[-1])
                self.id_names[raw] = new
                if new != old:
                    self.plan.renames.append(("control id", old, new))
        for placed in self.placed:
            key = _group_key(placed.where)
            if key is None or key in self.group_ids:
                continue
            stem = re.sub(r"[^A-Za-z0-9_]", "", placed.control.control_id) or "Imported"
            self.group_ids[key] = ids.fresh("grp" + stem[0].upper() + stem[1:])
            if placed.where.new_tab and not self.new_tab_id:
                own = re.sub(r"[^A-Za-z0-9_]", "", Path(self.tgt_file).stem) or "Addin"
                self.new_tab_id = ids.fresh("tab" + own[0].upper() + own[1:])

    def _keep_names(self) -> None:
        """What an earlier export copied keeps the names it has here."""
        for found in (self.earlier.modules, self.earlier.classes, self.earlier.forms):
            for key, mod in found.items():
                if key in self.selected or key in self.whole or key in self.forms:
                    self.module_names[key] = mod.name
        for key, sheet in self.sheet_modules.items():
            here = self.earlier.sheets.get(sheet.name.casefold())
            if here is not None:
                self.module_names[key] = here.code_name
        for (key, name), here in self.earlier.names.items():
            if key in self.selected:
                self.symbol_names[(key, name)] = here
        for placed in self.placed:
            if placed.copy is None:
                continue
            part = self.target.xml_part_by_path(placed.copy.part_path)
            text = (part.text or "") if part is not None else ""
            old = placed.copy.find(text)
            assert old is not None
            inside = {
                rs.unescape(e.attr("id") or e.attr("idQ") or "").rsplit(":", 1)[-1]
                for e in rs.element_tree(text)
                if old.start <= e.start < old.end
            }
            for e in placed.subtree:
                raw = e.attr("id") or e.attr("idQ")
                here = self.earlier.ids.get(rs.unescape(raw).rsplit(":", 1)[-1]) if raw else None
                if raw and here in inside:
                    self.id_names[raw] = here

    # -- 4. the VBA text ---------------------------------------------------------------------------

    def _rewrite(self, mod: _Module, start: int, end: int) -> str:
        """``mod.body[start:end]`` with every renamed reference rewritten."""
        extra = [
            (s, e, new)
            for s, e, new in self.extra_edits.get(mod.name.casefold(), [])
            if start <= s and e <= end
        ]
        edits: list[tuple[int, int, str]] = list(extra)
        for k in mod.token_range(start, end):
            tok = mod.toks[k]
            if any(s <= tok.start < e for s, e, _new in extra):
                continue
            by_place = self.sheet_indexes.get((mod.name, tok.start))
            if by_place is not None and by_place[0].name.casefold() in self.sheet_names:
                sheet, said = by_place
                new = self.sheet_names[sheet.name.casefold()]
                edits.append((tok.start, tok.end, '"' + new.replace('"', '""') + '"'))
                self.note(
                    f'{mod.name}: {said} now names its sheet, "{new}": here the copied sheets come '
                    f"after {self.tgt_file}'s own, so the number would find another sheet.", minor=True
                )
                continue
            if tok.kind == "id":
                new = self._new_identifier(mod, k)
                if new is not None and new != tok.text:
                    edits.append((tok.start, tok.end, new))
                    lib = _declare_without_alias(mod.toks, k)
                    if lib is not None:  # the DLL still exports the old name
                        edits.append((lib.end, lib.end, f' Alias "{tok.text}"'))
            elif tok.kind == "str":
                new = self._new_string(mod, tok)
                if new is not None:
                    edits.append((tok.start, tok.end, '"' + new.replace('"', '""') + '"'))
        text = mod.body[start:end]
        for s, e, new in sorted(edits, reverse=True):
            text = text[: s - start] + new + text[e - start :]
        return text

    def _interfaces(self) -> set[str]:
        """Class modules the source's code names in ``Implements`` (casefolded)."""
        found: set[str] = set()
        for mod in self.src.modules.values():
            for k, tok in enumerate(mod.toks[:-1]):
                if _word(tok) == "implements" and mod.toks[k + 1].kind == "id":
                    found.add(mod.toks[k + 1].text.casefold())
        return found

    def _implemented_renames(self, mod: _Module) -> dict[str, str]:
        """``old_`` prefix -> new interface name, for each renamed interface ``mod`` implements."""
        cached = self._implements_cache.get(mod.name.casefold())
        if cached is not None:
            return cached
        found: dict[str, str] = {}
        for k, tok in enumerate(mod.toks[:-1]):
            if _word(tok) != "implements" or mod.toks[k + 1].kind != "id":
                continue
            old = mod.toks[k + 1].text
            new = self.module_names.get(old.casefold())
            if new is not None and new.casefold() != old.casefold():
                found[old.casefold() + "_"] = new
        self._implements_cache[mod.name.casefold()] = found
        return found

    def _new_identifier(self, mod: _Module, k: int) -> str | None:
        toks = mod.toks
        nxt = toks[k + 1] if k + 1 < len(toks) else None
        if mod.kind in ("class", "form", "document") and toks[k].text.casefold() in mod.by_name:
            # Interface_Member procedures follow their interface's new name.
            word = toks[k].text
            for prefix, new in self._implemented_renames(mod).items():
                if word.casefold().startswith(prefix):
                    return new + word[len(prefix) - 1 :]
        if (
            _word(toks[k]) == self.src.word
            and _is_op(nxt, ".")
            and k + 2 < len(toks)
            and toks[k + 2].text.casefold() in self.src.modules
        ):
            return self.target.baseline.project_name  # Project.Module.Member
        refs = self.src.resolve(mod, k)
        if not refs:
            return None
        ref = refs[0]
        if (
            self.book is not None
            and ref.module is self.book
            and ref.item is None
            and _is_op(nxt, ".")
            and k + 2 < len(toks)
            and toks[k + 2].text.casefold() in self.book.by_name
        ):
            return self.book_holder  # ThisWorkbook.Member -> the copy's instance
        if ref.item is not None:
            return self.symbol_names.get((ref.module.name.casefold(), ref.name))
        if _is_op(nxt, ".") and k + 2 < len(toks):
            # Module.Member, where Member is reused from a target module.
            for member in self.src.resolve(mod, k + 2):
                if member.item is not None:
                    reused = self.reused.get((member.module.name.casefold(), member.item.index))
                    if reused is not None:
                        return reused
        return self.module_names.get(ref.module.name.casefold())

    def _new_string(self, mod: _Module, tok: _Tok) -> str | None:
        state = self.state_names.get((mod.name, tok.start))
        if state is not None:
            return state
        book_ref = self.book_strings.get((mod.name, tok.start))
        if book_ref is not None:
            kind, value = book_ref
            names = {"sheet": self.sheet_names, "table": self.table_names}.get(kind, self.name_names)
            new = names.get(value.casefold())
            return new if new is not None and new != tok.text else None
        callbacks = self.xml_strings.get((mod.name, tok.start))
        if callbacks is not None:

            def renamed(match: re.Match) -> str:
                hit = callbacks.get(match.group("value").casefold())
                if hit is None:
                    return match.group(0)
                owner, proc_key = hit
                new = self.symbol_names.get((owner.name.casefold(), proc_key), match.group("value"))
                if "." in match.group("value"):
                    new = f"{self.module_names.get(owner.name.casefold(), owner.name)}.{new}"
                q = match.group("q")
                return f"{match.group('attr')}={q}{new}{q}"

            text = _XML_CALLBACK_RE.sub(lambda m: renamed(m) if _menu_attribute(tok.text, m) else m.group(0), tok.text)
            return text if text != tok.text else None
        macro = self.macro_strings.get((mod.name, tok.start))
        if macro is not None:
            owner, proc_key, book, mod_name = macro
            match = _MACRO_STRING_RE.match(tok.text)
            assert match is not None
            text = self.symbol_names.get((owner.name.casefold(), proc_key), match.group("proc"))
            if mod_name is not None:
                text = f"{self.module_names.get(owner.name.casefold(), mod_name)}.{text}"
            if book is not None:
                if book.strip("'").casefold() == self.src_file.casefold():
                    quoted = book.startswith("'") or " " in self.tgt_file
                    book = f"'{self.tgt_file}'" if quoted else self.tgt_file
                text = f"{book}!{text}"
            elif tok.text.startswith("!"):
                text = "!" + text
            return text if text != tok.text else None
        if (mod.name, tok.start) in self.id_strings:
            raw = next(
                (r for r in self.id_names if rs.unescape(r).casefold() == tok.text.casefold()), None
            )
            if raw is None:
                self.missing_ids.add(tok.text)
                return None
            new = self.id_names[raw]
            return new if new != tok.text else None
        return None

    def _module_body(self, mod: _Module, chosen: set[int], kept: list[tuple[str, str]] | tuple = ()) -> str:
        """The copy of ``mod``'s ``chosen`` items; ``kept``: (kind, code) this file added to the copy."""
        items = [mod.items[i] for i in sorted(chosen)]
        options = [it for it in items if it.kind == "option"]
        decls = [it for it in items if it.kind == "decl"]
        procs = [it for it in items if it.kind == "proc"]
        head = [links.marker(self.src_file, links.MODULE, mod.name)]
        head += [self._rewrite(mod, it.start, it.end).strip("\n") for it in options]
        blocks = ["\n".join(head)]
        texts = [self._rewrite(mod, it.start, it.end).strip("\n") for it in decls]
        texts += [text for kind, text in kept if kind != "proc"]
        if texts:
            joined = texts[0]
            for before, text in pairwise(texts):
                # One-line declarations stay together; blocks get a blank line around them.
                joined += ("\n\n" if "\n" in before or "\n" in text else "\n") + text
            blocks.append(joined)
        blocks += [self._rewrite(mod, it.start, it.end).strip("\n") for it in procs]
        blocks += [text for kind, text in kept if kind == "proc"]
        return "\n\n".join(blocks) + "\n"

    def _update_module(self, draft: DocumentDraft, mod: _Module, chosen: set[int], here: _Module) -> None:
        """Bring the copy ``here`` of ``mod`` up to date. Code this file's author added to it
        stays, and so do the calls another export added to the copied procedures."""
        key = mod.name.casefold()
        module = draft.module_by_id(here.draft.id)
        assert module is not None
        fresh = _model(module, self._module_body(mod, chosen))
        kept: list[tuple[str, str]] = []
        gone: list[str] = []
        codes = {_item_code(fresh, it) for it in fresh.items}
        for it in here.items:
            if it.kind == "option" or any(name in fresh.by_name for name in it.names) or _item_code(here, it) in codes:
                continue
            text = here.body[it.start : it.end].strip("\n")
            if it.kind == "proc" and text.startswith(links.HOOK_NOTE):
                self.old_hooks[key] = next(iter(it.names.values())).name
                continue
            kept.append((it.kind, text))
            gone += [n.name for nk, n in it.names.items() if nk.endswith(self.suffix.casefold())]
        body = self._module_body(mod, chosen, kept)
        body = self._keep_calls(module, here, body)
        if key in self.old_hooks:  # written again, with what it sets now, by _hook_ribbon_vars
            hook = next(it for it in here.by_name[self.old_hooks[key].casefold()])
            body = body.rstrip("\n") + "\n\n" + here.body[hook.start : hook.end].strip("\n") + "\n"
        if gone:
            self.note(
                f"{module.current_name}: {', '.join(gone)} is not in {self.src_file}'s {mod.name} any more; "
                "it was kept.", minor=True,
            )
        new = _model(module, body)
        changed: list[str] = []
        added: list[str] = []
        for index in sorted(chosen):
            item = mod.items[index]
            if item.kind == "option":
                continue
            nk = next(iter(item.names), "")
            name = self.symbol_names.get((key, nk), item.names[nk].name) if nk else ""
            before, after = here.by_name.get(name.casefold()), new.by_name.get(name.casefold())
            state = SAME
            if before is None and nk:
                state = NEW
                added.append(name)
            elif before and after and [_item_code(here, i) for i in before] != [_item_code(new, i) for i in after]:
                state = UPDATE
                changed.append(name)
            self.pieces[("item", key, index)] = state
        written = self._rewrite_module(module, body)
        if added:
            self.plan.summary.append(f"In module {module.current_name}: {', '.join(dict.fromkeys(added))}")
        if changed or (written and not added):
            self.plan.updates.append(f"Module {module.current_name}: {', '.join(dict.fromkeys(changed)) or 'its layout'}")
        elif not written:
            self.plan.unchanged.append(f"Module {module.current_name}")
        self.new_modules[key] = module

    def _keep_calls(self, module: ModuleDraft, here: _Module, body: str) -> str:
        """``body`` with the calls in ``here``'s procedures that did not come from the source:
        another export's start-up code run from a copied Auto_Open or onLoad."""
        ours = {name for _module, name in self._mapped}
        holder = self.earlier.book_holder.casefold()
        for it in here.items:
            if it.kind != "proc":
                continue
            for line in here.body[it.code_start : it.end].split("\n"):
                call = re.fullmatch(r"\s*(?:Call\s+)?(\w+)(?:\.\w+)?(?:[ (]\w+\)?)?\s*", line, re.IGNORECASE)
                word = call.group(1).casefold() if call is not None else ""
                public = [i for _m, i in self.tgt.public.get(word, []) if i.names[word].what in ("proc", "var")]
                if not word or word in ours or not (public or word == holder):
                    continue
                model = _model(module, body)
                item = next((i for n in it.names for i in model.by_name.get(n, []) if i.kind == "proc"), None)
                if item is None or line.strip() in {x.strip() for x in body[item.code_start : item.end].split("\n")}:
                    continue
                body = _call_from(model, item, line + "\n")
        return body

    def _write_whole(self, draft: DocumentDraft, key: str, here: _Module | None, body: str) -> ModuleDraft | None:
        """Update the earlier copy ``here`` of a class or UserForm; None when there is none."""
        module = draft.module_by_id(here.draft.id) if here is not None else None
        if module is None:
            return None
        mod = self.src.modules[key]
        changed = self._rewrite_module(module, body)
        storage = self.source.form_storage_of(mod.draft) if mod.kind == "form" else None
        if storage is not None and not self._same_layout(draft, module, storage):
            module.form_storage = storage
            changed = True
            if module.id not in self.plan.changed_module_ids:
                self.plan.changed_module_ids.append(module.id)
        what = "UserForm" if mod.kind == "form" else "Class module"
        self.pieces[("form" if mod.kind == "form" else "class", key)] = UPDATE if changed else SAME
        (self.plan.updates if changed else self.plan.unchanged).append(f"{what} {module.current_name}")
        self.new_modules[key] = module
        return module

    def _same_layout(self, draft: DocumentDraft, module: ModuleDraft, storage) -> bool:
        """The form ``module`` already looks like ``storage`` (but for its name)."""
        from vba_addin_editor.adapters import pyopenvba_adapter as pa

        page = draft.baseline.code_page
        mine = draft.form_storage_of(module)
        if mine is None:
            return False
        ignore = "x"  # the two differ in the class id and name of the form in the header
        return pa.same_layout(
            pa.form_storage_named(mine, ignore, page), pa.form_storage_named(storage, ignore, page)
        )

    def _write_modules(self, draft: DocumentDraft) -> None:
        for key, chosen in self.selected.items():
            mod = self.src.modules[key]
            here = self.earlier.modules.get(key)
            if here is not None:
                self._update_module(draft, mod, chosen, here)
                continue
            self.pieces.update({("item", key, index): NEW for index in chosen})
            new = _new_module(self.module_names[key], self._module_body(mod, chosen), standard=True)
            draft.modules.append(new)
            self.new_modules[key] = new
            procs = sum(1 for i in chosen if mod.items[i].kind == "proc")
            decls = sum(1 for i in chosen if mod.items[i].kind == "decl")
            what = f"{procs} procedure(s)" + (f", {decls} declaration(s)" if decls else "")
            self.plan.summary.append(f"Module {new.current_name}: {what} from {mod.name}")
        for key in sorted(self.whole):
            mod = self.src.modules[key]
            name = self.module_names[key]
            body = f"{links.marker(self.src_file, links.CLASS, mod.name)}\n" + self._rewrite(mod, 0, len(mod.body)).lstrip("\n")
            if self._write_whole(draft, key, self.earlier.classes.get(key), body) is not None:
                continue
            self.pieces[("class", key)] = NEW
            new = _new_module(name, body, standard=False)
            if mod.draft.hidden_header:
                new.hidden_header = replace_vb_name(mod.draft.hidden_header, name)
            draft.modules.append(new)
            self.new_modules[key] = new
            self.plan.summary.append(f"Class module {name}: copied whole from {mod.name}")
        for key in sorted(self.forms):
            mod = self.src.modules[key]
            name = self.module_names[key]
            storage = self.source.form_storage_of(mod.draft)
            assert storage is not None  # checked by _add_form
            body = f"{links.marker(self.src_file, links.FORM, mod.name)}\n" + self._rewrite(mod, 0, len(mod.body)).lstrip("\n")
            if self._write_whole(draft, key, self.earlier.forms.get(key), body) is not None:
                continue
            self.pieces[("form", key)] = NEW
            new = _new_form_module(
                name,
                body,
                fresh_designer_header(mod.draft.hidden_header or "", name),
                storage,
            )
            draft.modules.append(new)
            self.new_modules[key] = new
            design = self.source.baseline.form(mod.draft.origin_name or mod.name)
            controls = f", {design.control_count()} control(s)" if design is not None else ""
            self.plan.summary.append(
                f"UserForm {name}: code and layout copied exactly from {mod.name}{controls}"
            )
        if self.reused_forms:
            self.plan.summary.append(
                "Reuses identical UserForm(s) already here: "
                + ", ".join(self.src.modules[k].name for k in sorted(self.reused_forms))
            )
        self.plan.new_module_ids = [m.id for m in self.new_modules.values() if m.id not in self.plan.changed_module_ids
                                    and self.target.module_by_id(m.id) is None]
        reused = sorted(
            {
                f"{', '.join(n.name for n in self.src.modules[k].items[i].names.values())} ({v})"
                for (k, i), v in self.reused.items()
            }
        )
        if reused:
            self.plan.summary.append("Reuses identical code already here: " + "; ".join(reused))
        if self.reused_classes:
            self.plan.summary.append(
                "Reuses identical class module(s) already here: "
                + ", ".join(self.src.modules[k].name for k in sorted(self.reused_classes))
            )
        renamed_procs = {nk for (_k, nk), _new in self.symbol_names.items()}
        for mod_name, value in sorted(self.loose_strings):
            if value.casefold() in renamed_procs:
                self.note(
                    f'{mod_name} has the string "{value}", the old name of a renamed macro; if it '
                    "is used to run that macro, change it to the new name."
                )
        for mod_name, value, proc_key in sorted(self.attr_strings):
            if proc_key in renamed_procs:
                self.note(
                    f'{mod_name} has the string "{value}", which names a renamed macro the way ribbon '
                    "XML does; it was kept as it is. If it builds ribbon XML, change it to the new name."
                )
        for missing in sorted(self.missing_ids):
            self.note(f'The code refers to ribbon control "{missing}", which was not imported.')

    # -- 5. the ribbon XML ----------------------------------------------------------------------------

    def _callback_value(self, raw: str, ref: tuple[_Module, str] | None) -> str:
        value = rs.unescape(raw).strip()
        if ref is None:
            return value
        mod, key = ref
        module_name, proc = rs.split_callback_name(value)
        new_proc = self.symbol_names.get((mod.name.casefold(), key), proc)
        if module_name is not None:
            return f"{self.module_names.get(mod.name.casefold(), module_name)}.{new_proc}"
        return new_proc

    def _images_of(self, draft: DocumentDraft, part_path: str, xml: str) -> dict[str, bytes]:
        """rId -> picture, for the images the ribbon markup ``xml`` shows."""
        shown = {rs.unescape(e.attr("image") or "") for e in rs.element_tree(xml)}
        out: dict[str, bytes] = {}
        for link in sp.links_of(draft, part_path):
            member = rs.relationship_target_path(part_path, link.target)
            data = sp.member_bytes(draft, member) if member and link.rid in shown and not link.external else None
            if data is not None:
                out[link.rid] = data
        return out

    def _copy_images(self, draft, placed: _Placed, src_root, have: dict[str, bytes] | None = None) -> dict[str, str]:
        """Copy each image the controls show; returns source rId -> target rId. ``have``: the
        pictures of the earlier copy, used again when they are the same."""
        images: dict[str, str] = {}
        subtree, part_path = placed.subtree, placed.control.part_path
        rels_part = self.source.xml_part_by_path(rs.relationships_path(part_path))
        rels = {
            rid: target
            for rid, kind, target in rs.relationships((rels_part.text or "") if rels_part else "")
            if kind in rs.IMAGE_REL_TYPES
        }
        for e in subtree:
            raw = e.attr("image")
            if not raw or raw in images:
                continue
            target = rels.get(rs.unescape(raw))
            member = rs.relationship_target_path(part_path, target) if target else None
            data = sp.member_bytes(self.source, member) if member else None
            if data is None or member is None:
                loader = src_root.attr("loadImage") if src_root is not None else None
                if loader and loader == self.loader:
                    continue  # the copied loadImage callback supplies it
                if loader:
                    self.note(
                        f'image="{rs.unescape(raw)}" is supplied by the loadImage callback '
                        f"{rs.unescape(loader)}, which was not imported."
                    )
                else:
                    self.note(f'The image "{rs.unescape(raw)}" is missing from {self.src_file}.')
                continue
            again = next((rid for rid, old in (have or {}).items() if old == data), None)
            if again is not None:
                images[raw] = again
                continue
            stem = self.id_names.get(e.attr("id") or e.attr("idQ") or "", "icon")
            try:
                path, rid = icon_service.add_image_member(
                    draft, placed.where.container.part_path, data, extension=Path(member).suffix, stem=stem
                )
            except icon_service.IconError as exc:
                raise PortError(str(exc)) from exc
            images[raw] = rid
            self.plan.summary.append(f"Icon {path}")
        return images

    def _update_control(self, draft: DocumentDraft, placed: _Placed, callback_refs, part_path: str, find) -> bool:
        """Replace the control ``find(text)`` gives, the earlier copy, with the source's as it is
        now; True when that changes the ribbon. What this file added inside it stays."""
        part = draft.xml_part_by_path(part_path)
        assert part is not None and part.text is not None
        text = part.text
        old = find(text)
        elements = rs.element_tree(text)
        before = text[old.start : old.end]
        parent = elements[old.parent]
        label = None
        relabel = placed.control.element == "tab" or (
            placed.control.element == "group" and parent.attr("idMso") is not None
        )
        if relabel and not placed.control.builtin and old.attr("label") is not None:
            label = rs.unescape(old.attr("label") or "")  # it tells the two add-ins apart, or was changed here
        src_root = rs.root_element(placed.text)
        had = self._images_of(draft, part_path, before)
        images = self._copy_images(draft, placed, src_root, had)
        xml = self._element_xml(
            placed, _local(parent.name), images, callback_refs, rs.line_indent(text, old.start), label,
            rs.element_prefix(old.name),
        )
        placing = {name: value for name, value, _o in old.attrs if name in _POSITION_ATTRS}
        if placing:
            top = rs.element_tree(xml)[0]
            tag = xml[: top.open_end]
            for name, value in placing.items():
                tag = rs.set_tag_attr(tag, name, rs.unescape(value))
            xml = tag + xml[top.open_end :]
        xml = self._with_own_children(text, elements, old, xml, placed)
        if " ".join(before.split()) == " ".join(xml.split()):
            return False
        part.text = text[: old.start] + xml + text[old.end :]
        icon_service.release_images(draft, part_path, list(had))
        return True

    def _with_own_children(self, text: str, elements: list[rs.RibbonElement], old: rs.RibbonElement, xml: str,
                           placed: _Placed) -> str:
        """``xml`` with the controls inside ``old`` that it does not have: they are this file's own."""

        def name(e: rs.RibbonElement) -> str:
            return rs.unescape(e.attr("id") or e.attr("idQ") or e.attr("idMso") or "").rsplit(":", 1)[-1]

        kept: list[str] = []
        now = {name(e): e for e in reversed(rs.element_tree(xml))}
        inside: dict[int, list[rs.RibbonElement]] = {}
        for e in elements:
            if old.start < e.start < old.end and e.complete and name(e):
                inside.setdefault(e.parent, []).append(e)

        def merge(element: rs.RibbonElement) -> None:
            nonlocal xml, now
            for child in inside.get(element.index, []):
                if name(child) in now:
                    merge(child)
                    continue
                around = now.get(name(element))
                if around is not None and rs.can_contain(around, child.name):
                    xml, _at, _n = rs.insert_child(xml, around, text[child.start : child.end])
                    now = {name(e): e for e in reversed(rs.element_tree(xml))}
                    kept.append(rs.unescape(child.attr("label") or "") or name(child))

        merge(old)
        if kept:
            self.note(f"Kept in {placed.control.label or placed.control.control_id}, only here: {', '.join(kept)}.",
                      minor=True)
        return xml

    def _drop_control(self, draft: DocumentDraft, copy: _Copy) -> None:
        """Take the earlier copy off the ribbon (it goes to another place), and the group an
        export made for it when that is left empty."""
        part = draft.xml_part_by_path(copy.part_path)
        old = copy.find(part.text or "") if part is not None else None
        if part is None or part.text is None or old is None:
            return
        had = self._images_of(draft, copy.part_path, part.text[old.start : old.end])
        elements = rs.element_tree(part.text)
        parent = elements[old.parent]
        alone = sum(1 for e in elements if e.parent == parent.index) == 1
        made = _local(parent.name) == "group" and rs.unescape(parent.attr("id") or "").startswith("grp")
        part.text = rs.delete_element(part.text, parent if alone and made else old)
        icon_service.release_images(draft, copy.part_path, list(had))

    def _record_control(self, placed: _Placed, changed: bool, where: str) -> None:
        control = placed.control
        self.pieces[("control", placed.key)] = UPDATE if changed else SAME
        self.plan.places[placed.key] = where
        what = f'{control.element} "{control.label or control.control_id}"'
        (self.plan.updates if changed else self.plan.unchanged).insert(0, what)

    def _write_ribbon(self, draft, placed: _Placed, callback_refs, index: int) -> None:
        if placed.copy is not None:
            changed = self._update_control(draft, placed, callback_refs, placed.copy.part_path, placed.copy.find)
            self._record_control(placed, changed, placed.copy.display)
            return
        self.pieces[("control", placed.key)] = NEW
        if placed.moved is not None:
            self._drop_control(draft, placed.moved)
            self.pieces[("control", placed.key)] = UPDATE
        text, elements, top = placed.text, placed.elements, placed.top
        control = placed.control
        where = placed.where
        group_key = _group_key(where)
        group_id = self.group_ids.get(group_key) if group_key is not None else None
        part = draft.xml_part_by_path(where.container.part_path)
        assert part is not None and part.text is not None
        if where.path:
            # The same built-in place as in the source (added when this file lacks it).
            part.text, container = _ensure_path(part.text, where.path, part.path)
        else:
            # Earlier controls of this export moved the offsets: find the container again.
            container = _current_container(self.target, part.text, where)
        existing = self._builtin_here(part.text, container, control) if control.builtin else None
        if existing is not None:
            ours = {name.casefold() for name in self.earlier.names.values()}
            runs = {rs.split_callback_name(m)[1].casefold() for _a, m in rs.callback_attrs(existing)}
            if runs and runs <= ours:
                start = existing.start
                changed = self._update_control(
                    draft, placed, callback_refs, part.path, lambda text: rs.element_by_start(text, start)
                )
                self._record_control(placed, changed, where.describe())
                return
            self.pieces[("control", placed.key)] = SAME
            if not runs and part.text[existing.start : existing.end].split() == text[top.start : top.end].split():
                return
            self.note(
                f"This file already has {control.element} {control.control_id} in "
                f"{where.describe()}; the copy of it was left out."
            )
            return
        made_tab = None
        if where.new_tab and self.new_tab_id:
            made_tab = next(
                (t for t in rs.find_tabs(part.text, part.path) if rs.unescape(t.control_id) == self.new_tab_id),
                None,
            )
            if made_tab is not None:  # an earlier control of this export made the tab
                container = made_tab
        if group_id is not None:
            made = next(
                (
                    c
                    for c in rs.find_containers(part.text, part.path)
                    if c.element == "group" and rs.unescape(c.control_id) == group_id
                ),
                None,
            )
            if made is not None:  # an earlier control of this export made the group
                where, container, group_id = PortTarget(made), made, None
            elif made_tab is not None and not where.new_group:
                group_id = None
        new_tab = where.new_tab and made_tab is None
        if where.new_tab and not where.new_group:
            group_id = None  # a group goes straight in the new tab
        dest = rs.element_by_start(part.text, container.open_start) if container.open_start >= 0 else None
        on_builtin_tab = (
            dest is not None and _local(dest.name) == "tab" and dest.attr("idMso") is not None
        )
        relabel = self.label_suffix and not control.builtin and (
            control.element == "tab" or (control.element == "group" and on_builtin_tab)
        )
        src_root, tgt_root = rs.root_element(text), rs.root_element(part.text)
        tgt_prefix = rs.element_prefix(tgt_root.name) if tgt_root else ""
        images = self._copy_images(draft, placed, src_root)  # leaves the ribbon part as it is

        child_indent = container.child_indent
        unit = container.child_indent[len(container.indent) :] or "  "
        if group_id is not None:
            child_indent = container.child_indent + unit
        if new_tab:
            child_indent += unit
        label = top.attr("label")
        element_xml = self._element_xml(
            placed, where.element, images, callback_refs, child_indent,
            self._suffixed(rs.unescape(label), part.text) if relabel and label is not None else None, tgt_prefix,
        )
        p = f"{tgt_prefix}:" if tgt_prefix else ""
        if group_id is not None:
            label = self.group_label.strip() or self._source_group_label(elements, top)
            if on_builtin_tab:
                label = self._suffixed(label, part.text)
            outer = container.child_indent + (unit if new_tab else "")
            element_xml = (
                f'<{p}group id="{rs.xml_attr(group_id)}" label="{rs.xml_attr(label)}">\n'
                f"{child_indent}{element_xml}\n{outer}</{p}group>"
            )
        if new_tab:
            tab_label = Path(self.tgt_file).stem
            inner = container.child_indent + unit
            element_xml = (
                f'<{p}tab id="{rs.xml_attr(self.new_tab_id)}" label="{rs.xml_attr(tab_label)}">\n'
                f"{inner}{element_xml}\n{container.child_indent}</{p}tab>"
            )
        new_text, _offset, _length = rs.insert_into_container(part.text, container, element_xml)
        part.text = new_text
        what = control.label or control.control_id
        self.plan.places[placed.key] = placed.where.describe()
        if placed.moved is not None:
            self.plan.updates.insert(0, f'{control.element} "{what}", moved to {placed.where.describe()}')
        else:
            self.plan.summary.insert(index, f'{control.element} "{what}" in {placed.where.describe()}')
        if control.element == "command":
            self.note(
                f"Both add-ins now take over the built-in command {control.control_id}; with "
                "both loaded, Office runs only one of them for it."
            )

    def _element_xml(
        self, placed: _Placed, into: str, images: dict[str, str], callback_refs, child_indent: str,
        new_label: str | None, tgt_prefix: str,
    ) -> str:
        """The control's markup as it goes into an ``into`` element here: new ids, callbacks,
        images and (``new_label``) label, its later lines indented by ``child_indent``."""
        text, top, subtree, control = placed.text, placed.top, placed.subtree, placed.control
        src_root = rs.root_element(text)
        src_prefix = rs.element_prefix(src_root.name) if src_root else ""
        drop_top = set(_POSITION_ATTRS)
        if control.element == "tab":
            drop_top = {"insertAfterQ", "insertBeforeQ"}  # Mso positions still hold here
        if into != "group":
            drop_top |= {"size", "getSize"}  # only controls directly in a group have a size
        if into != "menu":
            drop_top |= {"description", "getDescription"}  # menu items only
        dropped = sorted(name for name, _v, _o in top.attrs if name in drop_top)

        # Rewrite each copied opening tag, last first so offsets hold.
        sub_text = text[top.start : top.end]
        for e in sorted(subtree, key=lambda x: x.start, reverse=True):
            tag = text[e.start : e.open_end]
            if e is top:
                tag = rs.remove_tag_attrs(tag, drop_top)
                if new_label is not None:
                    tag = rs.set_tag_attr(tag, "label", new_label)
            idq = e.attr("idQ")
            if idq is not None:
                tag = rs.set_tag_attr(rs.remove_tag_attrs(tag, {"idQ"}), "id", self.id_names[idq])
            for name, raw, _offset in e.attrs:
                if name == "id" and self.id_names.get(raw, rs.unescape(raw)) != rs.unescape(raw):
                    tag = rs.set_tag_attr(tag, "id", self.id_names[raw])
                elif name == "image" and raw in images:
                    tag = rs.set_tag_attr(tag, "image", images[raw])
                elif raw in callback_refs and rs.is_callback_attribute(name):
                    new = self._callback_value(raw, callback_refs[raw])
                    if new != rs.unescape(raw).strip():
                        tag = rs.set_tag_attr(tag, name, new)
            a, b = e.start - top.start, e.open_end - top.start
            sub_text = sub_text[:a] + tag + sub_text[b:]
        if dropped:
            self.note(
                f"Left out {', '.join(dropped)} on the {control.element}: not valid in a {into}.", minor=True
            )
        if any(e.attr("idQ") is not None for e in subtree):
            self.note(
                "The control had a shared (idQ) id; it now has its own id, so the two add-ins "
                "do not compete for it.", minor=True
            )
        sub_text = _swap_prefix(sub_text, src_prefix, tgt_prefix)

        # Re-indent for the new place.
        src_indent = rs.line_indent(text, top.start)
        lines = sub_text.split("\n")
        return "\n".join(
            [lines[0]]
            + [
                child_indent + (line[len(src_indent) :] if line.startswith(src_indent) else line.lstrip())
                for line in lines[1:]
            ]
        )

    def _suffixed(self, label: str, text: str = "") -> str:
        """``label`` with the label suffix; numbered when the ribbon ``text`` already shows that
        label (a second copy of the same tab must be told apart from the first)."""
        suffix = self.label_suffix
        if not suffix or label.endswith(suffix):
            return label
        taken = {
            rs.unescape(e.attr("label") or "").casefold()
            for e in rs.element_tree(text)
            if _local(e.name) in ("tab", "group")
        } if text else set()
        new, n = label + suffix, 2
        while new.casefold() in taken:
            numbered = f"{suffix[:-1]} {n})" if suffix.endswith(")") else f"{suffix} {n}"
            new, n = label + numbered, n + 1
        return new

    @staticmethod
    def _builtin_here(text: str, container: rs.RibbonContainer, control: PortableControl) -> rs.RibbonElement | None:
        """The built-in element ``control`` is, when ``container`` (in ``text``) already holds it."""
        if container.open_start < 0:
            return None
        elements = rs.element_tree(text)
        parent = next((e for e in elements if e.start == container.open_start), None)
        return _find_child(elements, parent, control.element, control.control_id) if parent is not None else None

    def _source_group_label(self, elements, top) -> str:
        current = top
        while current.parent >= 0:
            current = elements[current.parent]
            if _local(current.name) == "group":
                return rs.unescape(current.attr("label") or current.attr("id") or "Imported")
        return "Imported"

    # -- 6. IRibbonUI variables -----------------------------------------------------------------------

    def _source_on_loads(self) -> list[tuple[_Module, _Item, str]]:
        """The onLoad of each source ribbon a copied control comes from: (module, procedure, name key)."""
        found: list[tuple[_Module, _Item, str]] = []
        index: dict[str, list[rs.ProcedureLocation]] | None = None
        for path in dict.fromkeys(p.control.part_path for p in self.placed):
            part = self.source.xml_part_by_path(path)
            root = rs.root_element(part.text) if part is not None and part.text else None
            raw = rs.unescape(root.attr("onLoad") or "").strip() if root is not None else ""
            if not raw:
                continue
            index = index if index is not None else rs.procedure_index(self.source)
            resolution = rs.resolve(index, raw)
            if resolution.status != rs.STATUS_OK:
                continue
            location = resolution.matches[0]
            module = self.source.module_by_id(location.module_id)
            mod = self.src.modules.get(module.current_name.casefold()) if module is not None else None
            key = location.name.casefold()
            item = next((it for it in (mod.by_name.get(key, []) if mod else []) if it.kind == "proc"), None)
            if mod is not None and item is not None and all(f[1] is not item for f in found):
                found.append((mod, item, key))
        return found

    def _copied_on_load(self, draft: DocumentDraft, mod: _Module, item: _Item, key: str) -> tuple[ModuleDraft, str] | None:
        """Where the copy of source onLoad ``item`` is here, and its name; None when it was not copied."""
        mkey = mod.name.casefold()
        name = self.symbol_names.get((mkey, key), item.names[key].name)
        if item.index in self.selected.get(mkey, set()):
            return self.new_modules[mkey], name
        if (mkey, item.index) in self.reused:
            module = draft.find_current(self.reused[(mkey, item.index)])
            return (module, name) if module is not None else None
        return None

    def _hook_ribbon_vars(self, draft: DocumentDraft) -> None:
        """This file's ribbon onLoad runs the copied source onLoad, and sets copied IRibbonUI variables.

        The source's onLoad may set more than the ribbon variable (a flag its
        buttons check, settings it loads): when it was copied, the copy is run
        from this file's onLoad. Ribbon variables it does not set get a small
        hook of their own.
        """
        hooks: list[tuple[ModuleDraft, str]] = []
        set_by_on_load: set[tuple[str, str]] = set()
        copied_state = {
            (key, name)
            for key, chosen in self.selected.items()
            for i in chosen
            if self.src.modules[key].items[i].kind == "decl"
            for name, info in self.src.modules[key].items[i].names.items()
            if info.what == "var"
        }
        for mod, item, key in self._source_on_loads():
            copied = self._copied_on_load(draft, mod, item, key)
            words = {
                mod.toks[k].text.casefold()
                for k in mod.token_range(item.code_start, item.end)
                if mod.toks[k].kind == "id"
            }
            if copied is not None:
                hooks.append(copied)
                set_by_on_load |= {(mod.name.casefold(), w) for w in words}
                continue
            ribbon_vars = {v.casefold() for it in mod.items for v in it.ribbon_vars}
            shared = sorted(
                {
                    self.src.modules[k].items[i].names[n].name
                    for k, chosen in self.selected.items()
                    for i in chosen
                    for n in self.src.modules[k].items[i].names
                    if (k, n) in copied_state
                    and n in words
                    and n not in ribbon_vars
                    and (k == mod.name.casefold() or self.src.modules[k].items[i].names[n].public)
                },
                key=str.casefold,
            )
            if shared:
                name = item.names[key].name
                self.note(
                    f"{self.src_file}'s ribbon onLoad {name} also sets {', '.join(shared)}, which the copied "
                    f"code uses. {name} was not copied, so here they keep their starting values; export "
                    f"{name} too if the code needs them."
                )
        holders = [
            (key, [
                v
                for i in sorted(chosen)
                for v in self.src.modules[key].items[i].ribbon_vars
                if (key, v.casefold()) not in set_by_on_load
            ])
            for key, chosen in self.selected.items()
        ]
        holders = [(key, names) for key, names in holders if names or key in self.old_hooks]
        if not holders and not hooks:
            return
        part = self._hook_part(draft)
        if part is None or part.text is None:
            if holders:
                names = ", ".join(v for _key, vs in holders for v in vs)
                self.note(
                    f"The copied code keeps the ribbon in {names}, which only a ribbon onLoad sets; "
                    "this file has no ribbon to call it from."
                )
            return
        root = rs.root_element(part.text)
        on_load = rs.unescape(root.attr("onLoad") or "").strip() if root else ""
        namer = _Namer(
            set(self.tgt.public)
            | set(self.tgt.modules)
            | set(self.src.public)
            | {n.casefold() for n in self.symbol_names.values()}
            | {n.casefold() for n in self.module_names.values()},
            self.suffix,
        )
        for key, chosen in self.selected.items():
            for idx in chosen:
                for nk in self.src.modules[key].items[idx].names:
                    namer.take(self.symbol_names.get((key, nk), nk))
        param = "loadedRibbon"
        for key, names in holders:
            module = self.new_modules[key]
            old = self.old_hooks.get(key)
            hook = old or namer.fresh("RibbonLoaded", force=True)
            sets = "".join(
                f"    Set {self.symbol_names.get((key, v.casefold()), v)} = {param}\n" for v in names
            )
            hooks.append((module, hook))
            code = f"{links.HOOK_NOTE}\nPublic Sub {hook}({param} As IRibbonUI)\n{sets}End Sub"
            if old is not None:
                model = _model(module)
                item = model.by_name[old.casefold()][0]
                if model.body[item.start : item.end].strip("\n") != code:
                    self._rewrite_module(module, model.body[: item.start] + code + "\n" + model.body[item.end :])
            else:
                module.body = module.body.rstrip("\n") + f"\n\n{code}\n"
        what = "to set the ribbon variable" if not set_by_on_load else f"to run {self.src_file}'s ribbon start-up"
        if not on_load:
            first_module, first_hook = hooks[0]
            if len(hooks) > 1:
                model = _model(first_module)
                item = next(it for it in model.by_name[first_hook.casefold()] if it.kind == "proc")
                first = _first_parameter(item.signature) or param
                first_module.body = _call_from(model, item, "".join(f"    {h} {first}\n" for _m, h in hooks[1:]))
            assert root is not None
            tag = part.text[root.start : root.open_end]
            new_tag = rs.set_tag_attr(tag, "onLoad", first_hook)
            part.text = part.text[: root.start] + new_tag + part.text[root.open_end :]
            self.plan.summary.append(f'onLoad="{first_hook}" on the ribbon, {what}')
            return
        resolution = rs.resolve(rs.procedure_index(draft), on_load)
        location = resolution.matches[0] if resolution.status == rs.STATUS_OK else None
        module = draft.module_by_id(location.module_id) if location is not None else None
        model = _model(module) if module is not None else None
        item = next(
            (
                it
                for it in (model.items if model else [])
                if location is not None and location.name.casefold() in it.names and it.kind == "proc"
            ),
            None,
        )
        if model is not None and item is not None:
            # Already this onLoad, or already called from it (an earlier export): not again.
            called = _reached(_Project(draft), model, item)
            hooks = [(m, h) for m, h in hooks if h.casefold() not in called]
            if not hooks:
                return
        names = ", ".join(h for _m, h in hooks)
        first = _first_parameter(item.signature) if item is not None else ""
        if (
            location is None
            or module is None
            or model is None
            or item is None
            or not first
            or module.pyopenvba_kind != "standard"
        ):
            self.note(
                f'Call {names} from this ribbon\'s onLoad "{on_load}" (pass it the IRibbonUI), '
                f"or the copied code's ribbon start-up does not run."
            )
            return
        calls = "".join(f"    {h} {first}\n" for _m, h in hooks)
        self._rewrite_module(module, _call_from(model, item, calls))
        self.plan.summary.append(f"{location.name} (the onLoad, in {module.current_name}) now calls {names}")
        if location.name.casefold() in self._source_callbacks():
            # Excel finds a ribbon callback by name in every open workbook: with the source
            # loaded first, this ribbon's onLoad would run the source's procedure of that name,
            # and the copied code's ribbon start-up would never run. The ribbon gets an onLoad
            # of its own name that calls the old one; the old one keeps its name, so the code
            # that calls it (TgtRibbon.OnRibbonLoad r, Application.Run "OnRibbonLoad") still does.
            new = namer.fresh(location.name, force=True)
            module.body = module.body.rstrip("\n") + (
                f"\n\n' The ribbon's onLoad: {self.src_file} also has a ribbon callback named "
                f"{location.name},\n' and Office could run that one instead.\n"
                f"Public Sub {new}({_parameter_text(item.signature)})\n"
                f"    {location.name} {first}\n"
                "End Sub\n"
            )
            for ribbon in rs.ribbon_parts(draft):
                top = rs.root_element(ribbon.text or "") if ribbon.editable else None
                if top is None or ribbon.text is None:
                    continue
                if rs.unescape(top.attr("onLoad") or "").strip() != on_load:
                    continue
                tag = rs.set_tag_attr(ribbon.text[top.start : top.open_end], "onLoad", new)
                ribbon.text = ribbon.text[: top.start] + tag + ribbon.text[top.open_end :]
            self.plan.renames.append(("ribbon onLoad", location.name, new))
            self.plan.summary.append(
                f'onLoad="{new}" on the ribbon, which calls {location.name}: {self.src_file} has a ribbon '
                "callback of that name, and with both loaded Office could run that one instead"
            )

    def _source_callbacks(self) -> set[str]:
        """Names (casefolded) of the procedures the source's ribbon calls."""
        return {
            rs.split_callback_name(entry.callback.name)[1].casefold()
            for entry in rs.ribbon_entries(self.source)
        }

    def _startup_roots(self) -> list[tuple[_Module, _Item]]:
        """Auto_Open & co. of the source; its workbook module is copied whole (as a class)."""
        autos = auto_macros(self.source)
        roots = [
            (mod, item)
            for mod in self.src.modules.values()
            if mod.kind == "standard"
            for item in mod.items
            if item.kind == "proc" and set(item.names) & autos
        ]
        src_host, tgt_host = self.source.baseline.host_kind, self.target.baseline.host_kind
        idle = sorted({
            name.name for _mod, item in roots for key, name in item.names.items()
            if key in autos - auto_macros(self.target)
        })
        if idle:
            self.note(
                f"{HOST_LABELS[tgt_host]} does not run {', '.join(idle)} by itself, as {HOST_LABELS[src_host]} does."
            )
        book = _workbook_module(self.src)
        if book is None or not any(it.kind != "option" for it in book.items):
            return roots
        if src_host != tgt_host:
            events = ", ".join(_event_names(book)) or "its code"
            self.note(
                f"{self.src_file}'s {book.name} ({events}) only runs in {HOST_LABELS[src_host]}; it was not copied."
            )
            return roots
        self.book = book
        self._prepare_book(book)
        return roots

    def _prepare_book(self, book: _Module) -> None:
        """Edits that turn the workbook module's code into a class that runs in this file."""
        edits = self.extra_edits.setdefault(book.name.casefold(), [])
        toks = book.toks
        for item in book.items:
            if item.kind != "proc" or not any(n.startswith(self.host_book.events) for n in item.names):
                continue
            first = toks[book.token_range(item.code_start, item.end)[0]]
            if _word(first) == "private":  # called from this file's ThisWorkbook
                edits.append((first.start, first.end, "Public"))
        locals_by_item = {item.index: _local_names(book, item) for item in book.items if item.kind == "proc"}
        for k, tok in enumerate(toks):
            if tok.kind != "id":
                continue
            word = tok.text.casefold()
            prev = toks[k - 1] if k > 0 else None
            nxt = toks[k + 1] if k + 1 < len(toks) else None
            if _is_op(prev, ".") or _is_op(prev, "!") or _is_op(nxt, ":="):
                continue
            if word == "me":
                member = toks[k + 2] if _is_op(nxt, ".") and k + 2 < len(toks) else None
                if member is not None and member.text.casefold() in book.by_name:
                    continue  # Me.OwnMember: the class's own member
                edits.append((tok.start, tok.end, self.host_book.name))
            elif word in self.host_book.members and word not in book.by_name:
                item = next((it for it in book.items if it.code_start <= tok.start < it.end), None)
                if item is not None and word in locals_by_item.get(item.index, set()):
                    continue
                if item is not None and item.kind != "proc":
                    continue  # a declaration (a variable named like the member)
                edits.append((tok.start, tok.start, f"{self.host_book.name}."))

    def _write_startup(self, draft: DocumentDraft) -> None:
        """The workbook module's copy, its holder, and calls from this file's ThisWorkbook."""
        book = self.book
        if book is None:
            return
        body = self._rewrite(book, 0, len(book.body)).strip("\n")
        head = (
            f"' Imported from {self.src_file} ({book.name}) by VBA Add-in Editor.\n"
            f"' {self.tgt_file}'s {book.name} runs its {self.host_book.noun} events through {self.book_holder}."
        )
        old_class = draft.module_by_id(self.earlier.book_class.draft.id) if self.earlier.book_class is not None else None
        self.pieces[("startup",)] = NEW
        if old_class is not None:
            changed = self._rewrite_module(old_class, f"{head}\n{body}\n")
            self.pieces[("startup",)] = UPDATE if changed else SAME
            (self.plan.updates if changed else self.plan.unchanged).append(
                f"Class module {self.book_class}: {self.src_file}'s {book.name} code"
            )
        else:
            klass = _new_module(self.book_class, f"{head}\n{body}\n", standard=False)
            draft.modules.append(klass)
            self.plan.new_module_ids.append(klass.id)
            self.plan.summary.append(
                f"Class module {self.book_class}: {self.src_file}'s {book.name} code (its {self.host_book.noun} events)"
            )
        if old_class is None or self.earlier.book_module is None:
            holder = _new_module(
                self.book_module,
                f"' Imported from {self.src_file} by VBA Add-in Editor.\n"
                "Option Explicit\n\n"
                f"' The copy of {self.src_file}'s {book.name} code ({self.book_class}).\n"
                f"Public {self.book_holder} As New {self.book_class}\n",
                standard=True,
            )
            draft.modules.append(holder)
            self.plan.new_module_ids.append(holder.id)
            self.plan.summary.append(f"Module {self.book_module}: holds {self.book_holder}, which runs them")
        target = _target_workbook_module(draft)
        events = [it for it in book.items if it.kind == "proc" and _event_names_of(it)]
        if target is None:
            if events:
                self.note(
                    f"This file has no {self.host_book.name} module, so {', '.join(_event_names(book))} "
                    f"of {self.src_file} will not run; call {self.book_holder}'s procedures yourself."
                )
            return
        changed = False
        for line in re.findall(rf"^[ \t]*{re.escape(self.book_holder)}\.({self.host_book.events}\w+)\b", target.body, re.MULTILINE | re.IGNORECASE):
            if line.casefold() not in book.by_name:  # the source has no such event any more
                target.body = re.sub(
                    rf"^[ \t]*{re.escape(self.book_holder)}\.{line}\b.*\n?", "", target.body, flags=re.MULTILINE
                )
                changed = True
        for item in events:
            name = _event_names_of(item)[0]
            if re.search(rf"\b{re.escape(self.book_holder)}\.{name}\b", target.body, re.IGNORECASE):
                continue  # an earlier export did
            model = _model(target)
            own = next((it for it in model.by_name.get(name.casefold(), []) if it.kind == "proc"), None)
            if own is not None:
                args = ", ".join(_parameter_names(own.signature))
                target.body = _call_from(model, own, f"    {self.book_holder}.{name}{' ' + args if args else ''}\n")
                self.plan.summary.append(
                    f"{target.current_name}: {name} now also runs {self.book_holder}.{name}"
                )
            else:
                params = _parameter_text(item.signature)
                args = ", ".join(_parameter_names(item.signature))
                target.body = target.body.rstrip("\n") + (
                    ("\n\n" if target.body.strip() else "")
                    + f"Private Sub {name}({params})\n"
                    f"    {self.book_holder}.{name}{' ' + args if args else ''}\n"
                    "End Sub\n"
                )
                self.plan.summary.append(
                    f"{target.current_name}: new {name}, which runs {self.book_holder}.{name}"
                )
            changed = True
        if changed and target.id not in self.plan.changed_module_ids:
            self.plan.changed_module_ids.append(target.id)

    def _chain_auto_macros(self, draft: DocumentDraft) -> None:
        """This file's own Auto_Open (Auto_Close ...) calls the renamed copy of the source's."""
        for key, item, name_key in self.auto_chains:
            new_name = self.symbol_names.get((key, name_key), item.names[name_key].name)
            found = None
            for module in draft.modules:
                if module.is_deleted or module.id in self.plan.new_module_ids:
                    continue
                if _module_kind(module) != "standard":
                    continue
                model = _model(module)
                own = next(
                    (it for it in model.by_name.get(name_key, []) if it.kind == "proc"), None
                )
                if own is not None:
                    found = (module, model, own)
                    break
            if found is None:
                continue
            module, model, own = found
            if new_name.casefold() in _reached(_Project(draft), model, own):
                continue  # an earlier export did
            module.body = _call_from(model, own, f"    {new_name}\n")
            if module.id not in self.plan.changed_module_ids:
                self.plan.changed_module_ids.append(module.id)
            self.plan.summary.append(
                f"{own.names[name_key].name} in {module.current_name} now also runs {new_name}"
            )

    def _hook_part(self, draft: DocumentDraft):
        """The ribbon part whose onLoad sets copied ribbon variables."""
        if self.placed:
            return draft.xml_part_by_path(self.placed[0].where.container.part_path)
        parts = [p for p in rs.ribbon_parts(draft) if p.editable and p.text is not None]
        parts.sort(key=lambda p: not p.path.lower().endswith("customui14.xml"))
        return parts[0] if parts else None

    def _locate_first(self, draft: DocumentDraft) -> None:
        """Where the first copied control now is, for showing it after the import."""
        if not self.placed:
            return
        placed = self.placed[0]
        part = draft.xml_part_by_path(placed.where.container.part_path)
        if part is None or part.text is None:
            return
        raw = placed.top.attr("id") or placed.top.attr("idQ") or ""
        new_id = self.id_names.get(raw, rs.unescape(raw).rsplit(":", 1)[-1])
        for e in rs.element_tree(part.text):
            if _local(e.name) == placed.control.element and rs.unescape(e.attr("id") or "") == new_id:
                self.plan.part_path = part.path
                self.plan.element_offset = e.start
                self.plan.element_length = e.open_end - e.start
                return

    # -- 7. checks --------------------------------------------------------------------------------

    def _final_checks(self, draft: DocumentDraft) -> None:
        renamed = {old.casefold() for what, old, _new in self.plan.renames if what == "ribbon onLoad"}
        theirs = self._source_callbacks()
        shared = sorted(
            {
                name
                for entry in rs.ribbon_entries(self.target)
                for name in [rs.split_callback_name(entry.callback.name)[1]]
                if name.casefold() in theirs and name.casefold() not in renamed
            },
            key=str.casefold,
        )
        if shared:
            self.note(
                f"This file's ribbon and {self.src_file}'s both call {', '.join(shared)}. Office finds a "
                "ribbon callback by name in every open file, so with both loaded one ribbon can run the "
                "other add-in's procedure: give this file's its own name.", minor=True
            )
        src_host, tgt_host = self.source.baseline.host_kind, self.target.baseline.host_kind
        if src_host != tgt_host:
            self.note(
                f"{self.src_file} is a {HOST_LABELS[src_host]} file and this one is {HOST_LABELS[tgt_host]}: "
                f"code that uses {HOST_LABELS[src_host]} objects will not run here."
            )
        part_path = self.placed[0].where.container.part_path if self.placed else ""
        if part_path.lower().endswith("/customui.xml") and any(
            p.path.lower().endswith("customui14.xml") for p in rs.ribbon_parts(self.target)
        ):
            self.note(
                "This file also has customUI14.xml, which Office 2010 and later use instead of "
                "customUI.xml; the control will only show in Office 2007."
            )
        for mod in [m for m in draft.modules if m.id in self.plan.new_module_ids]:
            problem = validate_module_name(mod.current_name, draft, exclude_id=mod.id)
            if problem:
                self.plan.problems.append(f"{mod.current_name}: {problem}")
        if self.check_references and self.new_modules:
            self._bring_references(draft)
        self.plan.warnings.extend(self.notes)
        self.plan.minor.extend(self.minor)

    def _bring_references(self, draft: DocumentDraft) -> None:
        """Add the libraries the source declares and this file does not (Tools → References).

        The copied code compiles against the source's references, so each
        registered library the target lacks goes on the plan's draft and the
        save declares it. References to another VBA project or to a control
        library cannot be added that way: they are reported.
        """
        guids = {r.guid.casefold() for r in _references(self.target) if r.guid}
        guids |= {r.guid.casefold() for r in draft.added_references}
        names = {r.name.casefold(): r for r in _references(self.target)}
        # The source's own host library is not one its author chose: code run in another
        # host is reported by _final_checks. The target's own one is always there.
        built_in = _STANDARD_REFERENCES | {
            _HOST_LIBRARIES[host]
            for host in (self.source.baseline.host_kind, self.target.baseline.host_kind)
            if host in _HOST_LIBRARIES
        }
        added: list[str] = []
        for ref in _references(self.source):
            guid = ref.guid.casefold()
            twin = names.get(ref.name.casefold())
            if twin is not None and ref.description and ref.description.casefold() == twin.description.casefold():
                continue  # the same library, registered under another id (MSForms' is per user)
            if guid in built_in or (guid and guid in guids):
                continue
            if guid == _MSFORMS_GUID:
                if not self.forms:  # a copied UserForm brings it
                    self.note(
                        f"{self.src_file} references Microsoft Forms 2.0 and this file does not. If the "
                        "copied code uses it, add it in the VBA editor (Tools → References)."
                    )
                continue
            same_name = names.get(ref.name.casefold())
            if same_name is not None:
                self.note(
                    f"{self.src_file} references {ref.name} ({ref.description or ref.libid}) and this file "
                    f"has a different library of that name ({same_name.description or same_name.libid}): "
                    "check the copied code compiles (Debug → Compile)."
                )
                continue
            library = ref.library()
            if library is None:
                what = "the VBA project" if ref.kind == "project" else "the control library"
                self.note(
                    f"{self.src_file} references {what} {ref.name} and this file does not. If the copied "
                    "code uses it, add it in the VBA editor (Tools → References)."
                )
                continue
            draft.added_references.append(library)
            guids.add(guid)
            added.append(library.display())
        if added:
            self.plan.summary.append(f"Library references: {', '.join(added)}")


def _integer_arithmetic(pieces: list[int | str]) -> int | None:
    """The value of whole numbers joined by ``+ - * \\`` and brackets, with VBA's
    precedence (negation, then ``*``, then ``\\``, then ``+ -``); None when it is not that."""
    at = 0

    def peek() -> int | str | None:
        return pieces[at] if at < len(pieces) else None

    def unary() -> int | None:
        nonlocal at
        tok = peek()
        if tok in ("-", "+"):
            at += 1
            value = unary()
            return None if value is None else (-value if tok == "-" else value)
        if isinstance(tok, int):
            at += 1
            return tok
        if tok == "(":
            at += 1
            value = binary(0)
            if value is None or peek() != ")":
                return None
            at += 1
            return value
        return None

    levels = (("+", "-"), ("\\",), ("*",))

    def binary(level: int) -> int | None:
        nonlocal at
        operand = (lambda: binary(level + 1)) if level + 1 < len(levels) else unary
        value = operand()
        while value is not None and peek() in levels[level]:
            op = peek()
            at += 1
            right = operand()
            if right is None:
                return None
            if op == "+":
                value += right
            elif op == "-":
                value -= right
            elif op == "*":
                value *= right
            elif right == 0:
                return None
            else:
                value = abs(value) // abs(right) * (1 if (value < 0) == (right < 0) else -1)
        return value

    result = binary(0) if pieces else None
    return result if at == len(pieces) else None


def _declare_without_alias(toks: list[_Tok], k: int) -> _Tok | None:
    """The ``Lib "..."`` string of the Declare statement naming token ``k``, when it has no Alias."""
    if k < 2 or _word(toks[k - 1]) not in ("sub", "function"):
        return None
    before = _word(toks[k - 2])
    if before == "ptrsafe":
        before = _word(toks[k - 3]) if k >= 3 else ""
    if before != "declare" or k + 2 >= len(toks):
        return None
    if _word(toks[k + 1]) != "lib" or toks[k + 2].kind != "str":
        return None
    if k + 3 < len(toks) and _word(toks[k + 3]) == "alias":
        return None
    return toks[k + 2]


def _call_start(toks: list[_Tok], close: int) -> int | None:
    """The token of the called name, for the ``)`` at ``close``."""
    depth = 0
    for j in range(close, -1, -1):
        if toks[j].kind == "nl":
            return None
        depth += _is_op(toks[j], ")") - _is_op(toks[j], "(")
        if depth == 0:
            return j - 1 if j >= 1 and toks[j - 1].kind == "id" else None
    return None


def _numeric_argument(mod: _Module, k: int) -> bool:
    """The collection at token ``k`` is indexed by a variable or constant that holds a number."""
    toks = mod.toks
    if k + 3 >= len(toks) or toks[k + 2].kind != "id" or not _is_op(toks[k + 3], ")"):
        return False
    name = _word(toks[k + 2])
    item = next((i for i in mod.items if i.start <= toks[k].start < i.end), None)
    places = [item] if item is not None and name in _local_names(mod, item) else mod.by_name.get(name, [item])
    for place in places:
        span = [toks[j] for j in mod.token_range(place.start, place.end)] if place is not None else []
        for before, tok, after, kind in zip([None, *span], span, [*span[1:], None], [*span[2:], None, None]):
            if _word(tok) == name and (
                (_word(before) == "for" and _is_op(after, "="))
                or (_word(after) == "as" and _word(kind) in ("long", "integer", "byte", "longlong", "longptr"))
            ):
                return True
    return False


def _names_a_sheet_elsewhere(mod: _Module, k: int) -> bool:
    """The string at token ``k`` names a sheet of another workbook, or one being made:
    ``Worksheets("Data")`` of whatever is active, ``ws.Name = "Data"``."""
    if _argument_of(mod, k)[0] in ("worksheets", "sheets", "charts"):
        return True  # one of the source's own is known already (_sheet_check)
    toks = mod.toks
    if k < 2 or not _is_op(toks[k - 1], "=") or _word(toks[k - 2]) != "name":
        return False
    j = k - 1
    while j > 0 and toks[j - 1].kind != "nl" and not _is_op(toks[j - 1], ":"):
        j -= 1
    return _word(toks[j]) not in ("if", "elseif", "do", "while", "until", "loop", "select", "case")


def _call_shape(signature: str) -> str:
    """What a call has to match: the parameters without their names' case and defaults, and the kind."""
    kind = re.search(r"\b(Sub|Function|Property\s+\w+)\b", signature, re.IGNORECASE)
    parts = []
    for seg in _parameter_segments(signature):
        words = [_word(t) or t.text for t in seg]
        parts.append(" ".join(w for w in words if w not in ("byref", "byval")))
    return f"{kind.group(1).casefold() if kind else ''}({', '.join(parts)})"


def _reached(project: _Project, model: _Module, item: _Item) -> set[str]:
    """Every name (casefolded) procedure ``item`` uses, and the procedures it calls use."""
    words: set[str] = set()
    queue, seen = [(model, item)], set()
    while queue:
        mod, current = queue.pop()
        if (mod.name, current.start) in seen:
            continue
        seen.add((mod.name, current.start))
        for k in mod.token_range(current.code_start, current.end):
            if mod.toks[k].kind != "id":
                continue
            words.add(mod.toks[k].text.casefold())
            for ref in project.resolve(mod, k):
                if ref.item is not None and ref.item.kind == "proc" and ref.module.kind == "standard":
                    queue.append((ref.module, ref.item))
    return words


def _group_key(where: PortTarget) -> tuple[str, int] | None:
    if where.new_tab:
        return (where.container.part_path, -1)  # every control bound for a new tab shares it
    if not where.new_group:
        return None
    return (where.container.part_path, where.container.open_start)


def _containers_like(text: str, where: PortTarget) -> list[rs.RibbonContainer]:
    element = where.container.element
    path = where.container.part_path
    if element == "tabs":
        return rs.find_tab_lists(text, path)
    if element == "tab":
        return rs.find_tabs(text, path)
    return [c for c in rs.find_containers(text, path) if c.element == element]


def _current_container(target: DocumentDraft, text: str, where: PortTarget) -> rs.RibbonContainer:
    """``where``'s container (found in ``target``'s ribbon) in ``text``, after earlier inserts."""
    original_part = target.xml_part_by_path(where.container.part_path)
    if where.new_ribbon or original_part is None:
        original_part = None  # the ribbon this copy made: its one tab list
    original = _containers_like((original_part.text or "") if original_part else ss.blank_ribbon_xml(), where)
    same = [c for c in original if c.control_id == where.container.control_id]
    nth = next((i for i, c in enumerate(same) if c.open_start == where.container.open_start), 0)
    now = [c for c in _containers_like(text, where) if c.control_id == where.container.control_id]
    if nth >= len(now):
        raise PortError(f"{where.describe()} is no longer in this file's ribbon.")
    return now[nth]


def _is_macro(item: _Item) -> bool:
    """A Sub without required arguments: runnable by name (Alt+F8, Application.Run, OnKey)."""
    if not re.match(r"^(?:(?:Public|Private|Friend|Static)\s+)*Sub\b", item.signature, re.IGNORECASE):
        return False
    return all(_word(seg[0]) in ("optional", "paramarray") for seg in _parameter_segments(item.signature))


_AUTO_MACROS = frozenset({"auto_open", "auto_close", "auto_activate", "auto_deactivate"})


def auto_macros(draft: DocumentDraft) -> frozenset[str]:
    """The Subs (casefolded) this file's program runs by their name."""
    return WORD_AUTO_MACROS if draft.baseline.host_kind == "word" else _AUTO_MACROS


# Workbook members code in ThisWorkbook may use without "Me.": the class copy says ThisWorkbook.
_WORKBOOK_MEMBERS = frozenset(
    {
        "worksheets", "sheets", "charts", "names", "path", "fullname", "saved", "isaddin",
        "windows", "vbproject", "customdocumentproperties", "builtindocumentproperties",
        "styles", "codename", "activesheet", "save", "saveas", "savecopyas", "readonly",
        "protect", "unprotect", "fileformat", "customxmlparts",
    }
)


# The same for ThisDocument. Without Name and Close, which are also statements of VBA.
_DOCUMENT_MEMBERS = frozenset(
    {
        "activewindow", "attachedtemplate", "bookmarks", "builtindocumentproperties", "characters", "codename",
        "comments", "content", "contentcontrols", "customdocumentproperties", "customxmlparts", "endnotes",
        "exportasfixedformat", "fields", "footnotes", "formfields", "fullname", "hyperlinks", "inlineshapes",
        "mailmerge", "pagesetup", "paragraphs", "path", "printout", "protect", "protectiontype", "range",
        "readonly", "revisions", "save", "saveas", "saveas2", "saved", "sections", "sentences", "shapes",
        "storyranges", "styles", "tables", "tablesofcontents", "trackrevisions", "undo", "unprotect", "variables",
        "vbproject", "windows", "words",
    }
)


@dataclass(frozen=True)
class _HostBook:
    """The module that holds a file's own events, and what an export calls its copy."""

    name: str  # what code calls it in any file, whatever its code name
    clsid: str
    events: str  # how its event procedures start
    noun: str
    members: frozenset[str]
    class_end: str
    holder_end: str


_HOST_BOOKS = {
    "excel": _HostBook("ThisWorkbook", "00020819-0000-0000-c000-000000000046", "workbook_", "workbook",
                       _WORKBOOK_MEMBERS, "Workbook", "Book"),
    "word": _HostBook("ThisDocument", "00020906-0000-0000-c000-000000000046", "document_", "document",
                      _DOCUMENT_MEMBERS, "Document", "Doc"),
}
_BOOK_EVENTS = tuple(b.events for b in _HOST_BOOKS.values())


def _is_workbook_draft(module: ModuleDraft) -> bool:
    """Is it ThisWorkbook or ThisDocument (whatever its code name)?"""
    if module.project_item_kind != "document":
        return False
    header = (module.hidden_header or "").casefold()
    # Word names the template a document's module is based on: "1Normal.ThisDocument".
    return '.thisdocument"' in header or any(
        b.clsid in header or module.current_name.casefold() == b.name.casefold() for b in _HOST_BOOKS.values()
    )


def _workbook_module(project: _Project) -> _Module | None:
    """The source's ThisWorkbook or ThisDocument (whatever its code name)."""
    found = [m for m in project.modules.values() if m.kind == "document" and _is_workbook_draft(m.draft)]
    return found[0] if found else None


def _target_workbook_module(draft: DocumentDraft) -> ModuleDraft | None:
    found = [m for m in draft.modules if not m.is_deleted and _is_workbook_draft(m)]
    return found[0] if found else None


def _event_names_of(item: _Item) -> list[str]:
    return [n.name for key, n in item.names.items() if key.startswith(_BOOK_EVENTS) and n.what == "proc"]


def _event_names(book: _Module) -> list[str]:
    return [name for item in book.items if item.kind == "proc" for name in _event_names_of(item)]


_CONTINUATION_RE = re.compile(r"[ \t]+_[ \t]*\r?\n\s*")


def _header(body: str, line: _Line) -> str:
    """The declaration of the procedure that starts on ``line``, on one line.

    Continued lines are joined, and ``Sub X(a): a.Go: End Sub`` gives
    ``Sub X(a)``: the code after the first top-level ``:`` is not part of it.
    """
    end, depth = line.end, 0
    for i, tok in enumerate(line.toks):
        if _is_op(tok, "("):
            depth += 1
        elif _is_op(tok, ")"):
            depth -= 1
        elif _is_op(tok, ":") and depth <= 0:
            end = line.toks[i - 1].end if i else line.start
            break
    return _CONTINUATION_RE.sub(" ", body[line.start : end]).strip()


def _parameter_list(signature: str) -> tuple[str, list[_Tok]]:
    """The text between a declaration's parentheses (continued lines joined), and its tokens."""
    toks = _lex(signature)
    open_ = next((i for i, t in enumerate(toks) if _is_op(t, "(")), None)
    if open_ is None:
        return "", []
    depth = 0
    for j in range(open_, len(toks)):
        if _is_op(toks[j], "("):
            depth += 1
        elif _is_op(toks[j], ")"):
            depth -= 1
            if depth == 0:
                text = _CONTINUATION_RE.sub(" ", signature[toks[open_].end : toks[j].start])
                return text.strip(), toks[open_ + 1 : j]
    return "", []


def _parameter_text(signature: str) -> str:
    return _parameter_list(signature)[0]


def _parameter_segments(signature: str) -> list[list[_Tok]]:
    return _segments(_parameter_list(signature)[1])


def _parameter_names(signature: str) -> list[str]:
    names = []
    for seg in _parameter_segments(signature):
        words = [t for t in seg if t.kind == "id"]
        while words and _word(words[0]) in ("optional", "byval", "byref", "paramarray"):
            words.pop(0)
        if words:
            names.append(words[0].text)
    return names


def _local_names(mod: _Module, item: _Item) -> set[str]:
    """Parameters and local variables of procedure ``item`` (casefolded)."""
    names = {n.casefold() for n in _parameter_names(item.signature)}
    toks = [mod.toks[k] for k in mod.token_range(item.code_start, item.end)]
    start = True
    for i, tok in enumerate(toks):
        if tok.kind == "nl" or _is_op(tok, ":"):
            start = True
            continue
        if start and _word(tok) in ("dim", "static", "const", "redim"):
            depth = 0
            expect = True
            for t in toks[i + 1 :]:
                if t.kind == "nl" or (_is_op(t, ":") and depth == 0):
                    break
                if _is_op(t, "("):
                    depth += 1
                elif _is_op(t, ")"):
                    depth -= 1
                elif _is_op(t, ",") and depth == 0:
                    expect = True
                elif expect and t.kind == "id" and _word(t) not in ("preserve", "withevents"):
                    names.add(t.text.casefold())
                    expect = False
        start = False
    return names
_SETTING_CALLS = frozenset({"savesetting", "getsetting", "deletesetting", "getallsettings"})


def _is_routine(item: _Item) -> bool:
    """A Sub or Function (not a Property): Excel can find it by name."""
    return bool(
        re.match(r"^(?:(?:Public|Private|Friend|Static|Global)\s+)*(?:Sub|Function)\b", item.signature, re.IGNORECASE)
    )


def _argument_of(mod: _Module, k: int) -> tuple[str, str, int, str]:
    """(callee, its qualifier, argument position, argument name) for token ``k``.

    ``SaveSetting "A", "B"`` gives ("savesetting", "", 0, "") for "A";
    ``CommandBars.Add(Name:="X")`` gives ("add", "commandbars", 0, "name") for "X".
    Empty strings when ``k`` is not a plain argument.
    """
    toks = mod.toks
    named = _word(toks[k - 2]) if k >= 2 and _is_op(toks[k - 1], ":=") else ""
    j = k - 3 if named else k - 1
    depth, position = 0, 0
    while j >= 0:
        tok = toks[j]
        if tok.kind == "nl" or (_is_op(tok, ":") and depth == 0):
            break
        if _is_op(tok, ")"):
            depth += 1
        elif _is_op(tok, "("):
            if depth == 0:
                callee = toks[j - 1] if j >= 1 else None
                qualifier = toks[j - 3] if j >= 3 and _is_op(toks[j - 2], ".") else None
                return _word(callee), _word(qualifier), position, named
            depth -= 1
        elif _is_op(tok, ",") and depth == 0:
            position += 1
        elif depth == 0 and tok.kind == "id" and (j + 1 > k - 1 or not _is_op(toks[j + 1], ".")):
            # A statement call (no parentheses): the last name of the leading dotted chain.
            start = j
            while start >= 2 and _is_op(toks[start - 1], ".") and toks[start - 2].kind == "id":
                start -= 2
            before = toks[start - 1] if start >= 1 else None
            if before is None or before.kind == "nl" or _is_op(before, ":") or _word(before) == "call":
                qualifier = toks[j - 2] if j >= 2 and _is_op(toks[j - 1], ".") else None
                return _word(tok), _word(qualifier), position, named
            return "", "", 0, ""
        j -= 1
    return "", "", 0, ""


def _state_role(mod: _Module, k: int) -> str | None:
    """What shared state token ``k`` (a string or a name) names, if any."""
    toks = mod.toks
    if k >= 3 and _is_op(toks[k - 1], "=") and _word(toks[k - 2]) == "tag" and _is_op(toks[k - 3], "."):
        return "tag"  # control.Tag = "..."
    callee, qualifier, position, named = _argument_of(mod, k)
    if named == "tag":
        return "tag"
    if callee in _SETTING_CALLS and (position == 0 and not named or named == "appname"):
        return "setting"
    if callee == "commandbars" and position == 0 and not named:
        return "bar_ref"
    if callee == "add" and qualifier == "commandbars" and (position == 0 and not named or named == "name"):
        return "bar_new"
    if callee == "onkey" and position == 0 and not named:
        return "onkey"
    return None


def _shortcuts_of(mod: _Module) -> set[str]:
    return {
        tok.text
        for k, tok in enumerate(mod.toks)
        if tok.kind == "str" and _state_role(mod, k) == "onkey"
    }


def _new_module(name: str, body: str, *, standard: bool) -> ModuleDraft:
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


_SHEET_HEADER = (
    'Attribute VB_Name = "Sheet"\nAttribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"\n'
    "Attribute VB_GlobalNameSpace = False\nAttribute VB_Creatable = False\n"
    "Attribute VB_PredeclaredId = True\nAttribute VB_Exposed = True\n"
    "Attribute VB_TemplateDerived = False\nAttribute VB_Customizable = True\n"
)


def _new_sheet_module(name: str, body: str, header: str) -> ModuleDraft:
    """The code module of a worksheet an export adds: a document module, as Excel writes one.

    It is the sheet's code name, so it is not renamed or deleted on its own.
    """
    return ModuleDraft(
        id=new_module_id(),
        origin_name=None,
        current_name=name,
        body=body,
        kind=ModuleDisplayKind.AMBIGUOUS,
        pyopenvba_kind="other",
        is_new=True,
        is_deleted=False,
        destructive_ops_safe=True,
        can_delete=False,
        can_rename=False,
        restriction_reason=DOCUMENT,
        hidden_header=header,
        project_item_kind="document",
    )


def _new_form_module(name: str, body: str, header: str, storage) -> ModuleDraft:
    return ModuleDraft(
        id=new_module_id(),
        origin_name=None,
        current_name=name,
        body=body,
        kind=ModuleDisplayKind.AMBIGUOUS,
        pyopenvba_kind="other",
        is_new=True,
        is_deleted=False,
        destructive_ops_safe=True,
        can_delete=True,
        can_rename=True,
        hidden_header=header,
        project_item_kind="userform",
        form_storage=storage,
    )


def _unfold(model: _Module, item: _Item) -> tuple[_Module, _Item]:
    """``item`` with its declaration and its End statement on lines of their own.

    ``Sub X(): a: End Sub`` becomes three lines, so a call can go inside it:
    a call put before its last line would land at module level, outside any
    procedure, which does not compile.
    """
    span = [model.toks[k] for k in model.token_range(item.code_start, item.end)]
    ends = [
        i
        for i in range(len(span) - 1)
        if _word(span[i]) == "end" and _word(span[i + 1]) in ("sub", "function", "property")
    ]
    if item.kind != "proc" or not ends:
        return model, item
    body = model.body
    edits: list[tuple[int, int, str]] = []
    first_line = next((i for i, t in enumerate(span) if t.kind == "nl"), len(span))
    after_decl = next((i for i in range(first_line) if _is_op(span[i], ":")), None)
    end = ends[-1]
    before_end = span[end - 1] if end > 0 else None
    if after_decl is not None and _is_op(before_end, ":") and end - 1 == after_decl:
        edits.append((span[after_decl].start, span[end].start, "\n"))  # Sub X(): End Sub
    else:
        if after_decl is not None:
            colon = span[after_decl]
            rest = colon.end
            while rest < len(body) and body[rest] in " \t":
                rest += 1
            edits.append((colon.start, rest, "\n    "))
        if _is_op(before_end, ":"):
            assert before_end is not None
            start = before_end.start
            while start > 0 and body[start - 1] in " \t":
                start -= 1
            edits.append((start, span[end].start, "\n"))
    if not edits:
        return model, item
    for start, stop, text in sorted(edits, reverse=True):
        body = body[:start] + text + body[stop:]
    unfolded = _model(model.draft, body)
    return unfolded, unfolded.items[item.index]


def _call_from(model: _Module, item: _Item, line: str) -> str:
    """``model``'s body with ``line`` (a call) added to procedure ``item``.

    At its end, after its own code; at its start when it can leave early
    (Exit Sub), so the call is not skipped.
    """
    model, item = _unfold(model, item)
    body = model.body
    span = [model.toks[k] for k in model.token_range(item.code_start, item.end)]
    leaves = any(
        _word(a) == "exit" and _word(b) in ("sub", "function", "property") for a, b in pairwise(span)
    )
    if leaves:
        first_nl = next(
            (t for t in model.toks if t.kind == "nl" and t.start >= item.code_start), None
        )
        at = first_nl.end if first_nl is not None else item.code_start
        return body[:at] + line + body[at:]
    return body[: item.last_line_start] + line + body[item.last_line_start :]


def _first_parameter(signature: str) -> str:
    names = _parameter_names(signature)
    return names[0] if names else ""


def _swap_prefix(xml: str, src: str, tgt: str) -> str:
    """Element names of ``xml`` moved from namespace prefix ``src`` to ``tgt``."""
    if src == tgt:
        return xml

    def fix(m: re.Match) -> str:
        slash, prefix, name = m.group(1), (m.group(2) or "").rstrip(":"), m.group(3)
        if prefix != src:
            return m.group(0)
        return f"<{slash}{tgt + ':' if tgt else ''}{name}"

    return re.sub(r"<(/?)([A-Za-z_][\w.-]*:)?([A-Za-z_][\w.-]*)", fix, xml)


# -- applying ------------------------------------------------------------------------------------


def apply_port(target: DocumentDraft, plan: PortPlan) -> None:
    """Make ``target`` hold what ``plan`` computed (call inside one undo step)."""
    result = plan.draft
    if result is None:
        raise PortError("This import cannot be applied.")
    existing = {m.id: m for m in target.modules}
    for module in result.modules:
        mine = existing.get(module.id)
        if mine is None:
            target.modules.append(module)
            continue
        mine.body = module.body
        if module.form_storage is not mine.form_storage:
            mine.form_storage = module.form_storage
    for part in result.xml_parts:
        mine = target.xml_part_by_path(part.path)
        if mine is None:
            target.xml_parts.append(part)
        elif mine.text != part.text:
            mine.text = part.text
    target.binary_parts[:] = result.binary_parts
    target.removed_parts[:] = result.removed_parts
    have = {r.guid.casefold() for r in target.added_references}
    target.added_references.extend(r for r in result.added_references if r.guid.casefold() not in have)
