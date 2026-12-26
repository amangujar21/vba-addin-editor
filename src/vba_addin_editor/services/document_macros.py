"""Macros a document runs without code or the ribbon: buttons on sheets, slides, Word fields and keys.

Read from the draft's XML and, for the parts that are not XML to the editor
(VML drawings), from its package. Only ever used to warn before code is deleted.
"""

from __future__ import annotations

import re

from vba_addin_editor.adapters.ooxml_package_adapter import open_package
from vba_addin_editor.domain.document import DocumentDraft
from vba_addin_editor.services import ribbon_service as rs

_SHAPE_RE = re.compile(r'\smacro="([^"]+)"')
_VML_RE = re.compile(r"<x:FmlaMacro>([^<]+)</x:FmlaMacro>", re.IGNORECASE)
_SLIDE_RE = re.compile(r'action="ppaction://macro\?name=([^"&]+)"')
_KEY_RE = re.compile(r'macroName="([^"]+)"')
_FIELD_TEXT_RE = re.compile(r'<w:instrText\b[^>]*>([^<]*)</w:instrText>|<w:fldSimple\b[^>]*?\bw:instr="([^"]*)"|(</w:p>)')
_FIELD_RE = re.compile(r"\bMACROBUTTON\s+([\w.!']+)", re.IGNORECASE)


def macro_uses(draft: DocumentDraft) -> list[tuple[str, str]]:
    """(where, macro name as written there) for each macro the document's own content runs."""
    host = draft.baseline.host_kind
    found: list[tuple[str, str]] = []
    for part in draft.xml_parts:
        text = part.text or ""
        where = part.path.rsplit("/", 1)[-1]
        if host == "excel" and part.path.lower().startswith("xl/") and "macro=" in text:
            found += [(f"a button or shape ({where})", m) for m in _SHAPE_RE.findall(text)]
        elif host == "powerpoint" and "ppaction://macro" in text:
            found += [(f"an action on {where.removesuffix('.xml')}", m) for m in _SLIDE_RE.findall(text)]
        elif host == "word" and part.path.lower().startswith("word/"):
            if "MACROBUTTON" in text.upper() or "<w:instrText" in text:
                # Word splits a field's text over runs as it likes.
                fields = "".join(a or b or "\n" for a, b, _end in _FIELD_TEXT_RE.findall(text))
                found += [(f"a MACROBUTTON field ({where})", m) for m in _FIELD_RE.findall(rs.unescape(fields))]
            if "macroName=" in text:
                found += [("a keyboard shortcut or toolbar button", m) for m in _KEY_RE.findall(text)]
    package = draft.baseline.package_bytes
    if host == "excel" and package is not None:
        with open_package(package) as zf:
            for name in zf.namelist():
                if name.lower().startswith("xl/") and name.lower().endswith(".vml"):
                    text = zf.read(name).decode("utf-8", "replace")
                    found += [(f"a button ({name.rsplit('/', 1)[-1]})", m) for m in _VML_RE.findall(text)]
    return list(dict.fromkeys((where, rs.unescape(macro)) for where, macro in found))


def module_and_macro(name: str) -> tuple[str | None, str]:
    """``[0]!Module1.Go``, ``'Book.xlsm'!Go`` or ``PROJECT.MODULE1.GO`` as (module, macro)."""
    parts = name.rsplit("!", 1)[-1].split(".")
    return (parts[-2] if len(parts) > 1 else None), parts[-1]


# Subs that take the place of a command of Word's own, whose name they have (FileSave, EditPaste ...).
_COMMAND_RE = re.compile(r"(?:File|Edit|View|Insert|Format|Tools|Table|Window|Help|Mail|Doc|App|Web|Next|Prev)[A-Z]\w*")


def replaces_word_command(draft: DocumentDraft, name: str) -> bool:
    return draft.baseline.host_kind == "word" and _COMMAND_RE.fullmatch(name) is not None
