"""The Office files the editor opens: one table, used by every layer.

Each application has a macro-enabled document (.xlsm, .docm, .pptm) and an
add-in (.xlam, .dotm, .ppam). Word's add-in is the macro-enabled template: Word
loads it from its Startup folder or from Templates and Add-ins, and its ribbon
and macros are then there for every document.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Literal

HostKind = Literal["excel", "powerpoint", "word"]
Extension = Literal[".xlam", ".xlsm", ".ppam", ".pptm", ".dotm", ".docm"]

HOST_LABELS: dict[str, str] = {"excel": "Excel", "powerpoint": "PowerPoint", "word": "Word"}
_HOST_EXES = {"excel": "EXCEL.EXE", "powerpoint": "POWERPNT.EXE", "word": "WINWORD.EXE"}
_MAIN_PARTS = {"excel": "xl/workbook.xml", "powerpoint": "ppt/presentation.xml", "word": "word/document.xml"}


@dataclass(frozen=True)
class FileType:
    extension: Extension
    host: HostKind
    name: str  # "Excel workbook", for one file
    picker: str  # what the file dialogs call it
    main_type: str  # content type of the main part
    is_addin: bool  # loaded beside the user's documents; otherwise it is one of them

    @property
    def label(self) -> str:
        return HOST_LABELS[self.host]

    @property
    def exe(self) -> str:
        return _HOST_EXES[self.host]

    @property
    def main_part(self) -> str:
        return _MAIN_PARTS[self.host]

    @property
    def vba_entry(self) -> str:
        return f"{self.main_part.partition('/')[0]}/vbaProject.bin"


FILE_TYPES: tuple[FileType, ...] = (
    FileType(".xlam", "excel", "Excel add-in", "Excel Add-in",
             "application/vnd.ms-excel.addin.macroEnabled.main+xml", True),
    FileType(".xlsm", "excel", "Excel workbook", "Excel Macro-Enabled Workbook",
             "application/vnd.ms-excel.sheet.macroEnabled.main+xml", False),
    FileType(".ppam", "powerpoint", "PowerPoint add-in", "PowerPoint Add-in",
             "application/vnd.ms-powerpoint.addin.macroEnabled.main+xml", True),
    FileType(".pptm", "powerpoint", "PowerPoint presentation", "PowerPoint Macro-Enabled Presentation",
             "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml", False),
    FileType(".dotm", "word", "Word add-in", "Word Add-in (Macro-Enabled Template)",
             "application/vnd.ms-word.template.macroEnabledTemplate.main+xml", True),
    FileType(".docm", "word", "Word document", "Word Macro-Enabled Document",
             "application/vnd.ms-word.document.macroEnabled.main+xml", False),
)
SUPPORTED_EXTENSIONS: tuple[str, ...] = tuple(t.extension for t in FILE_TYPES)
UNSUPPORTED_MESSAGE = (
    f"Only {', '.join(SUPPORTED_EXTENSIONS[:-1])} and {SUPPORTED_EXTENSIONS[-1]} files are supported."
)

_BY_EXTENSION: dict[str, FileType] = {t.extension: t for t in FILE_TYPES}


def file_type(file: Path | str) -> FileType | None:
    """The type of ``file`` (a path, or just an extension); None when it is not supported."""
    suffix = file.suffix if isinstance(file, Path) else file
    return _BY_EXTENSION.get(suffix.lower())


def is_document(path: Path) -> bool:
    """Is ``path`` something the user works in (a workbook, not an add-in)?"""
    found = file_type(path)
    return found is not None and not found.is_addin


def dialog_filetypes() -> list[tuple[str, str]]:
    """What the open dialogs offer."""
    return [
        ("Supported Office VBA files", ";".join(f"*{t.extension}" for t in FILE_TYPES)),
        *((t.picker, f"*{t.extension}") for t in FILE_TYPES),
    ]


def new_filetypes() -> list[tuple[str, str]]:
    return [(t.picker, f"*{t.extension}") for t in FILE_TYPES]
