"""What Excel has loaded of the add-ins it was made ready for, kept between runs.

Excel keeps an add-in ready for in-place updates after the editor closes.
Remembering that spares loading it once more when the editor is started again.
An entry is only a claim: the workbook in Excel must still carry its token
(``HostSwap.can_patch``) and the file its hash, so a stale one does no harm.
"""

from __future__ import annotations

import json
from dataclasses import asdict
from pathlib import Path

from vba_addin_editor.platform.paths import appdata_root
from vba_addin_editor.platform.session_store import write_json_atomic
from vba_addin_editor.services.live_patch import LiveSession


def _read(file: Path) -> dict[Path, LiveSession]:
    """The entries of ``file``; anything unreadable is left out."""
    try:
        data = json.loads(file.read_text(encoding="utf-8"))
        entries = data.items()
    except (OSError, ValueError, AttributeError):
        return {}
    found: dict[Path, LiveSession] = {}
    for name, value in entries:
        try:
            session = LiveSession(**value)
        except TypeError:
            continue
        kinds = (str, str, int, bool, bool)
        if all(type(v) is kind for v, kind in zip(asdict(session).values(), kinds, strict=True)):
            found[Path(name)] = session
    return found


class LiveSessions(dict[Path, LiveSession]):
    """A dict that writes itself to disk; only setting and popping an entry are used."""

    def __init__(self, file: Path | None = None) -> None:
        self._file = file or appdata_root() / "live.json"
        super().__init__(_read(self._file))

    def __setitem__(self, path: Path, session: LiveSession) -> None:
        super().__setitem__(path, session)
        self._write(path, session)

    def pop(self, path: Path, default: LiveSession | None = None) -> LiveSession | None:  # type: ignore[override]
        known = super().pop(path, default)
        self._write(path, None)
        return known

    def _write(self, path: Path, session: LiveSession | None) -> None:
        entries = _read(self._file)  # another editor window may have added its own
        if entries.pop(path, None) is None and session is None:
            return
        if session is not None:
            entries[path] = session
        try:
            write_json_atomic(self._file, {str(p): asdict(s) for p, s in entries.items()})
        except OSError:
            pass  # only costs a load the next time
