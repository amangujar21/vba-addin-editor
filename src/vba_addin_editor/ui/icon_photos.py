"""Ribbon icons as Tk pictures: Office's own (``icon_store``) and custom ones, at the screen's scale.

One per window (``of(widget)``). Asking for an icon that is not known yet
answers None and has it read in the background; ``listen`` says when to redraw.
"""

from __future__ import annotations

import base64
import tkinter as tk
from collections.abc import Callable, Iterable
from typing import Any

from vba_addin_editor.services import icon_service
from vba_addin_editor.services.icon_store import IconStore
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.theme import px

SMALL = 16  # an icon's size in a stack of three, a menu or a list, at 96 DPI
LARGE = 32
POLL_MS = 150


def of(widget: tk.Misc) -> IconPhotos | None:
    """The window's icons (None in a window made without the editor)."""
    return getattr(widget._root(), "_vbaae_icons", None)  # type: ignore[attr-defined]


class IconPhotos:
    def __init__(self, app: Any, store: IconStore) -> None:
        self.app = app
        self.store = store
        self._photos: dict[tuple, tk.PhotoImage | None] = {}
        self._waiting: set[str] = set()  # asked for while a reading was under way
        self._listeners: list[Callable[[], None]] = []
        self._after: str | None = None
        self._holds_gc = False
        app.root._vbaae_icons = self

    def listen(self, redraw: Callable[[], None]) -> None:
        self._listeners.append(redraw)

    def unlisten(self, redraw: Callable[[], None]) -> None:
        if redraw in self._listeners:
            self._listeners.remove(redraw)

    # -- pictures ------------------------------------------------------------

    def _photo(self, key: tuple, make: Callable[[], bytes | None], gap: int) -> tk.PhotoImage | None:
        if key not in self._photos:
            data = make()
            if data is None:
                return None
            try:
                photo = tk.PhotoImage(master=self.app.root, data=base64.b64encode(data).decode("ascii"))
                if gap:  # clear pixels at the right, for a list that sets its text there
                    wide = tk.PhotoImage(master=self.app.root, width=photo.width() + gap, height=photo.height())
                    wide.tk.call(wide, "copy", photo, "-to", 0, 0)
                    photo = wide
            except tk.TclError:
                photo = None
            self._photos[key] = photo
        return self._photos[key]

    def office(self, name: str, size: int = SMALL, *, gap: float = 0) -> tk.PhotoImage | None:
        """Office's icon ``name`` at ``size`` (96 DPI) for the palette's ground; None while not known."""
        dark = theme.palette() is theme.DARK
        edge = px(size)
        return self._photo(
            (name.casefold(), edge, dark, gap), lambda: self.store.picture(name, edge, dark=dark), px(gap) if gap else 0
        )

    def custom(self, data: bytes, size: int = SMALL, *, gap: float = 0) -> tk.PhotoImage | None:
        """A picture from the file, scaled as Office scales it."""
        edge = px(size)
        return self._photo((hash(data), len(data), edge, gap), lambda: icon_service.shown_picture(data, edge),
                           px(gap) if gap else 0)

    # -- reading what is missing ---------------------------------------------

    def want(self, names: Iterable[str]) -> None:
        """Have the icons ``names`` read, in both sizes, unless they are known."""
        names = {name for name in names if name}
        if self.store.busy:
            self._waiting |= names
            return
        if self.store.request(names, (px(SMALL), px(LARGE))):
            if not self._holds_gc:
                self.app._hold_gc()  # Tk objects must not be collected on the reading's thread
                self._holds_gc = True
            if self._after is None:
                self._after = self.app.root.after(POLL_MS, self._poll)

    def _poll(self) -> None:
        self._after = None
        if self.store.busy:
            self._after = self.app.root.after(POLL_MS, self._poll)
            return
        if self._holds_gc:
            self._holds_gc = False
            self.app._release_gc()
        waiting, self._waiting = self._waiting, set()
        for redraw in list(self._listeners):
            redraw()
        self.want(waiting)

    def close(self) -> None:
        """The window goes: no more redraws, and the reading ends early."""
        self.store.cancel()
        if self._after is not None:
            try:
                self.app.root.after_cancel(self._after)
            except tk.TclError:
                pass
            self._after = None
