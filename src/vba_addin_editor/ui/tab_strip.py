"""Browser-style tabs in the top row: one per open add-in, the open one on a pill.

The strip only draws and reports: ``on_select(key)``, ``on_close(key)``,
``on_move(key, index)``, ``on_new()`` and ``on_menu(key, event)`` are the
window's. Tabs that do not fit share the width and shorten their names. A tab is dragged
along the strip to reorder it. ``tab_at(x_root, y_root)`` and
``show_drop(key)`` let other views drop things (a ribbon control, a macro)
onto a tab. Event handlers take event-like objects (``x_root``/``y_root``),
which tests pass.
"""

from __future__ import annotations

import tkinter as tk
from collections.abc import Callable
from dataclasses import dataclass

from vba_addin_editor.ui import shapes, theme
from vba_addin_editor.ui.theme import px
from vba_addin_editor.ui.widgets import Tooltip, icon, list_icon

DRAG_START_PX = 6
HEIGHT = 30
NEW_WIDTH = 40  # the + after the tabs
MIN_WIDTH, MAX_WIDTH = 84, 260
LEFT, MARK = 12, 30  # the name's left edge; room for the close mark on the right


@dataclass(frozen=True)
class TabInfo:
    key: str
    title: str
    tip: str = ""
    dirty: bool = False
    extension: str = ""
    waiting: bool = False  # a save is queued until Office lets go of the file


class _Chip(tk.Canvas):
    def __init__(self, strip: TabStrip, info: TabInfo) -> None:
        super().__init__(strip.row, height=px(HEIGHT), highlightthickness=0, borderwidth=0)
        self.strip = strip
        self.info = info
        self.active = False
        self.hover = False
        self.drop = False
        self.limit = px(MAX_WIDTH)
        self.tooltip = Tooltip(self, info.tip)
        self._drawn: tuple | None = None
        self.bind("<Enter>", lambda _e: self._set_hover(True), add=True)
        self.bind("<Leave>", lambda _e: self._set_hover(False), add=True)
        self.bind("<Button-2>", lambda _e: strip.on_close(info.key))
        self.bind("<Button-3>", lambda e: strip.on_menu(info.key, e))
        self.bind("<ButtonPress-1>", self._press, add=True)
        self.bind("<B1-Motion>", strip.motion)
        self.bind("<ButtonRelease-1>", strip.release)

    def _press(self, event) -> str:
        if event.x >= int(self.cget("width")) - px(MARK) and self.mark() == "×":
            self.strip.on_close(self.info.key)
            return "break"
        return self.strip.press(self.info.key, event)

    def _set_hover(self, hover: bool) -> None:
        self.hover = hover
        self.apply_palette()

    def mark(self) -> str:
        """What stands right of the name: unsaved changes, a save that waits, or the close button."""
        if self.hover:
            return "×"
        if self.info.waiting:
            return "…"
        if self.info.dirty:
            return "●"
        return "×" if self.active else ""

    def _measure(self, text: str) -> int:
        return int(self.tk.call("font", "measure", "TkDefaultFont", text))

    def natural_width(self) -> int:
        return min(px(LEFT + MARK) + self._measure(self.info.title), px(MAX_WIDTH))

    def _shortened(self, room: int) -> tuple[str, str]:
        """(name, extension) as they fit in ``room`` pixels."""
        title, extension = self.info.title, self.info.extension
        stem = title[: -len(extension)] if extension and title.endswith(extension) else title
        if self._measure(title) <= room:
            return stem, title[len(stem) :]
        while len(stem) > 1 and self._measure(stem + "…") > room:
            stem = stem[:-1]
        return stem + "…", ""

    def apply_palette(self) -> None:
        colors = theme.palette()
        width = min(self.natural_width(), self.limit)
        state = (colors.name, width, self.active, self.hover, self.drop, self.mark(), theme.scale())
        if state == self._drawn:
            return
        self._drawn = state
        height, middle = px(HEIGHT), px(HEIGHT) // 2
        self.delete("all")
        self.configure(background=colors.bg0, width=width)
        fill = colors.accent_bg if self.drop else colors.bg4 if self.active else colors.bg3 if self.hover else ""
        if fill:
            kind = "drop" if self.drop else "on" if self.active else "hover"
            pill = shapes.rounded_box(
                width, height, px(theme.RADIUS), fill, colors.bg0, colors.accent if self.drop else ""
            )
            self.create_image(0, 0, anchor="nw", image=shapes.put(self, f"vbaae.tab.{kind}.{width}", pill))
        stem, extension = self._shortened(width - px(LEFT + MARK))
        ink = colors.text if self.active or self.hover else colors.muted
        self.create_text(px(LEFT), middle, anchor="w", text=stem, fill=ink, font="TkDefaultFont")
        if extension:
            self.create_text(
                px(LEFT) + self._measure(stem), middle, anchor="w", text=extension, font="TkDefaultFont",
                fill=colors.file_color(extension) if self.active or self.hover else colors.faint,
            )
        mark, x = self.mark(), width - px(MARK) // 2
        if mark == "×":
            self.create_text(x, middle, text=icon("x"), font=theme.ICON_SMALL_FONT, fill=colors.faint)
        elif mark == "●":
            self.create_image(x, middle, image=list_icon(self, "dot", "warn", gap=0))
        elif mark:
            self.create_text(x, middle, text=mark, font=theme.BOLD_FONT, fill=colors.warn)


class TabStrip(tk.Frame):
    def __init__(
        self,
        master,
        *,
        on_select: Callable[[str], object],
        on_close: Callable[[str], object],
        on_move: Callable[[str, int], object],
        on_new: Callable[[], object],
        on_menu: Callable[[str, tk.Event], object],
    ) -> None:
        colors = theme.palette()
        super().__init__(master, background=colors.bg0)
        self.on_select = on_select
        self.on_close = on_close
        self.on_move = on_move
        self.on_new = on_new
        self.on_menu = on_menu
        self.row = tk.Frame(self, background=colors.bg0)
        self.row.pack(side="left", fill="y")
        self.new_btn = tk.Label(
            self, text=icon("plus"), font=theme.ICON_SMALL_FONT, width=3, cursor="hand2", background=colors.bg0,
            foreground=colors.faint,
        )
        self.new_btn.pack(side="left", padx=px(4, 0), fill="y")
        self.new_btn.bind("<Button-1>", lambda _e: self.on_new())
        self.new_btn.bind("<Enter>", lambda _e: self.new_btn.configure(foreground=theme.palette().text), add=True)
        self.new_btn.bind("<Leave>", lambda _e: self.new_btn.configure(foreground=theme.palette().faint), add=True)
        Tooltip(self.new_btn, "Open another add-in   Ctrl+O")
        self.bind("<Configure>", lambda _e: self._fit(), add=True)
        self.chips: dict[str, _Chip] = {}
        self.order: list[str] = []
        self.active: str | None = None
        self._drag: dict | None = None
        self._drop: str | None = None

    # -- contents ------------------------------------------------------------------------

    def set_tabs(self, tabs: list[TabInfo], active: str | None) -> None:
        keys = [t.key for t in tabs]
        same = keys == self.order and all(self.chips[t.key].info == t for t in tabs)
        if not same:
            for chip in self.chips.values():
                chip.destroy()
            self.chips = {}
            for info in tabs:
                chip = _Chip(self, info)
                chip.pack(side="left", padx=px(0, 2))
                self.chips[info.key] = chip
            self.order = keys
        self.active = active
        for key, chip in self.chips.items():
            chip.active = key == active
            chip.drop = key == self._drop
        self._fit()

    def natural_width(self) -> int:
        """Pixels the strip needs to show every name whole."""
        return sum(chip.natural_width() + px(2) for chip in self.chips.values()) + px(NEW_WIDTH)

    def _fit(self) -> None:
        """Share the width: names shorten together once they do not all fit."""
        room = self.winfo_width() - px(NEW_WIDTH)
        limit = px(MAX_WIDTH)
        if self.chips and self.winfo_width() > 1 and self.natural_width() - px(NEW_WIDTH) > room:
            limit = max(room // len(self.chips) - px(2), px(MIN_WIDTH))
        for chip in self.chips.values():
            chip.limit = limit
            chip.apply_palette()

    def apply_palette(self) -> None:
        colors = theme.palette()
        self.configure(background=colors.bg0)
        self.row.configure(background=colors.bg0)
        self.new_btn.configure(background=colors.bg0, foreground=colors.faint)
        for chip in self.chips.values():
            chip.apply_palette()

    # -- finding a tab under the pointer -------------------------------------------------------

    def tab_at(self, x_root: int, y_root: int) -> str | None:
        """The tab under screen point (x_root, y_root), if any."""
        for key, chip in self.chips.items():
            try:
                x, y = chip.winfo_rootx(), chip.winfo_rooty()
                w, h = chip.winfo_width(), chip.winfo_height()
            except tk.TclError:
                continue
            if x <= x_root < x + w and y <= y_root < y + h:
                return key
        return None

    def _index_at(self, x_root: int) -> int:
        """Where a tab dragged to ``x_root`` goes: before the first tab whose middle is right of it."""
        for index, key in enumerate(self.order):
            chip = self.chips[key]
            if x_root < chip.winfo_rootx() + chip.winfo_width() // 2:
                return index
        return len(self.order)

    def show_drop(self, key: str | None) -> None:
        """Highlight ``key`` as the tab something is about to be dropped on (None: none)."""
        if key == self._drop:
            return
        self._drop = key
        for k, chip in self.chips.items():
            chip.drop = k == key
            chip.apply_palette()

    # -- clicking and dragging ---------------------------------------------------------------

    def press(self, key: str, event) -> str:
        self._drag = {"key": key, "x": event.x_root, "moving": False}
        if key != self.active:
            self.on_select(key)
        return "break"

    def motion(self, event) -> None:
        drag = self._drag
        if drag is None:
            return
        if not drag["moving"] and abs(event.x_root - drag["x"]) < px(DRAG_START_PX):
            return
        drag["moving"] = True
        self.configure(cursor="sb_h_double_arrow")

    def release(self, event) -> None:
        drag, self._drag = self._drag, None
        self.configure(cursor="")
        if drag is None or not drag["moving"] or drag["key"] not in self.order:
            return
        index = self._index_at(event.x_root)
        old = self.order.index(drag["key"])
        if index > old:
            index -= 1  # the tab itself leaves its old place
        if index != old:
            self.on_move(drag["key"], index)
