"""Small widgets the views share: icons, the view switch, the sidebar, a spinner and a toast.

Icons are glyphs of the Windows icon font (Segoe Fluent Icons / Segoe MDL2
Assets), drawn as text, so the app still ships no image files. Without that
font every icon falls back to a plain character. A glyph belongs in a widget
that uses the icon font: in any other font Windows searches every installed
font for it, which takes 0.2 to 0.4 s the first time. Lists, whose rows have
one font, show ``list_icon`` pictures instead.
"""

from __future__ import annotations

import base64
import tkinter as tk
from collections.abc import Callable, Sequence
from tkinter import ttk

from vba_addin_editor.ui import shapes, theme
from vba_addin_editor.ui.app_icon import PNG
from vba_addin_editor.ui.theme import px

SIDEBAR_WIDTH = 268  # every view's, so the switch stays put

# name -> (icon-font glyph, plain fallback)
_ICONS = {
    "code": ("", "{}"),
    "ribbon": ("", "▤"),
    "form": ("", "▭"),
    "search": ("", "⌕"),
    "history": ("", "↺"),
    "gear": ("", "⚙"),
    "plus": ("", "+"),
    "lock": ("", ""),
    "x": ("", "×"),
    "up": ("", "▲"),
    "down": ("", "▼"),
    "right": ("", "›"),
    "check": ("", "✓"),
    "alert": ("", "⚠"),
    "shield": ("", "◈"),
    "bolt": ("", "ϟ"),
    "image": ("", "▣"),
    "menu": ("", "≡"),
    "button": ("", "▭"),
    "folder": ("", "▸"),
    "app": ("", "≡"),
    "replace": ("", "⇄"),
}


_ICONS["xml"] = ("", "≣")  # a document page: the package's XML parts


def icon(name: str) -> str:
    glyph, fallback = _ICONS[name]
    return glyph if theme.icons_available() else fallback


def _outline(x0: float, y0: float, x1: float, y1: float) -> tuple[shapes.Segment, ...]:
    return (x0, y0, x1, y0), (x1, y0, x1, y1), (x1, y1, x0, y1), (x0, y1, x0, y0)


_LIST_ICONS: dict[str, tuple[shapes.Segment, ...]] = {
    "ribbon": (*_outline(0.14, 0.22, 0.86, 0.78), (0.14, 0.42, 0.86, 0.42)),  # a tab
    "form": (*_outline(0.14, 0.22, 0.86, 0.78), (0.32, 0.62, 0.68, 0.62)),  # a group
    "menu": ((0.2, 0.3, 0.8, 0.3), (0.2, 0.5, 0.8, 0.5), (0.2, 0.7, 0.8, 0.7)),
    "button": _outline(0.14, 0.32, 0.86, 0.68),
    "check": (*_outline(0.2, 0.2, 0.8, 0.8), (0.34, 0.5, 0.46, 0.63), (0.46, 0.63, 0.67, 0.37)),
    "image": (*_outline(0.16, 0.2, 0.84, 0.8), (0.2, 0.74, 0.44, 0.48), (0.44, 0.48, 0.7, 0.76)),
    "bolt": ((0.6, 0.12, 0.3, 0.54), (0.3, 0.54, 0.68, 0.46), (0.68, 0.46, 0.4, 0.88)),
    "dot": ((0.5, 0.5, 0.5, 0.5),),
    "expand": ((0.25, 0.36, 0.5, 0.11), (0.5, 0.11, 0.75, 0.36), (0.25, 0.64, 0.5, 0.89), (0.5, 0.89, 0.75, 0.64)),
    "collapse": ((0.25, 0.11, 0.5, 0.36), (0.5, 0.36, 0.75, 0.11), (0.25, 0.89, 0.5, 0.64), (0.5, 0.64, 0.75, 0.89)),
}


def list_icon(widget: tk.Misc, name: str, tone: str = "faint", *, gap: float = 6) -> str:
    """The Tcl image for a row's icon, in the palette colour ``tone``; repainted with the palette."""
    image = f"vbaae.list.{name}.{tone}.{gap:g}"
    if image not in _made(widget):
        size = px(16)
        stroke = px(10) / 8 if name != "dot" else px(10) / 3
        segments = _LIST_ICONS.get(name, _LIST_ICONS["button"])
        shapes.put(widget, image, shapes.glyph(size, segments, getattr(theme.palette(), tone), stroke, gap=px(gap)))
        _made(widget).add(image)
    return image


def pill(
    canvas: tk.Canvas, x1: float, y1: float, x2: float, y2: float, fill: str, ground: str, border: str = "",
    *, radius: float = theme.RADIUS, size: tuple[int, int] | None = None, tags: tuple[str, ...] = (),
) -> int:
    """A rounded box on ``canvas`` (whose own shapes have hard corners).

    ``size`` is the picture's size in screen pixels when the coordinates are
    still to be scaled.
    """
    width, height = size or (round(x2 - x1), round(y2 - y1))
    name = f"vbaae.box.{width}x{height}.{radius}.{fill}{ground}{border}"
    if name not in _made(canvas):
        shapes.put(canvas, name, shapes.rounded_box(width, height, px(radius), fill, ground, border))
        _made(canvas).add(name)
    return canvas.create_image(x1, y1, anchor="nw", image=name, tags=tags)


def _made(widget: tk.Misc) -> set[str]:
    """The pictures this window has already made."""
    root = widget._root()  # type: ignore[attr-defined]
    if not hasattr(root, "_vbaae_made"):
        root._vbaae_made = set()
    return root._vbaae_made


def app_mark(widget: tk.Misc, size: int) -> str:
    """The program's icon, at the nearest size there is to ``size`` screen pixels."""
    size = min(PNG, key=lambda known: abs(known - size))
    name = f"vbaae.mark.{size}"
    if name not in _made(widget):
        shapes.put(widget, name, base64.b64decode(PNG[size]))
        _made(widget).add(name)
    return name


class Ground(tk.Frame):
    """A large panel in one of the palette's shades, for containers.

    Not a ttk frame: those draw their whole area off screen and copy it over
    even when children cover it, 3 to 5 ms for each one behind a view.
    """

    def __init__(self, master, shade: str = "bg2", **options) -> None:
        self.shade = shade
        super().__init__(master, background=getattr(theme.palette(), shade), **options)

    def apply_ground(self) -> None:
        self.configure(background=getattr(theme.palette(), self.shade))


def repaint_shared(root: tk.Misc) -> None:
    """After a palette change: every ``Ground``, and the list icons rows already show."""
    waiting = [root]
    while waiting:
        widget = waiting.pop()
        if isinstance(widget, Ground):
            widget.apply_ground()
        waiting.extend(widget.winfo_children())
    for image in [name for name in _made(root) if name.startswith("vbaae.list.")]:
        _made(root).discard(image)
        name, tone, gap = image.split(".", 4)[2:]
        list_icon(root, name, tone, gap=float(gap))


class ViewSwitch(tk.Canvas):
    """The four views by name, the current one on a pill. Each view's sidebar has one at its top."""

    def __init__(self, master, names: Sequence[tuple[str, str]], current: int, on_select: Callable[[int], object]) -> None:
        self.names = names  # (label, tooltip)
        self.current = current
        self.on_select = on_select
        self._hover: int | None = None
        self._edges: list[tuple[int, int]] = []
        self._pad = px(10)
        height = px(28)
        super().__init__(master, height=height, width=px(100), highlightthickness=0, cursor="hand2")
        self._tip = Tooltip(self, "")
        self.bind("<Motion>", lambda e: self._point(self.index_at(e.x)))
        self.bind("<Leave>", lambda _e: self._point(None), add=True)
        self.bind("<Button-1>", self._click, add=True)
        self.apply_palette()

    def index_at(self, x: int) -> int | None:
        return next((i for i, (left, right) in enumerate(self._edges) if left <= x < right), None)

    def press(self, index: int) -> None:
        self.on_select(index)

    def _click(self, event) -> None:
        index = self.index_at(event.x)
        if index is not None:
            self.press(index)

    def _point(self, index: int | None) -> None:
        if index == self._hover:
            return
        self._hover = index
        self._tip.text = self.names[index][1] if index is not None else ""
        for i in range(len(self.names)):
            self.itemconfigure(f"t{i}", fill=self._ink(i))

    def _ink(self, index: int) -> str:
        colors = theme.palette()
        return colors.text if index in (self.current, self._hover) else colors.muted

    def apply_palette(self) -> None:
        colors = theme.palette()
        self.configure(background=colors.bg1)
        self.delete("all")
        self._edges.clear()
        height, x = px(28), 0
        for index, (label, _tip) in enumerate(self.names):
            font = theme.BOLD_FONT if index == self.current else "TkDefaultFont"
            width = int(self.tk.call("font", "measure", font, label)) + 2 * self._pad
            if index == self.current:
                pill = shapes.put(
                    self, f"vbaae.pill.{width}x{height}",
                    shapes.rounded_box(width, height, px(theme.RADIUS), colors.bg4, colors.bg1),
                )
                self.create_image(x, 0, image=pill, anchor="nw")
            self.create_text(
                x + width // 2, height // 2, text=label, font=font, fill=self._ink(index), tags=(f"t{index}",)
            )
            self._edges.append((x, x + width))
            x += width + px(1)
        self.configure(width=x)


class EmptyState(ttk.Frame):
    """A view's "nothing here yet": a title, one line of help and at most two actions.

    ``actions`` are (text, command, primary); the first primary one is the accent button.
    ``cover(widget)`` lays it over ``widget`` (the master or one of its descendants).
    """

    def __init__(self, master, title: str, note: str = "", actions=()) -> None:
        super().__init__(master, style="Editor.TFrame")
        inner = ttk.Frame(self, style="Editor.TFrame")
        inner.place(relx=0.5, rely=0.42, anchor="center")
        self.title = ttk.Label(inner, text=title, style="EditorHero.TLabel")
        self.title.pack(anchor="w")
        self.note = ttk.Label(inner, text=note, style="EditorMuted.TLabel", justify="left", wraplength=px(460))
        self.note.pack(anchor="w", pady=px(6, 18 if actions else 0))
        self.buttons: list[ttk.Button] = []
        if actions:
            row = ttk.Frame(inner, style="Editor.TFrame")
            row.pack(anchor="w")
            for text, command, primary in actions:
                button = ttk.Button(
                    row, text=text, style="EditorAccent.TButton" if primary else "EditorGhost.TButton", command=command
                )
                button.pack(side="left", padx=px(8 if self.buttons else 0, 0))
                self.buttons.append(button)

    def cover(self, widget: tk.Misc) -> None:
        if not self.winfo_manager():
            self.place(in_=widget, x=0, y=0, relwidth=1, relheight=1)
        self.lift()

    def hide(self) -> None:
        if self.winfo_manager():
            self.place_forget()

    @property
    def shown(self) -> bool:
        return bool(self.winfo_manager())


class CommandBox(tk.Canvas):
    """The top row's search box: looks like a field, opens the command palette when clicked.

    ``set_compact`` leaves only the icon, for a narrow window.
    """

    def __init__(self, master, text: str, shortcut: str, command: Callable[[], object]) -> None:
        super().__init__(master, height=px(30), highlightthickness=0, cursor="hand2")
        self.command = command
        self.enabled = True  # False while a save runs
        self.text, self.shortcut = text, shortcut
        self.compact = False
        self._hover = False
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<Button-1>", lambda _e: self.command() if self.enabled else None)
        self.apply_palette()

    def set_compact(self, compact: bool) -> None:
        if compact != self.compact:
            self.compact = compact
            self.apply_palette()

    def _set_hover(self, hover: bool) -> None:
        self._hover = hover
        self.apply_palette()

    def apply_palette(self) -> None:
        colors = theme.palette()
        measure = lambda font, text: int(self.tk.call("font", "measure", font, text))
        key = measure(theme.SMALL_FONT, self.shortcut)
        width = px(34) if self.compact else px(34 + 28 + 10) + measure("TkDefaultFont", self.text) + key
        height, middle = px(30), px(15)
        self.delete("all")
        self.configure(background=colors.bg0, width=width)
        box = shapes.rounded_box(
            width, height, px(theme.RADIUS), colors.bg4 if self._hover else colors.bg3, colors.bg0,
            colors.border_strong if self._hover or colors.name == "light" else colors.bg3,
        )
        self.create_image(0, 0, anchor="nw", image=shapes.put(self, f"vbaae.command.{int(self.compact)}", box))
        ink = colors.muted if self._hover else colors.faint
        self.create_text(px(17), middle, text=icon("search"), font=theme.ICON_SMALL_FONT, fill=ink)
        if not self.compact:
            self.create_text(px(32), middle, anchor="w", text=self.text, font="TkDefaultFont", fill=ink)
            self.create_text(width - px(10), middle, anchor="e", text=self.shortcut, font=theme.SMALL_FONT, fill=ink)


class Tooltip:
    """A one-line hint shown beside a widget while the pointer rests on it."""

    DELAY_MS = 450

    def __init__(self, widget: tk.Misc, text: str) -> None:
        self.widget = widget
        self.text = text
        self._after = None
        self._window: tk.Toplevel | None = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<Button-1>", self._hide, add="+")

    def _schedule(self, _event=None) -> None:
        self._cancel()
        self._after = self.widget.after(self.DELAY_MS, self._show)

    def _cancel(self) -> None:
        if self._after is not None:
            try:
                self.widget.after_cancel(self._after)
            except tk.TclError:
                pass
            self._after = None

    def _show(self) -> None:
        self._after = None
        if self._window is not None or not self.text or not self.widget.winfo_exists():
            return
        colors = theme.palette()
        window = self._window = tk.Toplevel(self.widget)
        window.overrideredirect(True)
        window.configure(background=colors.border_strong)
        tk.Label(
            window,
            text=self.text,
            background=colors.bg4,
            foreground=colors.text,
            font=theme.SMALL_FONT,
            padx=px(8),
            pady=px(3),
        ).pack(padx=px(1), pady=px(1))
        window.update_idletasks()
        width = window.winfo_reqwidth()
        x = self.widget.winfo_rootx() + self.widget.winfo_width() + px(6)
        y = self.widget.winfo_rooty() + max((self.widget.winfo_height() - px(24)) // 2, 0)
        right = self.widget.winfo_toplevel().winfo_rootx() + self.widget.winfo_toplevel().winfo_width()
        if x + width > right:
            # No room beside it (the header's right end): below it, right-aligned.
            x = self.widget.winfo_rootx() + self.widget.winfo_width() - width
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + px(4)
        window.geometry(f"+{max(x, 0)}+{y}")

    def _hide(self, _event=None) -> None:
        self._cancel()
        if self._window is not None:
            try:
                self._window.destroy()
            except tk.TclError:
                pass
            self._window = None


class Spinner(tk.Canvas):
    """A small turning arc, for "something is running" without a progress figure."""

    def __init__(self, master, size: int = 14, background: str | None = None, color: str | None = None) -> None:
        colors = theme.palette()
        self._bg = background or colors.bg0
        self._color = color or colors.warn
        size = px(size)
        super().__init__(master, width=size, height=size, background=self._bg, highlightthickness=0)
        self._size = size
        self._angle = 0
        self._after = None
        pad, line = px(2), px(2)
        self.create_oval(pad, pad, size - pad, size - pad, outline=colors.bg4, width=line)
        self._arc = self.create_arc(
            pad, pad, size - pad, size - pad, start=0, extent=100, style="arc", outline=self._color, width=line
        )
        self.bind("<Map>", lambda _e: self._start(), add=True)
        self.bind("<Unmap>", lambda _e: self._stop(), add=True)
        self.bind("<Destroy>", lambda _e: self._stop(), add=True)

    def _start(self) -> None:
        if self._after is None:
            self._tick()

    def _stop(self) -> None:
        if self._after is not None:
            try:
                self.after_cancel(self._after)
            except tk.TclError:
                pass
            self._after = None

    def _tick(self) -> None:
        self._angle = (self._angle - 30) % 360
        try:
            self.itemconfigure(self._arc, start=self._angle)
            self._after = self.after(80, self._tick)
        except tk.TclError:
            self._after = None


class Toast:
    """A short confirmation in the bottom-right corner that goes away by itself."""

    SHOW_MS = 4200

    def __init__(self, root: tk.Misc) -> None:
        self.root = root
        self._after = None
        self.frame = tk.Frame(root, background=theme.palette().border_strong)
        inner = self.inner = ttk.Frame(self.frame, style="Toast.TFrame", padding=px(12, 10, 16, 12))
        inner.pack(padx=px(1), pady=px(1))
        self.icon = ttk.Label(inner, text=icon("check"), style="ToastIcon.TLabel")
        self.icon.grid(row=0, column=0, rowspan=2, sticky="n", padx=px(0, 10), pady=px(1, 0))
        self.title = ttk.Label(inner, text="", style="Toast.TLabel")
        self.title.grid(row=0, column=1, sticky="w")
        self.sub = ttk.Label(inner, text="", style="ToastSub.TLabel", wraplength=px(300), justify="left")
        self.sub.grid(row=1, column=1, sticky="w", pady=px(2, 0))
        self.frame.bind("<Button-1>", lambda _e: self.hide())
        for widget in (inner, self.title, self.sub, self.icon):
            widget.bind("<Button-1>", lambda _e: self.hide())

    def show(self, title: str, sub: str = "") -> None:
        self.title.config(text=title)
        self.sub.config(text=sub)
        if sub:
            self.sub.grid()
        else:
            self.sub.grid_remove()
        self.frame.configure(background=theme.palette().border_strong)
        self.frame.place(relx=1.0, rely=1.0, anchor="se", x=-px(18), y=-px(40))
        self.frame.lift()
        if self._after is not None:
            self.root.after_cancel(self._after)
        self._after = self.root.after(self.SHOW_MS, self.hide)

    def hide(self) -> None:
        if self._after is not None:
            try:
                self.root.after_cancel(self._after)
            except tk.TclError:
                pass
            self._after = None
        self.frame.place_forget()

    @property
    def visible(self) -> bool:
        return bool(self.frame.winfo_manager())


def rows_above(tree: ttk.Treeview, iid: str) -> list[str]:
    """The rows ``iid`` is inside of, nearest first."""
    found = []
    parent = tree.parent(iid)
    while parent:
        found.append(parent)
        parent = tree.parent(parent)
    return found


def row_shows(tree: ttk.Treeview, iid: str) -> bool:
    """Whether no closed row hides ``iid``. ``Treeview.see`` would open those."""
    return all(tree.item(parent, "open") for parent in rows_above(tree, iid))


class Folding:
    """Which rows of a tree the user closed, kept while the tree is filled again.

    A filter shows its matches with every row open: ``paused`` says one is on,
    and rows closed meanwhile are not remembered.
    """

    def __init__(self, tree: ttk.Treeview) -> None:
        self.tree = tree
        self.closed: set[str] = set()
        self.key: Callable[[str], str | None] = lambda iid: iid  # what a row is remembered by
        self.paused: Callable[[], bool] = lambda: False
        tree.bind("<<TreeviewOpen>>", lambda _e: self._note(tree.focus(), True))
        tree.bind("<<TreeviewClose>>", lambda _e: self._note(tree.focus(), False))

    def _note(self, iid: str, opened: bool) -> None:
        key = self.key(iid) if iid else None
        if key is None or self.paused():
            return
        if opened:
            self.closed.discard(key)
        else:
            self.closed.add(key)

    def is_open(self, key: str) -> bool:
        """Whether the row remembered by ``key`` is to be shown open."""
        return self.paused() or key not in self.closed

    def set_all(self, opened: bool) -> None:
        """Open or close every row that has rows under it."""
        waiting = list(self.tree.get_children())
        while waiting:
            iid = waiting.pop()
            children = self.tree.get_children(iid)
            if children:
                self.tree.item(iid, open=opened)
                self._note(iid, opened)
                waiting.extend(children)
        selected = self.tree.selection()
        if opened and selected:
            see_row(self.tree, selected[0])

    def reveal(self, iid: str) -> None:
        """Open what hides ``iid``, for good: the user is being taken there."""
        for parent in rows_above(self.tree, iid):
            self.tree.item(parent, open=True)
            key = self.key(parent)
            if key is not None:
                self.closed.discard(key)


class Sidebar(ttk.Frame):
    """A view's left column: the view switch, a filter (or a caption) with a + button, a tree, a footer."""

    def __init__(
        self,
        master,
        title: str,
        *,
        switch: Callable[[tk.Misc], ViewSwitch] | None = None,
        add: Callable[[], object] | None = None,
        add_tip: str = "",
        filter_var: tk.StringVar | None = None,
        footer: bool = False,
    ) -> None:
        super().__init__(master, width=px(SIDEBAR_WIDTH))
        self.pack_propagate(False)
        self.switch: ViewSwitch | None = None
        if switch is not None:
            self.switch = switch(self)
            self.switch.pack(side="top", anchor="w", padx=px(10), pady=px(8, 4))
        self.head = ttk.Frame(self, padding=px(10, 4, 6, 6))
        self.head.pack(fill="x", side="top")
        if add is not None:
            plus = ttk.Button(self.head, text=icon("plus"), style="Icon.TButton", command=add, takefocus=False)
            plus.pack(side="right", padx=px(4, 0))
            Tooltip(plus, add_tip)
        if switch is not None:
            for name, tip, opened in (("collapse", "Collapse all", False), ("expand", "Expand all", True)):
                button = ttk.Button(
                    self.head, image=list_icon(self, name, "muted", gap=0), style="Icon.TButton", takefocus=False,
                    command=lambda o=opened: self.folding.set_all(o),
                )
                button.pack(side="right", padx=px(4 if opened else 0, 0))
                Tooltip(button, tip)
        self.filter_entry: ttk.Entry | None = None
        self.hint_labels: list[tk.Label] = []
        if filter_var is not None:
            self._build_filter(filter_var, title)
        else:
            ttk.Label(self.head, text=title, style="Caption.TLabel").pack(side="left", padx=px(8, 0), pady=px(3))
        # Before the tree in packing order, so a short window shrinks the tree, not the footer.
        self.foot: ttk.Frame | None = None
        if footer:
            self.foot = ttk.Frame(self, padding=px(18, 6))
            self.foot.pack(fill="x", side="bottom")
        self.body = ttk.Frame(self, padding=px(10, 0, 0, 6))
        self.body.pack(fill="both", expand=True, side="top")
        self.tree = ttk.Treeview(self.body, show="tree", columns=("badge",), selectmode="browse")
        self.folding = Folding(self.tree)
        if filter_var is not None:
            self.folding.paused = lambda: bool(filter_var.get().strip())
        self.tree.column("#0", width=px(200), stretch=True)
        self.tree.column("badge", width=px(30), stretch=False, anchor="center")
        gap = ttk.Frame(self.body, width=px(10))  # where the scroll bar goes, so rows keep their width
        gap.pack(side="right", fill="y")
        # Made after the gap: Tk stacks later widgets on top, and the gap would hide it.
        scrollbar = ttk.Scrollbar(self.body, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=theme.autohide(scrollbar, manager="place", in_=gap, relwidth=1, relheight=1))
        self.tree.pack(side="left", fill="both", expand=True)

    def _build_filter(self, filter_var: tk.StringVar, title: str) -> None:
        entry = self.filter_entry = ttk.Entry(self.head, textvariable=filter_var)
        entry.pack(side="left", fill="x", expand=True)
        hint = tk.Label(entry, text=icon("search"), font=theme.ICON_SMALL_FONT, cursor="xterm")
        hint_text = tk.Label(entry, text=title, font="TkDefaultFont", cursor="xterm")
        self.hint_labels = [hint, hint_text]

        def update_hint(*_args) -> None:
            if filter_var.get() or entry.focus_get() is entry:
                hint.place_forget()
                hint_text.place_forget()
            else:
                hint.place(x=px(9), rely=0.5, anchor="w")
                hint_text.place(x=px(29), rely=0.5, anchor="w")

        for widget in (hint, hint_text):
            widget.bind("<Button-1>", lambda _e: entry.focus_set())
        entry.bind("<FocusIn>", update_hint, add=True)
        entry.bind("<FocusOut>", update_hint, add=True)
        entry.bind("<Escape>", lambda _e: filter_var.set(""))
        filter_var.trace_add("write", update_hint)
        update_hint()
        self.apply_palette()

    def apply_palette(self) -> None:
        """Recolour what styles do not reach."""
        colors = theme.palette()
        for label in self.hint_labels:
            label.configure(background=colors.bg3, foreground=colors.faint, borderwidth=0, padx=0, pady=0)
        if self.switch is not None:
            self.switch.apply_palette()


def see_row(tree: ttk.Treeview, iid: str) -> None:
    """Scroll ``iid`` into view once the tree has laid out its rows.

    Before that, a tree just filled thinks it shows nothing and scrolls the
    row to its top, past the heading above it. A row inside a closed one stays
    hidden (``Folding.reveal`` opens it first).
    """

    def see() -> None:
        try:
            if tree.exists(iid) and row_shows(tree, iid):
                tree.see(iid)
        except tk.TclError:
            pass  # closed meanwhile

    tree.after_idle(see)


def shorten(text: str, fits: Callable[[str], bool]) -> str:
    """``text``, its middle cut out until it ``fits``."""
    shown, keep = text, len(text)
    while keep > 4 and not fits(shown):
        keep -= 1
        shown = text[: keep // 2] + "…" + text[-(keep - keep // 2) :]
    return shown


class RecentRow(tk.Canvas):
    """One recently opened file on the start screen: name, folder and age, on a pill when pointed at."""

    HEIGHT = 36

    def __init__(
        self, master, stem: str, extension: str, folder: str, when: str, command: Callable[[], object], *, edge: int
    ) -> None:
        super().__init__(master, height=px(self.HEIGHT), highlightthickness=0, cursor="hand2")
        self.content = (stem, extension, folder, when)
        self.edge = px(edge)
        self._hover = False
        self.bind("<Enter>", lambda _e: self._draw(True))
        self.bind("<Leave>", lambda _e: self._draw(False))
        self.bind("<Configure>", lambda _e: self._draw(self._hover))
        self.bind("<Button-1>", lambda _e: command())

    def _draw(self, hover: bool) -> None:
        self._hover = hover
        colors = theme.palette()
        stem, extension, folder, when = self.content
        width, height, middle = self.winfo_width(), px(self.HEIGHT), px(self.HEIGHT) // 2
        self.delete("all")
        self.configure(background=colors.bg2)
        if width <= 1:
            return
        if hover:
            pill = shapes.rounded_box(width, height, px(theme.RADIUS), colors.current_line, colors.bg2, colors.border)
            self.create_image(0, 0, anchor="nw", image=shapes.put(self, "vbaae.recent", pill))
        measure = lambda text: int(self.tk.call("font", "measure", "TkDefaultFont", text))
        room = px(196) - measure(extension)
        shown = shorten(stem, lambda text: measure(text) <= room)
        self.create_text(self.edge, middle, anchor="w", text=shown, fill=colors.text)
        self.create_text(
            self.edge + measure(shown), middle, anchor="w", text=extension, fill=colors.file_color(extension)
        )
        small = lambda text: int(self.tk.call("font", "measure", theme.SMALL_FONT, text))
        left = self.edge + px(212)
        folder = shorten(folder, lambda text: small(text) <= width - self.edge - small(when) - px(20) - left)
        self.create_text(left, middle, anchor="w", text=folder, font=theme.SMALL_FONT, fill=colors.faint)
        self.create_text(width - self.edge, middle, anchor="e", text=when, font=theme.SMALL_FONT, fill=colors.faint)
