"""A drawing of one ribbon tab, laid out roughly as Office does, for the ribbon designer.

It shows what the XML cannot: which controls are large, which stack three to a
column, where the separators fall and how wide each group gets. Icons are
Office's own (``icon_photos``); as in Office, a control without one shows none.
A neutral square stands for an icon that is not read yet or that a macro
supplies. A click picks a control, a double click opens its macro, dragging
moves it (``ribbon_drag``); the faint "+" at the end of a custom group's name
adds to that group.
"""

from __future__ import annotations

import tkinter as tk
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from tkinter import ttk

from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.widgets import pill

# Sizes in 96-DPI pixels: show() scales the finished drawing to the screen.
TAB_ROW = 28  # the strip of tab names
ROW = 22  # one of the three rows a group body holds
ROWS = 3
GROUP_LABEL = 20
PAD = 18  # the views' left edge (main_window.EDGE)
LARGE_ICON = 32
SMALL_ICON = 16
HEIGHT = TAB_ROW + 8 + ROW * ROWS + GROUP_LABEL + 8

_DROPDOWNS = {"menu", "splitButton", "gallery", "dynamicMenu"}
_INPUTS = {"editBox", "comboBox", "dropDown"}
_SIZED = {"button", "toggleButton", "menu", "splitButton", "gallery", "dynamicMenu"}
_INLINE = {"box", "buttonGroup"}
_SKIPPED = {"dialogBoxLauncher"}


@dataclass
class _Cell:
    element: rs.RibbonElement
    lines: list[str]
    width: int
    large: bool = False
    separator: bool = False
    photo: tk.PhotoImage | str | None = None  # "": Office shows no icon; None: not known (a square)


@dataclass
class _Group:
    element: rs.RibbonElement
    columns: list[list[_Cell]] = field(default_factory=list)
    width: int = 0


@dataclass(frozen=True)
class Spot:
    """What shows where a dragged control lands: a line, or a box around what takes it in."""

    x1: float
    y1: float
    x2: float
    y2: float
    box: bool = False


@dataclass(frozen=True)
class Place:
    """What of the drawing a point is on, in the layout's 96-DPI coordinates."""

    kind: str  # "tab" | "cell" | "group" (a group, but none of its controls)
    index: int  # of the tab, control or group
    across: float  # how far along the control (0 to 1): sideways, or down for one of a stack
    box: tuple[int, int, int, int]
    upright: bool  # the line beside it stands (tabs, large controls)
    group: int = -1
    group_across: float = 0.0
    group_box: tuple[int, int, int, int] = (0, 0, 0, 0)
    body_right: int = 0  # where the group's controls end

    def side(self, where: str) -> Spot:
        x1, y1, x2, y2 = self.box
        if self.upright:
            x = x1 - 1 if where == "before" else x2 + 1
            return Spot(x, y1 + 2, x, y2 - 2)
        y = y1 if where == "before" else y2
        return Spot(x1, y, x2, y)

    def around(self) -> Spot:
        return Spot(*self.box, box=True)

    def group_side(self, where: str) -> Spot:
        x1, y1, x2, y2 = self.group_box
        x = x1 - 4 if where == "before" else x2 + 4
        return Spot(x, y1, x, y2)

    def group_end(self) -> Spot:
        return Spot(self.body_right, self.group_box[1] + 4, self.body_right, self.group_box[3] - GROUP_LABEL)


def element_label(element: rs.RibbonElement) -> str:
    """What a control shows: its label, else its id."""
    raw = element.attr("label") or element.attr("id") or element.attr("idMso") or element.attr("idQ") or ""
    return rs.unescape(raw)


class RibbonPreview(ttk.Frame):
    """The strip above the inspector: tab names, then the groups of one tab."""

    def __init__(
        self,
        master,
        on_pick: Callable[[int], None],
        on_open: Callable[[int], None] | None = None,
        *,
        on_add: Callable[[int, int, int], None] | None = None,
        on_context: Callable[[int, int, int], None] | None = None,
        on_scroll: Callable[[], None] | None = None,
        on_press: Callable[[int, int, int], None] | None = None,
        dragging: Callable[[], bool] = lambda: False,
    ) -> None:
        super().__init__(master, style="Editor.TFrame")
        self.on_pick = on_pick
        self.on_open = on_open
        self.on_add = on_add  # (group index, x_root, y_root)
        self.on_context = on_context  # (element index, x_root, y_root)
        self.on_scroll = on_scroll
        self.on_press = on_press  # (element index, x_root, y_root): a drag may follow
        self.dragging = dragging  # the button came up at the end of a drag, not of a click
        self._pressed: int | None = None
        # Laid out in 96-DPI pixels (the constants above, _measure), then
        # scaled to the screen in one step at the end of show().
        self.canvas = tk.Canvas(self, height=theme.px(HEIGHT), highlightthickness=0, cursor="hand2")
        self.hsb = ttk.Scrollbar(
            self, orient="horizontal", command=self.canvas.xview, style="Editor.Horizontal.TScrollbar"
        )
        self.canvas.configure(xscrollcommand=theme.autohide(self.hsb, side="bottom", fill="x"))
        self.canvas.pack(side="top", fill="x")
        self.canvas.bind("<Button-1>", self._on_click)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        self.canvas.bind("<Double-Button-1>", self._on_double_click)
        self.canvas.bind("<Button-3>", self._on_right_click)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Configure>", lambda _e: self._center(), add=True)
        self._hits: list[tuple[int, int, int, int, int]] = []  # x1, y1, x2, y2, element index
        self._adds: list[tuple[int, int, int, int, int]] = []  # the "+" of each group: x1, y1, x2, y2, group index
        self._cells: dict[int, tuple[int, int, int, int]] = {}  # element index -> its box, canvas coordinates
        self._photos: list[tk.PhotoImage] = []
        self._places: list[Place] = []  # controls and tabs, for a drag
        self._group_places: list[Place] = []
        self._spot: Spot | None = None
        self.shown_tab: int | None = None
        self._focus_box: tuple[int, int] | None = None
        self._state: tuple | None = None
        self._image_for: Callable[[rs.RibbonElement, int], tk.PhotoImage | str | None] | None = None
        self.apply_palette()

    def apply_palette(self) -> None:
        self.canvas.configure(background=theme.palette().bg2)
        if self._state is not None:
            self.show(*self._state)

    # -- drawing ---------------------------------------------------------------

    def _measure(self, text: str, font: str = theme.SMALL_FONT) -> int:
        """Width of ``text`` in 96-DPI pixels, like every coordinate before show() scales them."""
        return round(int(self.tk.call("font", "measure", font, text)) / theme.scale())

    def show(
        self,
        elements: list[rs.RibbonElement],
        tab: rs.RibbonElement | None,
        selected: frozenset[int] = frozenset(),
        image_for: Callable[[rs.RibbonElement, int], tk.PhotoImage | str | None] | None = None,
        message: str = "",
    ) -> None:
        """Draw ``tab`` (one of ``elements``); ``selected`` = indices to outline.

        ``image_for(element, size)`` gives a control's icon ("": it shows none).
        """
        self._state = (elements, tab, selected, image_for, message)
        colors = theme.palette()
        canvas = self.canvas
        canvas.delete("all")
        self._hits.clear()
        self._adds.clear()
        self._cells.clear()
        self._photos.clear()
        self._places.clear()
        self._group_places.clear()
        self._spot = None
        self.shown_tab = tab.index if tab is not None else None
        self._image_for = image_for
        self._focus_box = None
        tabs = [e for e in elements if rs.local_name(e.name) == "tab"]
        x = PAD
        for item in tabs:
            label = element_label(item) or "tab"
            width = self._measure(label, theme.SMALL_BOLD_FONT)
            current = tab is not None and item.index == tab.index
            canvas.create_text(
                x, TAB_ROW // 2 + 1, anchor="w", text=label, font=theme.SMALL_BOLD_FONT,
                fill=colors.text if current else colors.faint,
            )
            if current:
                canvas.create_line(x, TAB_ROW - 2, x + width, TAB_ROW - 2, fill=colors.accent, width=theme.px(2))
            box = (x - 6, 0, x + width + 6, TAB_ROW)
            self._hits.append((*box, item.index))
            self._places.append(Place("tab", item.index, 0.0, box, True))
            x += width + 22
        canvas.create_line(0, TAB_ROW, 20000, TAB_ROW, fill=colors.border)
        total = x
        if tab is None:
            canvas.create_text(
                PAD, TAB_ROW + 8 + ROW * ROWS // 2, anchor="w", font=theme.SMALL_FONT, fill=colors.faint,
                text=message or "Select a tab, group or control to see it here.",
            )
        else:
            total = max(total, self._draw_tab(elements, tab, selected))
        scale = theme.scale()
        if scale != 1:
            canvas.scale("all", 0, 0, scale, scale)
        canvas.configure(scrollregion=(0, 0, theme.px(total + PAD), theme.px(HEIGHT)))
        self._center()

    def _draw_tab(self, elements, tab, selected) -> int:
        colors = theme.palette()
        canvas = self.canvas
        children: dict[int, list[rs.RibbonElement]] = {}
        for element in elements:
            children.setdefault(element.parent, []).append(element)
        top = TAB_ROW + 8
        bottom = top + ROW * ROWS
        groups = [self._layout_group(g, children) for g in children.get(tab.index, []) if rs.local_name(g.name) == "group"]
        if not groups:
            canvas.create_text(
                PAD, top + ROW * ROWS // 2, anchor="w", font=theme.SMALL_FONT, fill=colors.faint,
                text="This tab has no groups yet. Add one with + in the list on the left.",
            )
            return PAD
        ancestors = self._with_ancestors(elements, selected)
        x = PAD
        for group in groups:
            left = x
            cells: list[Place] = []
            if group.element.index in selected:
                self._box(left - 5, top - 4, left + group.width + 5, bottom + GROUP_LABEL, colors.accent_bg, colors.accent)
                self._focus_box = (left - 5, left + group.width + 5)
            for column in group.columns:
                width = max(cell.width for cell in column)
                y = top
                for cell in column:
                    height = ROW * ROWS if (cell.large or cell.separator) else ROW
                    if cell.element.index in ancestors and not cell.separator:
                        self._box(x - 2, y, x + width + 2, y + height, colors.accent_bg, colors.accent)
                        self._focus_box = (x - 2, x + width + 2)
                    self._draw_cell(cell, x, y, width, cell.element.index in ancestors)
                    self._hits.append((x - 2, y, x + width + 2, y + height, cell.element.index))
                    box = self._cells[cell.element.index] = (x - 2, y, x + width + 2, y + height)
                    cells.append(
                        Place("cell", cell.element.index, 0.0, box, cell.large or cell.separator, group.element.index)
                    )
                    y += height
                x += width + 6
            body_right = x - 3 if group.columns else left + 2
            x = max(x, left + group.width)
            whole = (left - 5, top - 4, x + 5, bottom + GROUP_LABEL)
            self._places += [replace(cell, group_box=whole, body_right=body_right) for cell in cells]
            self._group_places.append(
                Place("group", group.element.index, 0.0, whole, True, group.element.index, 0.0, whole, body_right)
            )
            label = element_label(group.element)
            addable = self.on_add is not None and _addable(group.element)
            canvas.create_text(
                (left + x - (14 if addable else 0)) // 2, bottom + GROUP_LABEL // 2 + 1, text=label,
                font=theme.SMALL_FONT, fill=colors.muted if group.element.index in selected else colors.faint,
            )
            if addable:
                canvas.create_text(
                    x, bottom + GROUP_LABEL // 2 + 1, anchor="e", text="+", font=theme.SMALL_BOLD_FONT,
                    fill=colors.accent if group.element.index in selected else colors.faint,
                )
                self._adds.append((x - 14, bottom, x + 4, bottom + GROUP_LABEL, group.element.index))
            self._hits.append((left - 4, bottom, x + 4, bottom + GROUP_LABEL, group.element.index))
            self._hits.append((left - 4, top - 4, x + 4, bottom, group.element.index))
            x += 8
            canvas.create_line(x, top - 2, x, bottom + GROUP_LABEL - 4, fill=colors.border)
            x += 10
        # Controls were added after their group's fallback box: put the specific ones first.
        self._hits.sort(key=lambda hit: (hit[2] - hit[0]) * (hit[3] - hit[1]))
        return x

    @staticmethod
    def _with_ancestors(elements: list[rs.RibbonElement], selected: frozenset[int]) -> set[int]:
        found: set[int] = set()
        for index in selected:
            current = index
            while 0 <= current < len(elements) and current not in found:
                found.add(current)
                current = elements[current].parent
        return found

    def _layout_group(self, group: rs.RibbonElement, children: dict[int, list[rs.RibbonElement]]) -> _Group:
        cells: list[_Cell] = []

        def collect(parent: rs.RibbonElement) -> None:
            for child in children.get(parent.index, []):
                name = rs.local_name(child.name)
                if name in _SKIPPED:
                    continue
                if name in _INLINE:
                    collect(child)
                    continue
                cells.append(self._cell(child, name, rs.local_name(parent.name) == "group"))

        collect(group)
        result = _Group(group)
        column: list[_Cell] = []
        for cell in cells:
            if cell.large or cell.separator:
                if column:
                    result.columns.append(column)
                    column = []
                result.columns.append([cell])
                continue
            column.append(cell)
            if len(column) == ROWS:
                result.columns.append(column)
                column = []
        if column:
            result.columns.append(column)
        body = sum(max(c.width for c in col) + 6 for col in result.columns)
        extra = 16 if self.on_add is not None and _addable(group) else 0
        result.width = max(body, self._measure(element_label(group)) + 12 + extra, 44)
        return result

    def _cell(self, element: rs.RibbonElement, name: str, in_group: bool) -> _Cell:
        if name == "separator":
            return _Cell(element, [], 5, separator=True)
        face = rs.face_of(self._state[0], element) if self._state else element
        label = element_label(face)
        arrow = " ▾" if name in _DROPDOWNS else ""
        large = in_group and name in _SIZED and element.attr("size") == "large"
        photo = self._image_for(element, LARGE_ICON if large else SMALL_ICON) if self._image_for else None
        if name in ("checkBox", "labelControl"):
            photo = None  # drawn as Office does: a box to tick, and nothing
        if photo and not rs.attr_is_true(face, "showLabel", True):
            label = ""  # the icon alone, as in Office
        if large:
            lines = self._wrap(label)
            lines[-1] += arrow
            width = max([LARGE_ICON] + [self._measure(line) for line in lines]) + 12
            return _Cell(element, lines, width, large=True, photo=photo)
        text = label + arrow
        width = SMALL_ICON + 8 + self._measure(text) + 6
        if photo == "":
            width -= SMALL_ICON + 4
        if name in _INPUTS:
            width += 58
        elif name == "labelControl":
            width -= SMALL_ICON + 4
        return _Cell(element, [text], width, photo=photo)

    def _wrap(self, label: str) -> list[str]:
        """Two lines, split at the space nearest the middle, as Office does; one word stays on one."""
        label = label.strip()
        if " " not in label:
            return [label]
        spaces = [i for i, ch in enumerate(label) if ch == " "]
        split = min(spaces, key=lambda i: abs(i - len(label) / 2))
        return [label[:split], label[split + 1 :]]

    def _draw_cell(self, cell: _Cell, x: int, y: int, width: int, active: bool) -> None:
        colors = theme.palette()
        canvas = self.canvas
        element = cell.element
        if cell.separator:
            canvas.create_line(x + 2, y + 2, x + 2, y + ROW * ROWS - 2, fill=colors.border)
            return
        name = rs.local_name(element.name)
        fill = colors.text if active else colors.muted
        photo = cell.photo
        if cell.large:
            center = x + width // 2
            self._icon(center - LARGE_ICON // 2, y + 3, LARGE_ICON, photo, name, active)
            for row, line in enumerate(cell.lines[:2]):
                canvas.create_text(center, y + LARGE_ICON + 13 + row * 13, text=line, font=theme.SMALL_FONT, fill=fill)
            return
        middle = y + ROW // 2
        text_x = x + 2
        if name != "labelControl" and photo != "":
            self._icon(x + 2, middle - SMALL_ICON // 2, SMALL_ICON, photo, name, active)
            text_x = x + SMALL_ICON + 8
        canvas.create_text(text_x, middle, anchor="w", text=cell.lines[0], font=theme.SMALL_FONT, fill=fill)
        if name in _INPUTS:
            right = x + width - 2
            self._box(right - 54, middle - 8, right, middle + 8, colors.bg3, colors.border_strong, 3)

    def _icon(self, x: int, y: int, size: int, photo: tk.PhotoImage | str | None, name: str, active: bool) -> None:
        colors = theme.palette()
        canvas = self.canvas
        if photo == "":
            return
        if photo is not None:
            self._photos.append(photo)  # type: ignore[arg-type]
            canvas.create_image(x, y, anchor="nw", image=photo)
            return
        ground = colors.accent_bg if active else colors.bg2
        if name == "checkBox":
            self._box(x + 1, y + 1, x + size - 1, y + size - 1, ground, colors.faint, 3, ground)
            return
        self._box(x, y, x + size, y + size, colors.bg4, colors.border_strong, 3 if size < LARGE_ICON else 6, ground)

    def _box(self, x1: int, y1: int, x2: int, y2: int, fill: str, border: str = "", radius: int = 5, ground: str = "") -> None:
        """A rounded box at 96-DPI coordinates; show() scales where it sits, so its picture is made to size."""
        size = (theme.px(x2 - x1), theme.px(y2 - y1))
        pill(self.canvas, x1, y1, x2, y2, fill, ground or theme.palette().bg2, border, radius=radius, size=size)

    def _center(self) -> None:
        """Scroll sideways just enough to bring the selected control into view."""
        if self._focus_box is None:
            return
        region = str(self.canvas.cget("scrollregion")).split()
        total = float(region[2]) if len(region) == 4 else 0.0
        view = self.canvas.winfo_width()
        if total <= view or view <= 1:
            return
        left, right = (theme.px(edge) for edge in self._focus_box)
        first = self.canvas.canvasx(0)
        if left < first + theme.px(PAD) or right > first + view - theme.px(PAD):
            self.canvas.xview_moveto(max(left - view / 3, 0) / total)

    def scroll_by(self, pixels: int) -> None:
        """Scroll sideways, as far as there is something to see."""
        total = float(str(self.canvas.cget("scrollregion")).split()[2])
        most = total - self.canvas.winfo_width()
        if most > 0:
            self.canvas.xview_moveto(min(max(self.canvas.canvasx(0) + pixels, 0), most) / total)

    def cell_box(self, index: int) -> tuple[int, int, int, int] | None:
        """Where control ``index`` is drawn, in widget coordinates (None: not drawn)."""
        box = self._cells.get(index)
        if box is None:
            return None
        shift = int(self.canvas.canvasx(0))
        x1, y1, x2, y2 = (theme.px(edge) for edge in box)
        return x1 - shift, y1, x2 - shift, y2

    # -- where a dragged control lands -------------------------------------------

    def place_at(self, x: int, y: int) -> Place | None:
        """The tab, control or group at widget coordinates (x, y)."""
        cx, cy = self._layout_point(x, y)

        def share(value: float, low: int, high: int) -> float:
            return min(max((value - low) / max(high - low, 1), 0.0), 1.0)

        if cy < TAB_ROW:
            tab = next((p for p in self._places if p.kind == "tab" and p.box[0] <= cx < p.box[2]), None)
            return replace(tab, across=share(cx, tab.box[0], tab.box[2])) if tab is not None else None
        # A group also owns the gap up to the next one, and the last one all that is left.
        group = next((g for g in self._group_places if cx < g.box[2] + 4), None)
        if group is None:
            group = self._group_places[-1] if self._group_places else None
        if group is None:
            return None
        along = share(cx, group.box[0], group.box[2])
        cells = [p for p in self._places if p.kind == "cell" and p.group == group.index]
        column = [p for p in cells if p.box[0] - 1 <= cx < p.box[2] + 1]
        if not column or cy >= TAB_ROW + 8 + ROW * ROWS:
            return replace(group, group_across=along)
        cell = next((p for p in column if cy < p.box[3]), column[-1])  # under a short stack: after its last
        x1, y1, x2, y2 = cell.box
        across = share(cx, x1, x2) if cell.upright else share(cy, y1, y2)
        return replace(cell, across=across, group_across=along)

    def show_spot(self, spot: Spot | None) -> None:
        """Draw (or clear) the mark of where the dragged control lands."""
        if spot == self._spot:
            return
        self._spot = spot
        canvas = self.canvas
        canvas.delete("spot")
        if spot is None:
            return
        points = [edge * theme.scale() for edge in (spot.x1, spot.y1, spot.x2, spot.y2)]
        color = theme.palette().accent
        if spot.box:
            canvas.create_rectangle(*points, outline=color, width=theme.px(2), tags="spot")
        else:
            canvas.create_line(*points, fill=color, width=theme.px(3), tags="spot")

    # -- picking ---------------------------------------------------------------

    def add_at(self, x: int, y: int) -> int | None:
        """The group whose "+" is at widget coordinates (x, y)."""
        cx, cy = self._layout_point(x, y)
        return next((i for x1, y1, x2, y2, i in self._adds if x1 <= cx < x2 and y1 <= cy < y2), None)

    def element_at(self, x: int, y: int) -> int | None:
        """Index of the element drawn at widget coordinates (x, y)."""
        cx, cy = self._layout_point(x, y)
        return next((i for x1, y1, x2, y2, i in self._hits if x1 <= cx < x2 and y1 <= cy < y2), None)

    def _layout_point(self, x: int, y: int) -> tuple[float, float]:
        """Widget coordinates as the 96-DPI layout's (where the hit boxes are)."""
        scale = theme.scale()
        return self.canvas.canvasx(x) / scale, self.canvas.canvasy(y) / scale

    def _on_click(self, event) -> None:
        self._pressed = None
        group = self.add_at(event.x, event.y)
        if group is not None and self.on_add is not None:
            self.on_add(group, event.x_root, event.y_root)
            return
        self._pressed = self.element_at(event.x, event.y)
        if self._pressed is not None and self.on_press is not None:
            self.on_press(self._pressed, event.x_root, event.y_root)

    def _on_release(self, _event) -> None:
        """A click counts when the button comes up: until then it may become a drag."""
        index, self._pressed = self._pressed, None
        if index is not None and not self.dragging():
            self.on_pick(index)

    def _on_double_click(self, event) -> None:
        self._pressed = None
        index = self.element_at(event.x, event.y)
        if index is not None and self.on_open is not None:
            self.on_open(index)

    def _on_right_click(self, event) -> str:
        index = self.element_at(event.x, event.y)
        if index is not None and self.on_context is not None:
            self.on_context(index, event.x_root, event.y_root)
        return "break"

    def _on_wheel(self, event) -> str:
        self.canvas.xview_scroll(-3 if event.delta > 0 else 3, "units")
        if self.on_scroll is not None:
            self.on_scroll()
        return "break"


def _addable(group: rs.RibbonElement) -> bool:
    """A custom group (built-in ones cannot take controls of ours)."""
    return group.complete and bool(group.attr("id"))
