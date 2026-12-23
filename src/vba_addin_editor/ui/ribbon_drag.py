"""Moving ribbon controls by dragging them: in the drawing, its drop-downs and the list.

A drag starts on a control of the drawing, a row of a drop-down, or a row of
the list that is pulled out of it. A line (or a box around a menu) shows where
the control would land. Resting on a menu, a submenu or a tab opens it, so
anything can go anywhere it may be; near the edge the drawing scrolls.

The press is noted by the widget (``arm``); the rest comes from bindings on the
window, because the widget the drag began on can go away while it lasts.
"""

from __future__ import annotations

import time
import tkinter as tk
from dataclasses import dataclass
from typing import Any

from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.menu_dropdown import DropPanel, menu_of
from vba_addin_editor.ui.ribbon_preview import Spot
from vba_addin_editor.ui.theme import px

THRESHOLD = 6  # px the pointer moves before a click becomes a drag
REST_MS = 450  # resting this long on a menu or tab opens it
TICK_MS = 60
EDGE = 28  # px from the drawing's side where it scrolls
STEP = 16  # px it scrolls each tick


@dataclass(frozen=True)
class Landing:
    """Where the control would go: ``where`` as in ``RibbonDesigner.move_to``."""

    target: rs.RibbonElement
    where: str  # "before" | "after" | "into" | "first"


class RibbonDrag:
    def __init__(self, designer: Any) -> None:
        self.designer = designer
        self.source: rs.RibbonElement | None = None
        self.moving = False
        self.landing: Landing | None = None
        self._from = (0, 0)
        self._at = (0, 0)
        self._rest: tuple[str, float] | None = None  # what the pointer rests on, since when
        self._after: str | None = None
        self._ghost = tk.Label(designer, bd=0, highlightthickness=1, padx=px(8), pady=px(3), compound="left")
        root = designer.app.root
        root.bind("<B1-Motion>", lambda e: self.motion(e.x_root, e.y_root), add="+")
        root.bind("<ButtonRelease-1>", lambda _e: self.release(), add="+")
        root.bind("<Motion>", self._on_free_motion, add="+")
        root.bind("<Escape>", lambda _e: self.cancel(), add="+")

    # -- the drag's life -------------------------------------------------------

    def arm(self, element: rs.RibbonElement, x_root: int, y_root: int) -> None:
        """The button went down on ``element``: moving from here on drags it."""
        self.cancel()
        self.source = element
        self._from = self._at = (x_root, y_root)

    def begin(self, element: rs.RibbonElement, x_root: int, y_root: int) -> bool:
        """Start dragging ``element`` now."""
        designer = self.designer
        key = designer.key_of(element)
        self.source = None
        designer.inspector.commit_pending()  # may rewrite the XML: find the control again
        element = next((e for e in designer.elements if designer.key_of(e) == key), None)  # type: ignore[assignment]
        if element is None or designer._editable_part() is None:
            return False
        if not rs.is_free(designer.elements, element):
            designer.app.status.config(text=f"{element.describe()} has a fixed place in the ribbon.")
            return False
        self.source = element
        self.moving = True
        dropdown = designer.dropdown
        for level, open_key in enumerate(list(dropdown.chain)):
            if open_key == key:  # its own list folds up: it cannot go in there
                dropdown.close() if level == 0 else dropdown.close_below(level - 1)
                break
        for panel in dropdown.panels:
            panel.quiet()
        colors = theme.palette()
        icon = designer.icon_for(element)
        self._ghost.configure(
            text=(" " if icon else "") + designer.shown_label(element), image=icon or "", font=theme.SMALL_FONT,
            background=colors.bg4, foreground=colors.text, highlightbackground=colors.accent,
        )
        designer.preview.canvas.configure(cursor="fleur")
        self.over(x_root, y_root)
        self._tick()
        return True

    def motion(self, x_root: int, y_root: int) -> None:
        if self.source is None:
            return
        if not self.moving:
            far = max(abs(x_root - self._from[0]), abs(y_root - self._from[1]))
            if far < px(THRESHOLD) or not self.begin(self.source, x_root, y_root):
                return
        self.over(x_root, y_root)

    def release(self) -> bool:
        """The button came up: put the control where the line shows. True when it moved."""
        source, landing, moving, at = self.source, self.landing, self.moving, self._at
        self._stop()
        if not moving or source is None:
            return False
        designer = self.designer
        if designer.app.tab_strip.tab_at(*at) is not None:  # another add-in: copy it there
            return bool(designer.app.drop_on_tab(*at, designer.export_keys([source])))
        if landing is None:
            designer._show_selection()  # the drawing may show another tab
            return False
        dropdown = designer.dropdown
        in_panel = self._panel_at(*at) is not None
        menu = landing.target if landing.where == "into" and not in_panel else None
        owner = None
        if menu is not None and rs.local_name(menu.name) == "menu":
            parent = designer.parent_of(menu)
            owner = parent if parent is not None and rs.local_name(parent.name) == "splitButton" else menu
        owner_key = designer.key_of(owner) if owner is not None and owner.attr("id") else None
        if not in_panel:
            dropdown.close()
        moved = designer.move_to(source, landing.target, landing.where)
        if moved and owner_key is not None:
            dropdown.set_root(owner_key)  # show it where it went
            dropdown.sync()
        return bool(moved)

    def cancel(self) -> None:
        was = self.moving
        self._stop()
        if was:
            self.designer._show_selection()

    def _stop(self) -> None:
        moving, self.moving = self.moving, False
        self.source = self.landing = self._rest = None
        if self._after is not None:
            self.designer.after_cancel(self._after)
            self._after = None
        if moving:
            self._ghost.place_forget()
            self.designer.app.tab_strip.show_drop(None)
            self.designer.preview.canvas.configure(cursor="hand2")
            self.designer.shown_tab = None
            self._mark(None, None)

    def _on_free_motion(self, event) -> None:
        if self.moving and not event.state & 0x100:  # the release went to another window
            self.cancel()

    # -- while it lasts ----------------------------------------------------------

    def _tick(self) -> None:
        """Scrolling and opening go on while the pointer is still."""
        self._after = None
        if not self.moving:
            return
        self._scroll()
        self.over(*self._at)
        self._after = self.designer.after(TICK_MS, self._tick)

    def _scroll(self) -> None:
        canvas = self.designer.preview.canvas
        x, y = self._at[0] - canvas.winfo_rootx(), self._at[1] - canvas.winfo_rooty()
        if self._panel_at(*self._at) is not None or not 0 <= y < canvas.winfo_height():
            return
        if 0 <= x < px(EDGE):
            self.designer.preview.scroll_by(-px(STEP))
        elif canvas.winfo_width() - px(EDGE) < x <= canvas.winfo_width():
            self.designer.preview.scroll_by(px(STEP))

    def over(self, x_root: int, y_root: int) -> Landing | None:
        """The pointer is at (x_root, y_root): find and show where the control would land."""
        self._at = (x_root, y_root)
        designer, source = self.designer, self.source
        if source is None or not self.moving:
            return None
        ghost = self._ghost
        ghost.place(x=x_root - designer.winfo_rootx() + px(14), y=y_root - designer.winfo_rooty() + px(12))
        ghost.lift()
        self.landing = None
        if designer.app.drag_over_tabs(x_root, y_root):
            self._mark(None, None)
            return None
        panel = self._panel_at(x_root, y_root)
        if panel is not None:
            self._over_panel(panel, x_root, y_root)
        elif self._inside(designer.tree, x_root, y_root):
            self._over_tree(x_root, y_root)
        elif self._inside(designer.preview.canvas, x_root, y_root):
            self._over_drawing(x_root, y_root)
        else:
            self._rest = None
            self._mark(None, None)
        return self.landing

    @staticmethod
    def _inside(widget: tk.Misc, x_root: int, y_root: int) -> bool:
        x, y = x_root - widget.winfo_rootx(), y_root - widget.winfo_rooty()
        return 0 <= x < widget.winfo_width() and 0 <= y < widget.winfo_height()

    def _panel_at(self, x_root: int, y_root: int) -> DropPanel | None:
        designer = self.designer
        x, y = x_root - designer.winfo_rootx(), y_root - designer.winfo_rooty()
        for panel in reversed(designer.dropdown.panels[: len(designer.dropdown.chain)]):
            if panel.x <= x < panel.x + panel.width and panel.y <= y < panel.y + panel.height:
                return panel
        return None

    def _rested(self, what: str) -> bool:
        """Whether the pointer has been on ``what`` long enough to open it (once)."""
        now = time.monotonic()
        if self._rest is None or self._rest[0] != what:
            self._rest = (what, now)
            return False
        if now - self._rest[1] < REST_MS / 1000:
            return False
        self._rest = (what, float("inf"))
        return True

    def _mark(self, surface: object, spot: Spot | None) -> None:
        """Show the landing on one surface and clear it on the others."""
        designer = self.designer
        designer.preview.show_spot(spot if surface is designer.preview else None)
        for panel in designer.dropdown.panels:
            panel.show_spot(spot if surface is panel else None)
        if surface is not designer.tree:
            designer._show_drop(None)

    def _choose(self, target: rs.RibbonElement, fraction: float) -> Landing | None:
        """Before, after or into ``target``, by how far across it the pointer is."""
        designer, source = self.designer, self.source
        assert source is not None
        inner = menu_of(designer.elements, target) or target
        into = designer.may_drop(source, inner, "into")
        where = "before" if fraction < 0.5 else "after"
        if into and 0.28 <= fraction <= 0.72:
            return Landing(inner, "into")
        beside: rs.RibbonElement | None = target
        while beside is not None and not designer.can_hold(designer.parent_of(beside), source):
            beside = designer.parent_of(beside)  # a box's own controls may be all it holds
            if beside is not None and rs.local_name(beside.name) in ("group", "tab"):
                beside = None
        if beside is not None and designer.may_drop(source, beside, where):
            return Landing(beside, where)
        if beside is None and into:
            return Landing(inner, "into")
        return None

    def _over_panel(self, panel: DropPanel, x_root: int, y_root: int) -> None:
        designer, source = self.designer, self.source
        assert source is not None
        y = y_root - designer.winfo_rooty() - panel.y
        row = next((r for r in panel.items() if r.top <= y < r.bottom), None)
        if row is None or row.element is None:
            self._rest = None
            menu = panel.menu
            if menu is not None and designer.may_drop(source, menu, "into"):
                self.landing = Landing(menu, "into")
                self._mark(panel, panel.end_spot())
            else:
                self._mark(panel, None)
            return
        element = row.element
        if row.kind == "submenu" and element.index != source.index:
            if self._rested(f"row {element.index}"):
                designer.dropdown.open_submenu(panel.level, element)
        else:
            self._rest = None
        landing = self.landing = self._choose(element, (y - row.top) / max(row.bottom - row.top, 1))
        self._mark(panel, panel.row_spot(row, landing.where) if landing is not None else None)

    def _over_tree(self, x_root: int, y_root: int) -> None:
        designer, source = self.designer, self.source
        assert source is not None
        self._rest = None
        self._mark(designer.tree, None)
        tree = designer.tree
        y = y_root - tree.winfo_rooty()
        iid = tree.identify_row(y)
        box = tree.bbox(iid) if iid else ""
        found = designer.drop_target(source, iid, (y - box[1]) / max(box[3], 1)) if box else None
        designer._show_drop((iid, found[1]) if found is not None else None)
        if found is not None:
            self.landing = Landing(*found)

    def _over_drawing(self, x_root: int, y_root: int) -> None:
        designer, source = self.designer, self.source
        assert source is not None
        preview = designer.preview
        kind = rs.local_name(source.name)
        spot = None
        place = preview.place_at(x_root - preview.canvas.winfo_rootx(), y_root - preview.canvas.winfo_rooty())
        if place is None:
            self._rest = None
        elif place.kind == "tab":
            tab = designer.elements[place.index]
            if kind == "tab":
                self._rest = None
                where = "before" if place.across < 0.5 else "after"
                if designer.may_drop(source, tab, where):
                    self.landing, spot = Landing(tab, where), place.side(where)
            else:
                if self._rested(f"tab {tab.index}") and preview.shown_tab != tab.index:
                    designer.show_tab(tab)
                if kind == "group" and designer.may_drop(source, tab, "into"):
                    self.landing, spot = Landing(tab, "into"), place.around()
        elif kind == "group":
            self._rest = None
            group = designer.elements[place.group]
            where = "before" if place.group_across < 0.5 else "after"
            if designer.may_drop(source, group, where):
                self.landing, spot = Landing(group, where), place.group_side(where)
        elif kind != "tab":
            if place.kind == "group":
                self._rest = None
                group = designer.elements[place.group]
                if designer.may_drop(source, group, "into"):
                    self.landing, spot = Landing(group, "into"), place.group_end()
            else:
                target = designer.elements[place.index]
                if target.index != source.index and menu_of(designer.elements, target) is not None:
                    key = designer.key_of(target)
                    if self._rested(f"menu {key}") and designer.dropdown.root_key != key:
                        designer.dropdown.set_root(key)
                        designer.dropdown.sync()
                        self._ghost.lift()
                else:
                    self._rest = None
                landing = self.landing = self._choose(target, place.across)
                if landing is not None:
                    spot = place.around() if landing.where == "into" else place.side(landing.where)
        self._mark(preview, spot)
