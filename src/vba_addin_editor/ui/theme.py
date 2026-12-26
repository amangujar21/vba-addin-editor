"""Dark and light colour themes for the whole window (ttk "clam" + Tk option database).

The look is one frame and one sheet. The frame (top row, sidebar, status bar,
dialogs) is a single colour with no lines in it; the sheet (code, designers) is
the one raised surface. What you are on is a soft filled shape, never a box:
the same pill marks the open file, the view and the selected row.

Rounded shapes are small images made in memory (shapes.py). Colours live only
in the two palettes below; widgets ask for a named ttk style or read
``palette()`` instead of hardcoding a colour.
"""

from __future__ import annotations

import ctypes
import sys
import tkinter as tk
from dataclasses import dataclass
from tkinter import ttk
from typing import Any, overload

from vba_addin_editor.ui import shapes


@dataclass(frozen=True)
class Palette:
    name: str
    bg0: str  # the frame: top row and status bar
    bg1: str  # the frame: sidebars and dialogs (the same colour, on purpose)
    bg2: str  # the sheet: code and the designers
    bg3: str  # inputs, raised surfaces
    bg4: str  # hover
    border: str  # hairlines between areas
    border_strong: str  # outlines of inputs, pills and ghost buttons
    text: str
    muted: str
    faint: str
    gutter: str  # line numbers away from the cursor
    primary: str  # the one main button: ink on paper, paper on ink
    primary_hover: str
    on_primary: str
    accent: str  # marks: focus, ticks, drop targets, selection handles
    accent_hover: str
    accent_bg: str  # tinted fill behind accent text (toggles, chips)
    accent_text: str  # the accent as text or an icon on the palette's grounds
    on_accent: str
    select: str
    select_text: str
    tree_select: str
    current_line: str
    find_match: str
    warn: str  # also "edited"
    warn_bg: str
    ok: str  # also "new"
    info: str  # also "renamed"
    danger: str
    banner_bg: str
    banner_text: str
    banner_sub: str
    diff_add_bg: str
    diff_del_bg: str
    keyword: str
    string: str
    comment: str
    number: str
    xml_tag: str
    xml_attr: str
    file_colors: tuple[tuple[str, str], ...]  # extension -> the Office program's colour

    def file_color(self, extension: str) -> str:
        return next((color for ext, color in self.file_colors if ext == extension.lower()), self.muted)


# Two palettes of one system: neutral greys, one blue for marks, and a main button
# in the text colour. File types keep their Office colour, on the extension only.
DARK = Palette(
    name="dark",
    bg0="#151517",
    bg1="#151517",
    bg2="#1c1c1f",
    bg3="#26262a",
    bg4="#303035",
    border="#29292d",
    border_strong="#3a3a40",
    text="#ececee",
    muted="#a9a9b0",
    faint="#85858d",
    gutter="#515158",
    primary="#ececee",
    primary_hover="#ffffff",
    on_primary="#151517",
    accent="#5b8def",
    accent_hover="#74a0f5",
    accent_bg="#222c40",
    accent_text="#86aef7",
    on_accent="#ffffff",
    select="#2d4673",
    select_text="#ffffff",
    tree_select="#2a2a2f",
    current_line="#222226",
    find_match="#4c4020",
    warn="#e3b35c",
    warn_bg="#2f2817",
    ok="#6cc495",
    info="#86aef7",
    danger="#ee7d80",
    banner_bg="#231f15",
    banner_text="#ecdcb4",
    banner_sub="#a99a75",
    diff_add_bg="#16271e",
    diff_del_bg="#2d1a1d",
    keyword="#86aef7",
    string="#a8cf95",
    comment="#777780",
    number="#dfb572",
    xml_tag="#86aef7",
    xml_attr="#86c9c0",
    file_colors=(
        (".xlam", "#6cc495"), (".xlsm", "#a3c76d"), (".ppam", "#e99a70"), (".pptm", "#e58c8c"),
        (".dotm", "#7fb0ef"), (".docm", "#a5a8f0"),
    ),
)

LIGHT = Palette(
    name="light",
    bg0="#f3f3f2",
    bg1="#f3f3f2",
    bg2="#ffffff",
    bg3="#ffffff",
    bg4="#e8e8e6",
    border="#e4e4e2",
    border_strong="#d3d3d0",
    text="#1a1a1c",
    muted="#55555a",
    faint="#6f6f75",
    gutter="#b4b4b8",
    primary="#1d1d20",
    primary_hover="#38383d",
    on_primary="#ffffff",
    accent="#2f66d8",
    accent_hover="#4577e2",
    accent_bg="#e6edfb",
    accent_text="#2459c7",
    on_accent="#ffffff",
    select="#cbdbfa",
    select_text="#1a1a1c",
    tree_select="#e4e4e1",
    current_line="#f7f7f6",
    find_match="#fde9ab",
    warn="#8f5c00",
    warn_bg="#faf0dc",
    ok="#23764a",
    info="#2459c7",
    danger="#bd3239",
    banner_bg="#fbf3dc",
    banner_text="#4a3a0c",
    banner_sub="#7a693c",
    diff_add_bg="#e6f4ea",
    diff_del_bg="#fae9ea",
    keyword="#2459c7",
    string="#357336",
    comment="#737378",
    number="#96580a",
    xml_tag="#2459c7",
    xml_attr="#1d6f67",
    file_colors=(
        (".xlam", "#23764a"), (".xlsm", "#55701a"), (".ppam", "#a5481f"), (".pptm", "#a43a3a"),
        (".dotm", "#2458a6"), (".docm", "#4d4fa8"),
    ),
)

PALETTES = {"dark": DARK, "light": LIGHT}

UI_FAMILY = "Segoe UI"
UI_SIZE = 10
CODE_FAMILY = "Consolas"  # last resort; the first installed of CODE_FAMILIES wins
CODE_FAMILIES = ("Cascadia Code", "Cascadia Mono", "Consolas")
UI_FAMILIES = ("Segoe UI Variable Text", "Segoe UI")
ICON_FAMILIES = ("Segoe Fluent Icons", "Segoe MDL2 Assets")
CODE_SIZE = 11
CODE_FONT = "VbaaeCode"  # named font shared by every code editor (zoom changes it once)
BOLD_FONT = "VbaaeBold"
SMALL_FONT = "VbaaeSmall"
SMALL_BOLD_FONT = "VbaaeSmallBold"
HERO_FONT = "VbaaeHero"
TITLE_FONT = "VbaaeTitle"
ICON_FONT = "VbaaeIcon"
ICON_SMALL_FONT = "VbaaeIconSmall"
CODE_BOLD_FONT = "VbaaeCodeBold"

_active: Palette = DARK
_scale = 1.0  # screen pixels per pixel at 96 DPI (1.25 at 125 %)


def palette() -> Palette:
    """The palette the window was themed with."""
    return _active


# -- screen scale ---------------------------------------------------------------
#
# The process is DPI aware (enable_dpi_awareness), so Windows no longer
# stretches the window: Tk draws it at the screen's real resolution. Fonts are
# given in points and grow with the screen by themselves; every size given in
# pixels (padding, gaps, row heights, canvas drawings, window sizes) is written
# for 96 DPI and goes through px().


def scale() -> float:
    """Screen pixels per 96-DPI pixel, known once apply_theme has run."""
    return _scale


def _px(value: float) -> int:
    if not value:
        return 0
    scaled = int(abs(value) * _scale + 0.5) or 1  # a hairline stays visible
    return scaled if value > 0 else -scaled


@overload
def px(a: float, /) -> int: ...
@overload
def px(a: float, b: float, /) -> tuple[int, int]: ...
@overload
def px(a: float, b: float, c: float, /) -> tuple[int, int, int]: ...
@overload
def px(a: float, b: float, c: float, d: float, /) -> tuple[int, int, int, int]: ...
def px(*values: float) -> int | tuple[int, ...]:
    """Pixels at 96 DPI as pixels on this screen: one size, or a padding tuple."""
    if len(values) == 1:
        return _px(values[0])
    return tuple(_px(value) for value in values)


def window_size(width: float, height: float, fit: tk.Misc | None = None) -> tuple[int, int]:
    """A window size designed at 96 DPI, in this screen's pixels.

    With ``fit``, it is kept inside the screen that window is on, leaving room for
    the title bar and the taskbar (a small screen at 150 % is under 800 px high).
    """
    w, h = _px(width), _px(height)
    if fit is not None:
        _x, _y, area_width, area_height = work_area(fit)
        w = min(w, area_width - _px(24))
        h = min(h, area_height - _px(56))
    return w, h


def work_area(widget: tk.Misc) -> tuple[int, int, int, int]:
    """(x, y, width, height) of the screen ``widget``'s window is on, without the taskbar."""
    top = widget.winfo_toplevel()
    owner = top.master.winfo_toplevel() if top.master is not None else top  # a dialog opens over it
    if sys.platform == "win32":
        try:
            info = _MonitorInfo(cbSize=ctypes.sizeof(_MonitorInfo))
            user32 = ctypes.windll.user32
            user32.MonitorFromWindow.restype = ctypes.c_void_p
            monitor = user32.MonitorFromWindow(ctypes.c_void_p(owner.winfo_id()), _MONITOR_DEFAULTTONEAREST)
            if user32.GetMonitorInfoW(ctypes.c_void_p(monitor), ctypes.byref(info)):
                left, upper, right, lower = info.rcWork
                return left, upper, right - left, lower - upper
        except (AttributeError, OSError, tk.TclError):
            pass
    return 0, 0, widget.winfo_screenwidth(), widget.winfo_screenheight() - _px(48)


_MONITOR_DEFAULTTONEAREST = 2


class _MonitorInfo(ctypes.Structure):
    _fields_ = [
        ("cbSize", ctypes.c_uint32), ("rcMonitor", ctypes.c_long * 4), ("rcWork", ctypes.c_long * 4),
        ("dwFlags", ctypes.c_uint32),
    ]


def size(width: float, height: float, fit: tk.Misc | None = None) -> str:
    """``window_size`` as a ``geometry()`` string."""
    w, h = window_size(width, height, fit)
    return f"{w}x{h}"


def _measure_scale(root: tk.Misc) -> float:
    try:
        dpi = float(root.winfo_fpixels("1i"))
    except (tk.TclError, ValueError):
        return 1.0
    # Tk's own inch is a hair off the screen's (120.1 at 120 DPI): keep 1.25.
    return max(1.0, round(dpi / 96 * 20) / 20)


def measure_screen(root: tk.Misc) -> float:
    """Read the screen's scale for px() (apply_theme does it too); returns it.

    For sizing a window before it is themed: a withdrawn window forgets a
    ``geometry()`` given after Tk has run its idle tasks, which styling does.
    """
    global _scale
    _scale = _measure_scale(root)
    return _scale


def apply_theme(root: tk.Misc, name: str = "dark", code_size: int = CODE_SIZE) -> Palette:
    """Theme ``root`` and everything created under it afterwards."""
    global _active
    c = _active = PALETTES.get(name, DARK)
    measure_screen(root)
    _configure_fonts(root, code_size)
    _configure_option_database(root, c)
    _configure_styles(root, c)
    root.configure(background=c.bg0)  # type: ignore[call-arg]
    if not getattr(root, "_vbaae_themed", False):
        root._vbaae_themed = True  # type: ignore[attr-defined]
        # Dialogs get the matching title bar when they first appear.
        root.bind_class("Toplevel", "<Map>", _on_toplevel_map, add="+")
    return c


def menu_options(c: Palette) -> dict:
    """Colours for an existing tk.Menu (new menus take them from the option database)."""
    return {
        "background": c.bg3,
        "foreground": c.text,
        "activebackground": c.bg4,
        "activeforeground": c.text,
        "disabledforeground": c.faint,
        "selectcolor": c.text,
    }


def _named_font(root: tk.Misc, name: str, **options) -> None:
    # Plain Tcl, not tkinter.font.Font: a Font object deletes its Tcl font when
    # it is garbage collected, possibly on a worker thread.
    args: list = []
    for key, value in options.items():
        args += [f"-{key}", value]
    if name in root.tk.splitlist(root.tk.call("font", "names")):
        root.tk.call("font", "configure", name, *args)
    else:
        root.tk.call("font", "create", name, *args)


def _first_family(root: tk.Misc, choices: tuple[str, ...], fallback: str) -> str:
    try:
        installed = {f.casefold() for f in root.tk.splitlist(root.tk.call("font", "families"))}
    except tk.TclError:
        return fallback
    return next((f for f in choices if f.casefold() in installed), fallback)


_icons_available = False


def icons_available() -> bool:
    """Whether a Windows icon font was found (otherwise widgets show text fallbacks)."""
    return _icons_available


def _configure_fonts(root: tk.Misc, code_size: int) -> None:
    global _icons_available
    ui = _first_family(root, UI_FAMILIES, UI_FAMILY)
    code = _first_family(root, CODE_FAMILIES, CODE_FAMILY)
    icon = _first_family(root, ICON_FAMILIES, "")
    _icons_available = bool(icon)
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont", "TkCaptionFont"):
        _named_font(root, name, family=ui, size=UI_SIZE)
    semibold = ui + " Semibold" if ui == UI_FAMILY else ui
    weight = "normal" if ui == UI_FAMILY else "bold"
    _named_font(root, BOLD_FONT, family=semibold, size=UI_SIZE, weight=weight)
    _named_font(root, SMALL_FONT, family=ui, size=UI_SIZE - 1)
    _named_font(root, SMALL_BOLD_FONT, family=semibold, size=UI_SIZE - 1, weight=weight)
    _named_font(root, HERO_FONT, family=semibold, size=UI_SIZE + 9, weight=weight)
    _named_font(root, TITLE_FONT, family=semibold, size=UI_SIZE + 1, weight=weight)
    _named_font(root, ICON_FONT, family=icon or ui, size=UI_SIZE + 2)
    _named_font(root, ICON_SMALL_FONT, family=icon or ui, size=UI_SIZE - 1)
    _named_font(root, CODE_BOLD_FONT, family=code, size=UI_SIZE, weight="bold")
    _named_font(root, CODE_FONT, family=code, size=code_size)


def code_font(widget: tk.Misc) -> str:
    """Name of the shared code font, created with defaults if the window is unthemed."""
    if CODE_FONT not in widget.tk.splitlist(widget.tk.call("font", "names")):
        _named_font(widget, CODE_FONT, family=_first_family(widget, CODE_FAMILIES, CODE_FAMILY), size=CODE_SIZE)
    return CODE_FONT


def _configure_option_database(root: tk.Misc, c: Palette) -> None:
    """Classic Tk widgets (Text, Listbox, Menu, Canvas) read their colours from here."""
    options = {
        "*Menu.background": c.bg3,
        "*Menu.foreground": c.text,
        "*Menu.activeBackground": c.bg4,
        "*Menu.activeForeground": c.text,
        "*Menu.disabledForeground": c.faint,
        "*Menu.selectColor": c.text,
        "*Menu.relief": "flat",
        "*Menu.borderWidth": 0,
        "*Menu.activeBorderWidth": 0,
        "*Listbox.background": c.bg2,
        "*Listbox.foreground": c.text,
        "*Listbox.selectBackground": c.select,
        "*Listbox.selectForeground": c.select_text,
        "*Listbox.disabledForeground": c.faint,
        "*Listbox.highlightThickness": 0,
        "*Listbox.borderWidth": 0,
        "*Listbox.activeStyle": "none",
        "*Text.font": "TkDefaultFont",  # prose; code sets its own
        "*Text.background": c.bg2,
        "*Text.foreground": c.text,
        "*Text.insertBackground": c.text,
        "*Text.selectBackground": c.select,
        "*Text.selectForeground": c.select_text,
        "*Text.inactiveSelectBackground": c.select,
        "*Text.highlightThickness": 0,
        "*Text.borderWidth": 0,
        "*Text.relief": "flat",
        "*Text.padX": px(10),
        "*Text.padY": px(8),
        "*Toplevel.background": c.bg1,
        "*Canvas.background": c.bg2,
        "*Canvas.highlightThickness": 0,
        "*TCombobox*Listbox.background": c.bg3,
        "*TCombobox*Listbox.foreground": c.text,
        "*TCombobox*Listbox.selectBackground": c.bg4,
        "*TCombobox*Listbox.selectForeground": c.text,
    }
    for pattern, value in options.items():
        root.option_add(pattern, value)


def _flat(color: str) -> dict:
    """Border colours that make a clam element read as a flat block of ``color``."""
    return {"lightcolor": color, "darkcolor": color, "bordercolor": color}


RADIUS = 6  # of buttons, fields and selected rows


class _Shapes:
    """The theme's rounded ttk elements: made once per screen scale, repainted per palette."""

    def __init__(self, root: tk.Misc, style: ttk.Style) -> None:
        self.root = root
        self.style = style
        self.scale = f"{_scale:g}".replace(".", "_")
        self.known = set(style.element_names())
        self.radius = px(RADIUS)

    def _image(self, name: str, data: bytes) -> str:
        return shapes.put(self.root, f"vbaae{self.scale}.{name}", data)

    def _element(self, name: str, default: str, states: list[tuple], **options) -> str:
        element = f"V{self.scale}{name}"
        if element not in self.known:
            self.style.element_create(element, "image", default, *states, **options)  # type: ignore[arg-type]
        return element

    def box(self, name: str, ground: str, fills: dict[str, tuple[str, str]], *, radius: int | None = None) -> str:
        """A stretching rounded box. ``fills``: state -> (fill, outline); "" is the resting state."""
        r = radius or self.radius
        size = (2 * r + shapes.MIDDLE_WIDE, 2 * r + shapes.MIDDLE_HIGH)
        images = {
            state: self._image(f"{name}.{state.replace(' ', '')}", shapes.rounded_box(*size, r, fill, ground, line))
            for state, (fill, line) in fills.items()
        }
        states = [(*state.split(), image) for state, image in images.items() if state]
        return self._element(
            name, images[""], states, border=r, padding=0, sticky="nswe", width=2 * r, height=2 * r
        )

    def thumb(self, name: str, ground: str, fill: str, hover: str, *, upright: bool) -> str:
        """A scroll bar's thumb: a slim pill inside a wider, easier to hit strip.

        Tk looks for a part whose name ends in ".thumb" to size it, move it and
        drag it; under any other name it fills the bar and does nothing.
        """
        wide, inset = px(12), px(3)
        long = wide + shapes.MIDDLE_WIDE
        size = (wide, long) if upright else (long, wide)
        rest, active = (
            self._image(f"{name}.{key}", shapes.rounded_box(*size, wide, color, ground, inset=inset))
            for key, color in (("rest", fill), ("active", hover))
        )
        return self._element(
            f"{name}.thumb", rest, [("active", active), ("pressed", active)], border=wide // 2, padding=0,
            sticky="nswe", width=wide if upright else 2 * wide, height=2 * wide if upright else wide,
        )

    def mark(self, name: str, default: bytes, states: dict[str, bytes], **options) -> str:
        """A small picture that never stretches: a chevron or a check box."""
        images = {state: self._image(f"{name}.{state.replace(' ', '')}", data) for state, data in states.items()}
        rest = self._image(f"{name}.rest", default)
        return self._element(name, rest, [(*s.split(), image) for s, image in images.items()], sticky="w", **options)


def _configure_styles(root: tk.Misc, c: Palette) -> None:
    s = ttk.Style(root)
    if s.theme_use() != "clam":
        s.theme_use("clam")
        # theme_use queues <<ThemeChanged>> for idle time; deliver it now, while
        # there are few widgets and the window surely still exists.
        root.update_idletasks()
    shape = _Shapes(root, s)
    s.configure(
        ".",
        background=c.bg1,
        foreground=c.text,
        fieldbackground=c.bg3,
        troughcolor=c.bg1,
        selectbackground=c.select,
        selectforeground=c.select_text,
        insertcolor=c.text,
        arrowcolor=c.muted,
        focuscolor=c.accent,
        relief="flat",
        **_flat(c.bg1),
    )
    # clam greys a selection that has lost the focus; ours keeps its colours.
    s.map(".", foreground=[("disabled", c.faint)], selectbackground=[], selectforeground=[])
    _configure_labels(s, c)
    _configure_buttons(s, shape, c)
    _configure_fields(s, shape, c)
    _configure_lists(root, s, shape, c)

    # The view switch replaces tab strips: notebooks keep their pages, not their tabs.
    s.layout("Hidden.TNotebook.Tab", [])
    s.configure("Hidden.TNotebook", background=c.bg1, borderwidth=0, tabmargins=0, padding=0, **_flat(c.bg1))
    # The gap between two panes is the ground they lie on, and can be dragged.
    s.configure("TPanedwindow", background=c.bg1)
    s.configure("Editor.TPanedwindow", background=c.bg2)
    s.configure("Sash", sashthickness=px(5), gripcount=0)
    for sash in ("Horizontal.Sash", "Vertical.Sash"):
        s.layout(sash, [])


def _configure_labels(s: ttk.Style, c: Palette) -> None:
    for style, bg in (("Chrome", c.bg0), ("Editor", c.bg2), ("Panel", c.bg1), ("Raised", c.bg3)):
        s.configure(f"{style}.TFrame", background=bg)
    s.configure("Line.TFrame", background=c.border)
    s.configure("Chrome.TLabel", background=c.bg0, foreground=c.muted)
    s.configure("Status.TLabel", background=c.bg0, foreground=c.faint, font=SMALL_FONT)
    s.configure("StatusOk.TLabel", background=c.bg0, foreground=c.ok, font=ICON_SMALL_FONT)
    s.configure("StatusIcon.TLabel", background=c.bg0, foreground=c.faint, font=ICON_SMALL_FONT)
    s.configure("Banner.TFrame", background=c.banner_bg)
    s.configure("Banner.TLabel", background=c.banner_bg, foreground=c.banner_text)
    s.configure("BannerBold.TLabel", background=c.banner_bg, foreground=c.banner_text, font=BOLD_FONT)
    s.configure("BannerSub.TLabel", background=c.banner_bg, foreground=c.banner_sub, font=SMALL_FONT)
    s.configure("Muted.TLabel", foreground=c.muted)
    s.configure("Faint.TLabel", foreground=c.faint, font=SMALL_FONT)
    s.configure("Caption.TLabel", foreground=c.faint, font=SMALL_FONT)
    s.configure("Title.TLabel", foreground=c.text, font=TITLE_FONT)
    s.configure("Link.TLabel", foreground=c.accent_text, font=SMALL_FONT)
    s.configure("Heading.TLabel", font=BOLD_FONT)
    # Dialog forms: the caption left of each field, and a macro or id shown as code.
    s.configure("Form.TLabel", foreground=c.muted)
    s.configure("Code.TLabel", foreground=c.text, font=CODE_BOLD_FONT)
    s.configure("Ok.TLabel", foreground=c.ok)
    s.configure("Warn.TLabel", foreground=c.warn)
    # One-line notes at the foot of a sidebar.
    s.configure("OkNote.TLabel", foreground=c.faint, font=SMALL_FONT)
    s.configure("WarnLink.TLabel", foreground=c.warn, font=SMALL_FONT)
    # On the sheet: the bar above each editor, the designers' forms, empty views.
    s.configure("EditorInfo.TLabel", background=c.bg2, foreground=c.faint, font=SMALL_FONT)
    s.configure("Crumb.TLabel", background=c.bg2, foreground=c.faint, font=SMALL_FONT)
    s.configure("CrumbStrong.TLabel", background=c.bg2, foreground=c.text, font=BOLD_FONT)
    s.configure("CrumbSep.TLabel", background=c.bg2, foreground=c.gutter, font=ICON_SMALL_FONT)
    for name, color in (("Warn", c.warn), ("Ok", c.ok), ("Info", c.info), ("Muted", c.faint)):
        s.configure(f"Crumb{name}.TLabel", background=c.bg2, foreground=color, font=SMALL_FONT)
    s.configure("EditorHero.TLabel", background=c.bg2, foreground=c.text, font=HERO_FONT)
    s.configure("EditorMuted.TLabel", background=c.bg2, foreground=c.muted)
    s.configure("EditorFaint.TLabel", background=c.bg2, foreground=c.faint, font=SMALL_FONT)
    s.configure("EditorCaption.TLabel", background=c.bg2, foreground=c.faint, font=SMALL_FONT)
    s.configure("Field.TLabel", background=c.bg2, foreground=c.muted)
    s.configure("EditorLink.TLabel", background=c.bg2, foreground=c.accent_text, font=SMALL_FONT)
    s.configure("EditorOkIcon.TLabel", background=c.bg2, foreground=c.ok, font=ICON_SMALL_FONT)
    s.configure("EditorWarnIcon.TLabel", background=c.bg2, foreground=c.warn, font=ICON_SMALL_FONT)
    # Raised: the confirmation in the corner and the command palette.
    s.configure("Toast.TFrame", background=c.bg3)
    s.configure("Toast.TLabel", background=c.bg3, foreground=c.text, font=BOLD_FONT)
    s.configure("ToastSub.TLabel", background=c.bg3, foreground=c.faint, font=SMALL_FONT)
    s.configure("ToastIcon.TLabel", background=c.bg3, foreground=c.ok, font=ICON_FONT)
    s.configure("RaisedFaint.TLabel", background=c.bg3, foreground=c.faint, font=SMALL_FONT)


def _configure_buttons(s: ttk.Style, shape: _Shapes, c: Palette) -> None:
    """Three weights: Accent (the one main action), framed, and text only until hovered.

    Each exists per ground it sits on (frame or sheet), because the rounded
    corners show the ground. The keyboard focus is an accent outline; the
    pointer never draws it.
    """

    def button(style: str, element: str, *, base: str = "Button", **options) -> None:
        s.layout(style, [(element, {"sticky": "nswe", "children": [
            (f"{base}.padding", {"sticky": "nswe", "children": [(f"{base}.label", {"sticky": "nswe"})]})]})])
        s.configure(style, width=0, anchor="center", **options)

    for ground, name, styles in (
        (c.bg1, "Btn", ("TButton", "Ghost.TButton", "Panel.TButton")),
        (c.bg2, "BtnE", ("EditorGhost.TButton",)),
    ):
        element = shape.box(name, ground, {
            "": (c.bg3, c.border_strong),
            "disabled": (ground, c.border),
            "pressed": (c.bg4, c.border_strong),
            "active": (c.bg4, c.border_strong),
            "focus": (c.bg3, c.accent),
        })
        for style in styles:
            button(style, element, padding=px(14, 5), background=c.bg3, foreground=c.text)
            s.map(style, foreground=[("disabled", c.faint)], background=[])
    for ground, name, style in ((c.bg1, "Acc", "Accent.TButton"), (c.bg2, "AccE", "EditorAccent.TButton")):
        element = shape.box(name, ground, {
            "": (c.primary, ""),
            "disabled": (c.bg4, ""),
            "pressed": (c.primary, ""),
            "active": (c.primary_hover, ""),
            "focus": (c.primary, c.accent),
        })
        button(style, element, padding=px(14, 5), background=c.primary, foreground=c.on_primary, font=BOLD_FONT)
        s.map(style, foreground=[("disabled", c.faint)], background=[])
    element = shape.box("BtnB", c.banner_bg, {
        "": (c.banner_bg, c.banner_sub), "pressed": (c.warn_bg, c.banner_sub), "active": (c.warn_bg, c.banner_sub),
    })
    button("Banner.TButton", element, padding=px(12, 3), background=c.banner_bg, foreground=c.banner_text)
    s.map("Banner.TButton", foreground=[("disabled", c.faint)], background=[])

    # Text and icon buttons, and drop-down buttons among them: nothing but the text at rest.
    quiet = {
        ground: shape.box(name, ground, {
            "": (ground, ""), "disabled": (ground, ""), "pressed": (c.bg4, ""), "active": (c.bg4, ""),
        })
        for ground, name in ((c.bg1, "Flat"), (c.bg2, "FlatE"))
    }
    for style, bg, font, padding in (
        ("Flat.TButton", c.bg1, "TkDefaultFont", px(10, 5)),
        ("Icon.TButton", c.bg1, ICON_SMALL_FONT, px(7, 6)),
        ("EditorIcon.TButton", c.bg2, ICON_SMALL_FONT, px(7, 5)),
        ("EditorText.TButton", c.bg2, SMALL_FONT, px(9, 3)),
    ):
        button(style, quiet[bg], padding=padding, background=bg, foreground=c.muted, font=font)
        s.map(style, foreground=[("disabled", c.faint), ("active", c.text)], background=[])
    for style, bg, font, padding in (
        ("Header.TMenubutton", c.bg1, ICON_FONT, px(8, 5)),
        ("Side.TMenubutton", c.bg1, SMALL_FONT, px(7, 3)),
        ("Crumb.TMenubutton", c.bg2, "TkDefaultFont", px(7, 2)),
        ("Tool.TMenubutton", c.bg2, SMALL_FONT, px(9, 3)),
    ):
        button(style, quiet[bg], base="Menubutton", padding=padding, background=bg, foreground=c.muted, font=font)
        s.map(style, foreground=[("disabled", c.faint), ("active", c.text), ("pressed", c.text)], background=[])

    # Choices on the sheet (Large | Normal): the chosen one is filled. Toggles in the find bar too.
    chosen = shape.box("On", c.bg2, {"": (c.bg4, "")})
    button("SegOn.TButton", chosen, padding=px(12, 3), background=c.bg4, foreground=c.text, font=SMALL_FONT)
    button("Seg.TButton", quiet[c.bg2], padding=px(12, 3), background=c.bg2, foreground=c.muted, font=SMALL_FONT)
    for style in ("SegOn.TButton", "Seg.TButton"):
        s.map(style, foreground=[("active", c.text)], background=[])
    raised = shape.box("FlatR", c.bg3, {
        "": (c.bg3, ""), "selected": (c.accent_bg, ""), "pressed": (c.bg4, ""), "active": (c.bg4, ""),
    })
    for style, base, font in (("Raised.TButton", "Button", SMALL_FONT), ("RaisedIcon.TButton", "Button", ICON_SMALL_FONT),
                              ("Raised.Toolbutton", "Toolbutton", SMALL_FONT)):
        button(style, raised, base=base, padding=px(7, 4), background=c.bg3, foreground=c.muted, font=font)
        s.map(style, foreground=[("disabled", c.faint), ("selected", c.accent_text), ("active", c.text)], background=[])


def _configure_fields(s: ttk.Style, shape: _Shapes, c: Palette) -> None:
    size = px(16)
    arrow = shape.mark("Drop", shapes.glyph(size, shapes.CHEVRON_DOWN, c.muted, px(10) / 7), {}, padding=0)
    for ground, name, prefix in ((c.bg1, "Field", ""), (c.bg2, "FieldE", "Editor."), (c.bg3, "FieldR", "Raised.")):
        fill = c.bg3 if ground != c.bg3 else c.bg2
        element = shape.box(name, ground, {
            "": (fill, c.border_strong),
            "disabled": (ground, c.border),
            "focus": (fill, c.accent),
        })
        colors: Any = {"background": fill, "fieldbackground": fill, "insertcolor": c.text, "foreground": c.text}
        s.layout(f"{prefix}TEntry", [(element, {"sticky": "nswe", "children": [
            ("Entry.padding", {"sticky": "nswe", "children": [("Entry.textarea", {"sticky": "nswe"})]})]})])
        s.configure(f"{prefix}TEntry", padding=px(9, 5), **colors)
        s.map(f"{prefix}TEntry", foreground=[("disabled", c.faint)], fieldbackground=[], background=[])
        s.layout(f"{prefix}TCombobox", [(element, {"sticky": "nswe", "children": [
            (arrow, {"side": "right", "sticky": ""}),
            ("Combobox.padding", {"expand": "1", "sticky": "nswe", "children": [
                ("Combobox.textarea", {"sticky": "nswe"})]})]})])  # type: ignore[arg-type]
        s.configure(f"{prefix}TCombobox", padding=px(9, 5, 4, 5), **colors)
        s.map(f"{prefix}TCombobox", foreground=[("disabled", c.faint)], fieldbackground=[], background=[])
    # The command palette's query: a field without a frame.
    s.layout("Palette.TEntry", [("Entry.padding", {"sticky": "nswe", "children": [("Entry.textarea", {"sticky": "nswe"})]})])
    s.configure("Palette.TEntry", background=c.bg3, fieldbackground=c.bg3, foreground=c.text, padding=px(6, 9))

    # Check boxes: a small rounded box that fills with the accent when ticked.
    stroke = px(12) / 8

    def box(fill: str, line: str, tick: str = "") -> bytes:
        return shapes.glyph(size, shapes.TICK if tick else (), tick or fill, stroke, fill, line, 0.26)

    check = shape.mark("Check", box(c.bg3, c.faint), {
        "selected disabled": box(c.bg4, c.bg4, c.faint),
        "disabled": box(c.bg1, c.border_strong),
        "selected active": box(c.accent_hover, c.accent_hover, c.on_accent),
        "selected": box(c.accent, c.accent, c.on_accent),
        "active": box(c.bg4, c.muted),
    }, padding=0, width=size + px(8))
    for style, bg in (("TCheckbutton", c.bg1), ("Editor.TCheckbutton", c.bg2)):
        s.layout(style, [("Checkbutton.padding", {"sticky": "nswe", "children": [
            (check, {"side": "left", "sticky": ""}),
            ("Checkbutton.label", {"side": "left", "sticky": "nswe"})]})])
        s.configure(style, background=bg, foreground=c.text, padding=px(0, 2))
        s.map(style, foreground=[("disabled", c.faint)], background=[])


def _configure_lists(root: tk.Misc, s: ttk.Style, shape: _Shapes, c: Palette) -> None:
    size, stroke = px(16), px(10) / 7
    chevron = shape.mark(
        "Tree", shapes.glyph(size, shapes.CHEVRON_RIGHT, c.faint, stroke),
        {"user2": shapes.blank(size), "user1": shapes.glyph(size, shapes.CHEVRON_DOWN, c.faint, stroke)},
        padding=0,
    )
    s.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    s.layout("Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
        (chevron, {"side": "left", "sticky": ""}),
        ("Treeitem.image", {"side": "left", "sticky": ""}),
        ("Treeitem.text", {"side": "left", "sticky": ""})]})])
    # The command palette is a flat list: no arrows to draw.
    s.layout("Palette.Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
        ("Treeitem.text", {"side": "left", "sticky": ""})]})])
    s.configure("Palette.Treeview.Item", padding=px(10, 0, 0, 0))
    linespace = int(root.tk.call("font", "metrics", "TkDefaultFont", "-linespace"))
    for style, ground, chosen in (
        ("Treeview", c.bg1, c.tree_select), ("Editor.Treeview", c.bg2, c.bg4), ("Palette.Treeview", c.bg3, c.bg4),
    ):
        name = style.partition(".")[0] if "." in style else ""
        height = linespace + px(14 if style.startswith("Palette") else 11)
        # The pill of a selected row is a plain fill with a round cap at each end. Stretching
        # one picture over the row would draw it tile by tile, dozens of times per row.
        caps = []
        for side in ("left", "right"):
            on, off = (
                shape._image(f"Cap{name}.{side}.{key}", shapes.cap(shape.radius, height, fill, ground, side))
                for key, fill in (("on", chosen), ("off", ground))
            )
            caps.append((shape._element(f"Cap{name}{side}", off, [("selected", on)], padding=0, sticky=""), side))
        s.layout(f"{style}.Row", [("Treeitem.row", {"sticky": "nswe"}), *(
            (element, {"side": side, "sticky": ""}) for element, side in caps
        )])
        s.configure(style, background=ground, fieldbackground=ground, foreground=c.text, borderwidth=0, rowheight=height)
        s.map(style, background=[("selected", chosen)], foreground=[("selected", c.text)])
    s.configure("Treeview", indent=px(14))
    for style, ground in (("Treeview", c.bg1), ("Editor.Treeview", c.bg2)):
        s.configure(
            f"{style}.Heading", background=ground, foreground=c.faint, font=SMALL_FONT, padding=px(6, 4), **_flat(ground)
        )
        s.map(f"{style}.Heading", background=[("active", ground)], foreground=[("active", c.text)])

    # Scroll bars: a slim pill, no trough, no arrows.
    for orient, sticky in (("Vertical", "ns"), ("Horizontal", "ew")):
        for ground, prefix in ((c.bg1, ""), (c.bg2, "Editor.")):
            name = f"Thumb{orient[0]}{prefix[:1]}"
            thumb = shape.thumb(name, ground, c.bg4 if c.name == "dark" else c.border_strong, c.faint, upright=orient == "Vertical")
            children: Any = [(thumb, {"expand": True, "sticky": "nswe"})]
            style = f"{prefix}{orient}.TScrollbar"
            s.layout(style, [(f"{orient}.Scrollbar.trough", {"sticky": sticky, "children": children})])
            s.configure(style, troughcolor=ground, background=ground, borderwidth=0, **_flat(ground))
            s.map(style, background=[])


def sheet_corner(widget: tk.Misc) -> str:
    """The image that rounds the sheet's top left corner (repainted with the palette)."""
    size = px(10)
    box = shapes.rounded_box(2 * size, 2 * size, size, _active.bg2, _active.bg1)
    whole = shapes.put(widget, "vbaae.sheet", box)
    corner = "vbaae.corner"
    if corner not in widget.tk.splitlist(widget.tk.call("image", "names")):
        widget.tk.call("image", "create", "photo", corner)
    widget.tk.call(corner, "copy", whole, "-from", 0, 0, size, size, "-shrink")
    return corner


def autohide(scrollbar: ttk.Scrollbar, *, manager: str = "pack", **options):
    """A yscrollcommand that shows ``scrollbar`` (packed or placed) only while there is something to scroll."""

    def update(first, last) -> None:
        scrollbar.set(first, last)
        needed = float(first) > 0.0 or float(last) < 1.0
        if needed == bool(scrollbar.winfo_manager()):
            return
        if not needed:
            scrollbar.place_forget() if manager == "place" else scrollbar.pack_forget()
        elif manager == "place":
            scrollbar.place(**options)
        else:
            scrollbar.pack(**options)

    return update


# -- Windows DPI ----------------------------------------------------------------

_PROCESS_SYSTEM_DPI_AWARE = 1


def enable_dpi_awareness() -> None:
    """Tell Windows this process draws at the screen's real DPI; call before ``tk.Tk()``.

    Otherwise Windows draws the window at 96 DPI and stretches the bitmap
    (blurry text at 125 % and up). System-aware, not per-monitor: Tk 8.6 does
    not re-lay a window out when it moves to a screen of another DPI, so there
    Windows still stretches it, as before. A no-op off Windows, and when the
    awareness was already set (a manifest, an embedding host).
    """
    if sys.platform != "win32":
        return
    try:
        ctypes.OleDLL("shcore").SetProcessDpiAwareness(_PROCESS_SYSTEM_DPI_AWARE)
    except (AttributeError, OSError):
        try:  # Windows 7 and 8.0
            ctypes.windll.user32.SetProcessDPIAware()  # type: ignore[attr-defined]
        except (AttributeError, OSError):
            pass


# -- dialogs ----------------------------------------------------------------------


def dialog(parent: tk.Misc, title: str, size: tuple[float, float] | None = None) -> tk.Toplevel:
    """A hidden window for ``parent``; fill it, then ``present`` it.

    ``size`` is in 96-DPI pixels; without it the window fits its content.
    """
    window = tk.Toplevel(parent)
    window.withdraw()
    window.title(title)
    window.transient(parent.winfo_toplevel())  # type: ignore[arg-type]
    if size is not None:
        width, height = window_size(*size, fit=window)
        window.geometry(f"{width}x{height}")
        window._vbaae_size = (width, height)  # type: ignore[attr-defined]
    return window


def present(window: tk.Toplevel, *, modal: bool = True) -> None:
    """Show a ``dialog`` centred over its parent, in place from its first frame."""
    window.update_idletasks()
    parent = window.master.winfo_toplevel()
    width, height = getattr(window, "_vbaae_size", (window.winfo_reqwidth(), window.winfo_reqheight()))
    x = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
    y = parent.winfo_rooty() + max((parent.winfo_height() - height) // 3, 0)
    left, top, area_width, area_height = work_area(window)
    x = max(min(x, left + area_width - width - px(8)), left)
    y = max(min(y, top + area_height - height - px(40)), top)  # the title bar comes on top
    window.geometry(f"+{x}+{y}")
    set_title_bar(window)
    window.deiconify()
    if modal:
        try:
            window.grab_set()
        except tk.TclError:
            pass  # not on screen (its parent is hidden)


# -- Windows title bar ----------------------------------------------------------


def set_window_icon(root: tk.Tk, *images: str) -> None:
    """Our mark instead of Tk's feather, on this window and every dialog after it."""
    root.tk.call("wm", "iconphoto", root, "-default", *images)


_DWMWA_USE_IMMERSIVE_DARK_MODE = (20, 19)  # Windows 10 20H1+, then 1809-1909
_DWMWA_CAPTION_COLOR = 35
_WM_NCACTIVATE = 0x0086


def set_title_bar(window: tk.Misc, dark: bool | None = None) -> None:
    """Ask Windows for a dark (or light) title bar on ``window``; a no-op elsewhere.

    Set before the window is first shown: Windows 10 only repaints the caption
    on the next activation change.
    """
    if sys.platform != "win32":
        return
    if dark is None:
        dark = _active.name == "dark"
    try:
        window.update_idletasks()
        hwnd = int(window.wm_frame(), 16)  # type: ignore[attr-defined]
        value = ctypes.c_int(1 if dark else 0)
        for attribute in _DWMWA_USE_IMMERSIVE_DARK_MODE:
            result = ctypes.windll.dwmapi.DwmSetWindowAttribute(  # type: ignore[attr-defined]
                hwnd, attribute, ctypes.byref(value), ctypes.sizeof(value)
            )
            if result == 0:
                break
        # Windows 11 also lets the caption take the frame's colour (0x00BBGGRR); 10 ignores this.
        red, green, blue = shapes.rgb(_active.bg0)
        caption = ctypes.c_int(red | green << 8 | blue << 16)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(  # type: ignore[attr-defined]
            hwnd, _DWMWA_CAPTION_COLOR, ctypes.byref(caption), ctypes.sizeof(caption)
        )
        if window.winfo_ismapped():
            # Already on screen: make Windows repaint the caption now.
            send = ctypes.windll.user32.SendMessageW  # type: ignore[attr-defined]
            active = window.focus_get() is not None
            send(hwnd, _WM_NCACTIVATE, int(not active), 0)
            send(hwnd, _WM_NCACTIVATE, int(active), 0)
    except (AttributeError, OSError, ValueError, KeyError, tk.TclError):
        pass


def _on_toplevel_map(event) -> None:
    window = event.widget
    if isinstance(window, tk.Toplevel) and not getattr(window, "_vbaae_titled", False):
        window._vbaae_titled = True  # type: ignore[attr-defined]
        set_title_bar(window)
