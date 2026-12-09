"""Dark and light colour themes for the whole window (ttk "clam" + Tk option database).

Everything is drawn by Tk itself: no images, no extra Tcl packages. Colours live
only in the two palettes below; widgets ask for a named ttk style or read
``palette()`` instead of hardcoding a colour.
"""

from __future__ import annotations

import ctypes
import sys
import tkinter as tk
from dataclasses import dataclass
from tkinter import ttk
from typing import Any, overload


@dataclass(frozen=True)
class Palette:
    name: str
    bg0: str  # chrome: title bar, activity rail, status bar
    bg1: str  # sidebars, panels, dialogs
    bg2: str  # editor text
    bg3: str  # inputs, raised surfaces
    bg4: str  # hover
    border: str  # hairlines between areas
    border_strong: str  # outlines of inputs, pills and ghost buttons
    text: str
    muted: str
    faint: str
    gutter: str  # line numbers away from the cursor
    accent: str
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
    file_tags: tuple[tuple[str, str, str], ...]  # (extension, background, foreground)

    def file_tag(self, extension: str) -> tuple[str, str]:
        for ext, bg, fg in self.file_tags:
            if ext == extension.lower():
                return bg, fg
        return self.bg3, self.muted


# Two palettes of one system: neutral greys (no tint), one blue accent, flat fills.
# The light one is "sheet and biro" (white ground, black ink, a link-blue accent);
# the dark one is its graphite counterpart. ``accent`` fills (primary button, marks);
# ``accent_text`` is the accent as text or an icon on the palette's own grounds.
DARK = Palette(
    name="dark",
    bg0="#141518",
    bg1="#18191c",
    bg2="#1c1d20",
    bg3="#25262a",
    bg4="#2f3035",
    border="#26272b",
    border_strong="#38393e",
    text="#e8e8e6",
    muted="#a6a7ac",
    faint="#84858b",
    gutter="#4d4e54",
    accent="#3b6fe0",
    accent_hover="#4a7cf0",
    accent_bg="#1b2742",
    accent_text="#6ea8ff",
    on_accent="#ffffff",
    select="#2a4a80",
    select_text="#ffffff",
    tree_select="#232a38",
    current_line="#202124",
    find_match="#4a3d18",
    warn="#e5b454",
    warn_bg="#2e2614",
    ok="#5fc98a",
    info="#6ea8ff",
    danger="#f2737a",
    banner_bg="#221d10",
    banner_text="#efdcae",
    banner_sub="#a8986f",
    diff_add_bg="#13251b",
    diff_del_bg="#2a171b",
    keyword="#6ea8ff",
    string="#a5d48c",
    comment="#6f747e",
    number="#e5b567",
    xml_tag="#6ea8ff",
    xml_attr="#7ccfc4",
    file_tags=((".xlam", "#15291c", "#5fc98a"), (".ppam", "#2e1c14", "#f2a072"), (".pptm", "#2e1818", "#f08a8a")),
)

LIGHT = Palette(
    name="light",
    bg0="#f4f4f4",
    bg1="#fafafa",
    bg2="#ffffff",
    bg3="#ededed",
    bg4="#e2e2e2",
    border="#e6e6e6",
    border_strong="#cfcfcf",
    text="#111111",
    muted="#4f4f4f",
    faint="#767676",
    gutter="#b0b0b0",
    accent="#1a4be0",
    accent_hover="#2f5ef0",
    accent_bg="#e6ecfd",
    accent_text="#1a4be0",
    on_accent="#ffffff",
    select="#cddafc",
    select_text="#111111",
    tree_select="#e3e9fb",
    current_line="#f6f7f9",
    find_match="#ffe7a3",
    warn="#9a6200",
    warn_bg="#fbf0d9",
    ok="#1f7a3e",
    info="#1a4be0",
    danger="#c62f3a",
    banner_bg="#fdf3d8",
    banner_text="#4d3900",
    banner_sub="#7d6a3c",
    diff_add_bg="#e5f5e9",
    diff_del_bg="#fbe8ea",
    keyword="#1a4be0",
    string="#2f7a2a",
    comment="#767676",
    number="#a35d00",
    xml_tag="#1a4be0",
    xml_attr="#16756b",
    file_tags=((".xlam", "#def2e4", "#1d6f3c"), (".ppam", "#fbe5d9", "#a8441a"), (".pptm", "#fbe1e1", "#a83232")),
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
CAPTION_FONT = "VbaaeCaption"  # upper-case section headings
HERO_FONT = "VbaaeHero"
TITLE_FONT = "VbaaeTitle"
ICON_FONT = "VbaaeIcon"
ICON_SMALL_FONT = "VbaaeIconSmall"
LOGO_FONT = "VbaaeLogo"
LOGO_BIG_FONT = "VbaaeLogoBig"
TAG_FONT = "VbaaeTag"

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

    With ``fit``, it is kept inside that window's screen, leaving room for the
    title bar and the taskbar (a small screen at 150 % is under 800 px high).
    """
    w, h = _px(width), _px(height)
    if fit is not None:
        w = min(w, fit.winfo_screenwidth() - _px(40))
        h = min(h, fit.winfo_screenheight() - _px(100))
    return w, h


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
        "activebackground": c.select,
        "activeforeground": c.select_text,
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
    _named_font(root, CAPTION_FONT, family=semibold, size=UI_SIZE - 2, weight=weight)
    _named_font(root, HERO_FONT, family=semibold, size=UI_SIZE + 7, weight=weight)
    _named_font(root, TITLE_FONT, family=semibold, size=UI_SIZE + 1, weight=weight)
    _named_font(root, ICON_FONT, family=icon or ui, size=UI_SIZE + 2)
    _named_font(root, ICON_SMALL_FONT, family=icon or ui, size=UI_SIZE - 1)
    _named_font(root, LOGO_FONT, family=code, size=UI_SIZE, weight="bold")
    _named_font(root, LOGO_BIG_FONT, family=code, size=UI_SIZE + 6, weight="bold")
    _named_font(root, TAG_FONT, family=code, size=UI_SIZE - 3, weight="bold")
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
        "*Menu.activeBackground": c.select,
        "*Menu.activeForeground": c.select_text,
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
        "*Text.background": c.bg2,
        "*Text.foreground": c.text,
        "*Text.insertBackground": c.text,
        "*Text.selectBackground": c.select,
        "*Text.selectForeground": c.select_text,
        "*Text.inactiveSelectBackground": c.select,
        "*Text.highlightThickness": 0,
        "*Text.borderWidth": 0,
        "*Text.relief": "flat",
        "*Text.padX": 6,
        "*Text.padY": 4,
        "*Toplevel.background": c.bg1,
        "*Canvas.background": c.bg2,
        "*Canvas.highlightThickness": 0,
        "*TCombobox*Listbox.background": c.bg3,
        "*TCombobox*Listbox.foreground": c.text,
        "*TCombobox*Listbox.selectBackground": c.select,
        "*TCombobox*Listbox.selectForeground": c.select_text,
    }
    for pattern, value in options.items():
        root.option_add(pattern, value)


def _flat(color: str) -> dict:
    """Border colours that make a clam element read as a flat block of ``color``."""
    return {"lightcolor": color, "darkcolor": color, "bordercolor": color}


def _flat_map(*pairs: tuple[str, str]) -> dict:
    states = list(pairs)
    return {"background": states, "lightcolor": states, "darkcolor": states, "bordercolor": states}


def _configure_styles(root: tk.Misc, c: Palette) -> None:
    s = ttk.Style(root)
    s.theme_use("clam")
    # theme_use queues <<ThemeChanged>> for idle time; deliver it now, while
    # there are few widgets and the window surely still exists.
    root.update_idletasks()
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
    s.map(".", foreground=[("disabled", c.faint)])

    for style, bg in (("Chrome", c.bg0), ("Editor", c.bg2), ("Panel", c.bg1), ("Raised", c.bg3)):
        s.configure(f"{style}.TFrame", background=bg)
    s.configure("Line.TFrame", background=c.border)
    s.configure("Chrome.TLabel", background=c.bg0, foreground=c.muted)
    s.configure("Title.TLabel", background=c.bg0, foreground=c.text, font=TITLE_FONT)
    s.configure("Path.TLabel", background=c.bg0, foreground=c.faint, font=SMALL_FONT)
    s.configure("Dirty.TLabel", background=c.bg0, foreground=c.warn)
    s.configure("Status.TLabel", background=c.bg0, foreground=c.faint, font=SMALL_FONT)
    s.configure("StatusOk.TLabel", background=c.bg0, foreground=c.ok, font=ICON_SMALL_FONT)
    s.configure("StatusIcon.TLabel", background=c.bg0, foreground=c.faint, font=ICON_SMALL_FONT)
    s.configure("Logo.TLabel", background=c.accent, foreground=c.on_accent, font=LOGO_FONT, padding=px(6, 1))
    s.configure("Banner.TFrame", background=c.banner_bg)
    s.configure("Banner.TLabel", background=c.banner_bg, foreground=c.banner_text)
    s.configure("BannerBold.TLabel", background=c.banner_bg, foreground=c.banner_text, font=BOLD_FONT)
    s.configure("BannerSub.TLabel", background=c.banner_bg, foreground=c.banner_sub, font=SMALL_FONT)
    s.configure("Muted.TLabel", foreground=c.muted)
    s.configure("Faint.TLabel", foreground=c.faint, font=SMALL_FONT)
    s.configure("Caption.TLabel", foreground=c.faint, font=CAPTION_FONT)
    s.configure("Hero.TLabel", foreground=c.text, font=HERO_FONT)
    s.configure("Link.TLabel", foreground=c.accent_text)
    s.configure("Heading.TLabel", font=BOLD_FONT)
    # Dialog forms: the caption left of each field, and a macro or id shown as code.
    s.configure("Form.TLabel", foreground=c.muted)
    s.configure("Code.TLabel", foreground=c.text, font=LOGO_FONT)
    s.configure("Ok.TLabel", foreground=c.ok)
    s.configure("Warn.TLabel", foreground=c.warn)
    s.configure("PanelIcon.TLabel", foreground=c.faint, font=ICON_SMALL_FONT)
    s.configure("OkIcon.TLabel", foreground=c.ok, font=ICON_SMALL_FONT)
    s.configure("WarnIcon.TLabel", foreground=c.warn, font=ICON_SMALL_FONT)
    s.configure("EditorInfo.TLabel", background=c.bg2, foreground=c.faint, font=SMALL_FONT)
    # Breadcrumb bar above each editor.
    s.configure("Crumb.TLabel", background=c.bg2, foreground=c.faint, font=SMALL_FONT)
    s.configure("CrumbStrong.TLabel", background=c.bg2, foreground=c.muted, font=SMALL_BOLD_FONT)
    s.configure("CrumbSep.TLabel", background=c.bg2, foreground=c.faint, font=ICON_SMALL_FONT)
    for name, color in (("Warn", c.warn), ("Ok", c.ok), ("Info", c.info), ("Muted", c.faint)):
        s.configure(f"Crumb{name}.TLabel", background=c.bg2, foreground=color, font=SMALL_FONT)
    s.configure("Toast.TFrame", background=c.bg3)
    s.configure("Toast.TLabel", background=c.bg3, foreground=c.text, font=BOLD_FONT)
    s.configure("ToastSub.TLabel", background=c.bg3, foreground=c.faint, font=SMALL_FONT)
    s.configure("ToastIcon.TLabel", background=c.bg3, foreground=c.ok, font=ICON_FONT)
    s.configure("Raised.TLabel", background=c.bg3, foreground=c.text)
    s.configure("LogoBig.TLabel", background=c.accent, foreground=c.on_accent, font=LOGO_BIG_FONT, padding=px(12, 4))
    # Labels that sit on the editor surface (welcome screen, form view).
    s.configure("EditorHero.TLabel", background=c.bg2, foreground=c.text, font=HERO_FONT)
    s.configure("EditorMuted.TLabel", background=c.bg2, foreground=c.muted)
    s.configure("EditorFaint.TLabel", background=c.bg2, foreground=c.faint, font=SMALL_FONT)
    s.configure("EditorCaption.TLabel", background=c.bg2, foreground=c.faint, font=CAPTION_FONT)
    for badge, color in (("M", c.warn), ("A", c.ok), ("R", c.info)):
        s.configure(f"Badge{badge}.TLabel", foreground=color, font=TAG_FONT)
    # The ribbon designer's form, on the editor surface.
    s.configure("Field.TLabel", background=c.bg2, foreground=c.muted, font=SMALL_FONT)
    s.configure("EditorLink.TLabel", background=c.bg2, foreground=c.accent_text, font=SMALL_FONT)
    s.configure("EditorOkIcon.TLabel", background=c.bg2, foreground=c.ok, font=ICON_SMALL_FONT)
    s.configure("EditorWarnIcon.TLabel", background=c.bg2, foreground=c.warn, font=ICON_SMALL_FONT)
    # One-line notes at the foot of a sidebar.
    s.configure("OkNote.TLabel", foreground=c.muted, font=SMALL_FONT)
    s.configure("WarnLink.TLabel", foreground=c.warn, font=SMALL_FONT)
    s.configure("Link.TLabel", font=SMALL_FONT)

    # Buttons, one system. Accent: the one primary action. Every other framed button
    # (TButton, Ghost, Panel, EditorGhost) is the same tonal block with a hairline
    # frame, whatever surface it sits on. Text and icon buttons (below) have no frame.
    # A keyboard focus ring shows inside the framed buttons; the pointer never draws it.
    secondary = {
        "background": c.bg3,
        "foreground": c.text,
        "padding": (14, 5),
        "focusthickness": 1,
        "focuscolor": c.accent_text,
        "lightcolor": c.bg3,
        "darkcolor": c.bg3,
        "bordercolor": c.border_strong,
    }
    secondary_map: dict = {
        "foreground": [("disabled", c.faint)],
        "background": [("disabled", c.bg3), ("pressed", c.border_strong), ("active", c.bg4)],
        "lightcolor": [("disabled", c.bg3), ("pressed", c.border_strong), ("active", c.bg4)],
        "darkcolor": [("disabled", c.bg3), ("pressed", c.border_strong), ("active", c.bg4)],
        "bordercolor": [("disabled", c.border)],
    }
    for style in ("TButton", "Ghost.TButton", "Panel.TButton", "EditorGhost.TButton"):
        s.configure(style, **secondary)
        s.map(style, **secondary_map)
    for style in ("Ghost.TButton", "Panel.TButton", "EditorGhost.TButton"):
        s.configure(style, width=0)
    s.configure("Toolbar.TButton", width=0, padding=px(14, 5))
    s.configure(
        "Accent.TButton", background=c.accent, foreground=c.on_accent, font=BOLD_FONT, padding=px(14, 5),
        focusthickness=1, focuscolor=c.on_accent, **_flat(c.accent),
    )
    s.map(
        "Accent.TButton",
        foreground=[("disabled", c.faint)],
        **_flat_map(("disabled", c.bg3), ("pressed", c.accent), ("active", c.accent_hover)),
    )
    s.configure(
        "Banner.TButton", background=c.banner_bg, foreground=c.banner_text, padding=px(12, 4), width=0,
        focusthickness=0, lightcolor=c.banner_bg, darkcolor=c.banner_bg, bordercolor=c.banner_sub,
    )
    s.map(
        "Banner.TButton",
        foreground=[("disabled", c.faint)],
        background=[("pressed", c.warn_bg), ("active", c.warn_bg)],
        lightcolor=[("pressed", c.warn_bg), ("active", c.warn_bg)],
        darkcolor=[("pressed", c.warn_bg), ("active", c.warn_bg)],
    )
    # Borderless text and icon buttons.
    for style, bg, font in (
        ("Flat.TButton", c.bg0, None),
        ("Icon.TButton", c.bg1, ICON_SMALL_FONT),
        ("ChromeIcon.TButton", c.bg0, ICON_SMALL_FONT),
        ("EditorIcon.TButton", c.bg2, ICON_SMALL_FONT),
        ("RaisedIcon.TButton", c.bg3, ICON_SMALL_FONT),
    ):
        options = {"font": font} if font else {}
        s.configure(
            style,
            background=bg,
            foreground=c.muted if font is None else c.faint,
            padding=px(9, 4) if font is None else px(5, 3),
            width=0,
            focusthickness=0,
            **_flat(bg),
            **options,
        )
        s.map(
            style,
            foreground=[("disabled", c.faint), ("active", c.text)],
            **_flat_map(("pressed", c.bg4), ("active", c.bg4)),
        )
    s.configure("Changes.TButton", background=c.bg0, foreground=c.warn, padding=px(10, 4), width=0, **_flat(c.bg0))
    s.map(
        "Changes.TButton",
        foreground=[("disabled", c.faint), ("active", c.warn)],
        **_flat_map(("pressed", c.bg4), ("active", c.bg4)),
    )
    s.configure(
        "EditorText.TButton", background=c.bg2, foreground=c.muted, font=SMALL_FONT, padding=px(8, 3), width=0,
        focusthickness=0, **_flat(c.bg2),
    )
    s.map(
        "EditorText.TButton",
        foreground=[("disabled", c.faint), ("active", c.text)],
        **_flat_map(("pressed", c.bg4), ("active", c.bg4)),
    )
    # A two-way switch (Large | Normal): the chosen half is filled.
    for style, bg, fg in (("Seg.TButton", c.bg2, c.muted), ("SegOn.TButton", c.accent_bg, c.accent_text)):
        s.configure(
            style, background=bg, foreground=fg, font=SMALL_FONT, padding=px(12, 3), width=0, focusthickness=0,
            lightcolor=bg, darkcolor=bg, bordercolor=c.accent_text if style == "SegOn.TButton" else c.border_strong,
        )
        hover = bg if style == "SegOn.TButton" else c.bg4
        s.map(
            style,
            foreground=[("active", fg if style == "SegOn.TButton" else c.text)],
            background=[("pressed", hover), ("active", hover)],
            lightcolor=[("pressed", hover), ("active", hover)],
            darkcolor=[("pressed", hover), ("active", hover)],
        )
    s.configure(
        "CommandIcon.TButton", background=c.bg3, foreground=c.faint, font=ICON_SMALL_FONT, padding=px(8, 5),
        focusthickness=0, lightcolor=c.bg3, darkcolor=c.bg3, bordercolor=c.border_strong,
    )
    s.map("CommandIcon.TButton", foreground=[("active", c.text)], background=[("active", c.bg4)])
    # The title bar's search / command box.
    s.configure(
        "Command.TButton",
        background=c.bg3,
        foreground=c.faint,
        padding=px(10, 4),
        anchor="w",
        focusthickness=0,
        lightcolor=c.bg3,
        darkcolor=c.bg3,
        bordercolor=c.border_strong,
    )
    s.map(
        "Command.TButton",
        foreground=[("active", c.muted)],
        background=[("active", c.bg3)],
        bordercolor=[("active", c.faint)],
        lightcolor=[("active", c.bg3)],
        darkcolor=[("active", c.bg3)],
    )

    # Header menus: text only until hovered or open.
    menubutton_layout: Any = [("Menubutton.border", {"sticky": "nswe", "children": [
        ("Menubutton.padding", {"sticky": "nswe", "children": [
            ("Menubutton.label", {"sticky": ""})]})]})]
    for style, bg, fg in (
        ("Header.TMenubutton", c.bg0, c.muted),
        ("Crumb.TMenubutton", c.bg2, c.text),
        ("Side.TMenubutton", c.bg1, c.muted),
        ("Tool.TMenubutton", c.bg2, c.muted),  # a drop-down among EditorText buttons
    ):
        s.layout(style, menubutton_layout)
        s.configure(style, background=bg, foreground=fg, padding=px(8, 3), width=0, **_flat(bg))
        s.map(
            style,
            foreground=[("disabled", c.faint), ("active", c.text), ("pressed", c.text)],
            **_flat_map(("pressed", c.bg4), ("active", c.bg4)),
        )
    s.configure("Crumb.TMenubutton", font=SMALL_FONT, padding=px(6, 1))
    s.configure("Side.TMenubutton", font=SMALL_FONT, padding=px(6, 1))
    s.configure("Tool.TMenubutton", font=SMALL_FONT, padding=px(8, 3))

    # The activity rail replaces tab strips: notebooks keep their pages, not their tabs.
    s.layout("Hidden.TNotebook.Tab", [])
    s.configure("Hidden.TNotebook", background=c.bg2, borderwidth=0, tabmargins=0, padding=0, **_flat(c.bg2))

    s.layout(
        "TNotebook.Tab",
        [("Notebook.tab", {"sticky": "nswe", "children": [
            ("Notebook.padding", {"side": "top", "sticky": "nswe", "children": [
                ("Notebook.label", {"side": "top", "sticky": ""})]})]})],
    )
    s.configure("TNotebook", background=c.bg0, borderwidth=0, tabmargins=px(8, 2, 0, 0), **_flat(c.bg0))
    s.configure(
        "TNotebook.Tab", background=c.bg0, foreground=c.muted, padding=px(16, 6), borderwidth=0, **_flat(c.bg0)
    )
    s.map(
        "TNotebook.Tab",
        foreground=[("disabled", c.faint), ("selected", c.text), ("active", c.text)],
        expand=[("selected", (0, 0, 0, 0))],
        **_flat_map(("selected", c.bg1)),
    )

    s.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    linespace = int(root.tk.call("font", "metrics", "TkDefaultFont", "-linespace"))
    s.configure(
        "Treeview",
        background=c.bg1,
        fieldbackground=c.bg1,
        foreground=c.text,
        borderwidth=0,
        rowheight=linespace + px(11),
        indent=12,
    )
    s.map("Treeview", background=[("selected", c.tree_select)], foreground=[("selected", c.select_text)])
    s.configure("Treeview.Heading", background=c.bg0, foreground=c.muted, padding=px(6, 4), **_flat(c.bg0))
    s.map("Treeview.Heading", background=[("active", c.bg3)])

    # Thin scrollbars: just a thumb in a trough, no arrows.
    for orient, sticky in (("Vertical", "ns"), ("Horizontal", "ew")):
        thumb: Any = [(f"{orient}.Scrollbar.thumb", {"expand": True, "sticky": "nswe"})]
        s.layout(f"{orient}.TScrollbar", [(f"{orient}.Scrollbar.trough", {"sticky": sticky, "children": thumb})])
        s.configure(
            f"{orient}.TScrollbar",
            troughcolor=c.bg2,
            background=c.bg4,
            borderwidth=0,
            arrowsize=px(10),
            gripcount=0,
            lightcolor=c.bg4,
            darkcolor=c.bg4,
            bordercolor=c.bg2,
        )
        s.map(f"{orient}.TScrollbar", background=[("active", c.faint)])

    s.configure("TPanedwindow", background=c.bg0)
    s.configure("Sash", sashthickness=px(3), gripcount=0, background=c.bg0, **_flat(c.bg0))

    entry = {
        "fieldbackground": c.bg3,
        "insertcolor": c.text,
        "padding": (7, 4),
        "lightcolor": c.bg3,
        "darkcolor": c.bg3,
        "bordercolor": c.border_strong,
    }
    s.configure("TEntry", **entry)
    s.map("TEntry", bordercolor=[("focus", c.accent)], lightcolor=[("focus", c.bg3)])
    s.configure("Editor.Treeview", background=c.bg2, fieldbackground=c.bg2)
    s.configure("Editor.Treeview.Heading", background=c.bg2, foreground=c.faint, font=SMALL_FONT, **_flat(c.bg2))
    s.configure("Palette.Treeview", background=c.bg3, fieldbackground=c.bg3, rowheight=linespace + px(14))
    s.configure("Palette.TEntry", fieldbackground=c.bg3, padding=px(10, 8), **_flat(c.bg3))
    s.map("Palette.TEntry", bordercolor=[("focus", c.bg3)], lightcolor=[("focus", c.bg3)])
    s.configure("TCombobox", background=c.bg3, arrowcolor=c.muted, **entry)
    s.map(
        "TCombobox",
        fieldbackground=[("readonly", c.bg3)],
        foreground=[("disabled", c.faint)],
        bordercolor=[("focus", c.accent)],
        lightcolor=[("focus", c.accent)],
    )
    s.configure("TSpinbox", background=c.bg3, arrowcolor=c.muted, **entry)

    # Check boxes: a framed box that fills with the accent when ticked.
    for style, bg in (("TCheckbutton", c.bg1), ("Chrome.TCheckbutton", c.bg0), ("Editor.TCheckbutton", c.bg2)):
        s.configure(
            style,
            background=bg,
            foreground=c.text if bg == c.bg1 else c.muted,
            indicatorbackground=c.bg3,
            indicatorforeground=c.on_accent,
            indicatorrelief="flat",
            indicatorsize=px(13),
            indicatormargin=px(0, 0, 8, 0),
            upperbordercolor=c.faint,
            lowerbordercolor=c.faint,
            focusthickness=0,
            **_flat(bg),
        )
        s.map(
            style,
            background=[("active", bg)],
            foreground=[("disabled", c.faint), ("active", c.text)],
            indicatorbackground=[("selected", c.accent), ("active", c.bg4)],
            upperbordercolor=[("selected", c.accent), ("active", c.muted)],
            lowerbordercolor=[("selected", c.accent), ("active", c.muted)],
        )
    s.configure("TRadiobutton", indicatorbackground=c.bg3, indicatorforeground=c.on_accent, focusthickness=0)
    s.map("TRadiobutton", background=[("active", c.bg1)], indicatorbackground=[("selected", c.accent)])
    s.configure("TLabelframe", background=c.bg1, bordercolor=c.border_strong, lightcolor=c.bg1, darkcolor=c.bg1)
    s.configure("TLabelframe.Label", background=c.bg1, foreground=c.muted)
    s.configure("TSeparator", background=c.border)
    s.configure("TProgressbar", background=c.accent, troughcolor=c.bg3, **_flat(c.bg3))


def autohide(scrollbar: ttk.Scrollbar, **pack_options):
    """A yscrollcommand that packs ``scrollbar`` only while there is something to scroll."""

    def update(first, last) -> None:
        scrollbar.set(first, last)
        needed = float(first) > 0.0 or float(last) < 1.0
        if needed and not scrollbar.winfo_manager():
            scrollbar.pack(**pack_options)
        elif not needed and scrollbar.winfo_manager():
            scrollbar.pack_forget()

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


# -- Windows title bar ----------------------------------------------------------

_DWMWA_USE_IMMERSIVE_DARK_MODE = (20, 19)  # Windows 10 20H1+, then 1809-1909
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
