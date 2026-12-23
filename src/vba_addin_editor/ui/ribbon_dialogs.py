"""Ribbon dialogs: button list, Add Ribbon Button form, a first ribbon tab, and a simple chooser."""

from __future__ import annotations

import base64
import re
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from vba_addin_editor.services import icon_service, port_service
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services import starter_service as ss
from vba_addin_editor.ui import icon_photos, theme
from vba_addin_editor.ui.theme import px
from vba_addin_editor.version import APP_NAME

_ID_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_.-]*$")


def choose(root, title: str, prompt: str, options: list[str], initial: int = 0) -> int | None:
    """Modal single-choice list. Returns the chosen index or None."""
    win = theme.dialog(root, title)
    ttk.Label(win, text=prompt, padding=px(20, 16, 20, 8), wraplength=px(460)).pack(anchor="w")
    listbox = tk.Listbox(win, height=min(max(len(options), 3), 14), width=60, exportselection=False)
    listbox.pack(fill="both", expand=True, padx=px(20))
    for option in options:
        listbox.insert("end", option)
    if options:
        listbox.selection_set(min(initial, len(options) - 1))
        listbox.see(min(initial, len(options) - 1))
    result: list[int | None] = [None]

    def confirm(_event=None) -> None:
        sel = listbox.curselection()
        if sel:
            result[0] = int(sel[0])
        win.destroy()

    buttons = ttk.Frame(win, padding=px(20, 16, 20, 16))
    buttons.pack(fill="x")
    ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=px(8, 0))
    ttk.Button(buttons, text="OK", style="Accent.TButton", command=confirm).pack(side="right")
    listbox.bind("<Double-Button-1>", confirm)
    win.bind("<Return>", confirm)
    win.bind("<Escape>", lambda _e: win.destroy())
    listbox.focus_set()
    theme.present(win)
    root.wait_window(win)
    return result[0]


IMAGE_FILE_TYPES = [
    ("Images", "*.png *.jpg *.jpeg *.gif *.bmp *.ico *.tif *.tiff"),
    ("All files", "*.*"),
]


def ask_image_file(parent) -> str:
    return filedialog.askopenfilename(
        parent=parent, title="Choose an icon image", filetypes=IMAGE_FILE_TYPES
    )


class IconPicker:
    """Built-in icon (imageMso) box, or a custom picture pasted or chosen from a file."""

    def __init__(self, parent, image_suggestions: list[str], *, stacked: bool = False) -> None:
        """``stacked`` shows the chosen picture on a line of its own, for a narrow form."""
        self.frame = outer = ttk.Frame(parent)
        line = ttk.Frame(outer)
        line.pack(side="top", anchor="w")
        detail = ttk.Frame(outer) if stacked else line
        self._detail = detail if stacked else None
        self.icon: icon_service.IconImage | None = None
        self._photo: tk.PhotoImage | None = None
        self.image_var = tk.StringVar()
        self.mso_box = ttk.Combobox(
            line, textvariable=self.image_var, values=image_suggestions, width=28
        )
        self.mso_box.pack(side="left")
        ttk.Button(line, text="Paste Image", command=self.paste).pack(side="left", padx=px(8, 0))
        ttk.Button(line, text="Browse…", command=self.browse).pack(side="left", padx=px(8, 0))
        self.clear_button = ttk.Button(detail, text="Clear", command=self.clear)
        self.preview = ttk.Label(detail)
        self.info = ttk.Label(detail, style="Muted.TLabel")
        # The built-in icon named in the box, as Office shows it.
        self.shown = ttk.Label(line, style="Muted.TLabel", compound="left")
        self._icons = icon_photos.of(parent)
        self._look: str | None = None
        if self._icons is not None:
            self._icons.listen(self._show_named)
            self.image_var.trace_add("write", lambda *_a: self._look_soon())
            outer.bind("<Destroy>", self._on_destroy, add="+")

    def _on_destroy(self, event) -> None:
        if event.widget is self.frame and self._icons is not None:
            self._icons.unlisten(self._show_named)
            if self._look is not None:
                self.frame.after_cancel(self._look)
                self._look = None

    def _look_soon(self) -> None:
        """Look the name up once the typing pauses."""
        if self._look is not None:
            self.frame.after_cancel(self._look)
        self._look = self.frame.after(500, self._look_up)
        self._show_named()

    def _look_up(self) -> None:
        self._look = None
        if self._icons is not None and self.image_mso:
            self._icons.want({self.image_mso})
        self._show_named()

    def _show_named(self) -> None:
        name, icons = self.image_mso, self._icons
        photo = icons.office(name) if icons is not None and name else None
        settled = icons is not None and bool(name) and self._look is None
        unknown = settled and icons is not None and icons.store.is_unknown(name)
        self._named = photo  # Tk does not keep it
        if photo is None and not unknown:
            self.shown.pack_forget()
            return
        self.shown.config(image=photo or "", text="No such icon" if unknown else "")
        self.shown.pack(side="left", padx=px(8, 0), after=self.mso_box)

    @property
    def image_mso(self) -> str:
        return "" if self.icon is not None else self.image_var.get().strip()

    def set_icon(self, icon: icon_service.IconImage) -> None:
        self.icon = icon
        self._photo = tk.PhotoImage(master=self.frame, data=base64.b64encode(icon.png).decode("ascii"))
        self.preview.config(image=self._photo)
        self.info.config(text=icon.describe())
        self.mso_box.config(state="disabled")
        self.shown.pack_forget()
        if self._detail is not None:
            self._detail.pack(side="top", anchor="w", pady=px(8, 0))
        self.preview.pack(side="left", padx=px(8, 0))
        self.info.pack(side="left", padx=px(4, 0))
        self.clear_button.pack(side="left", padx=px(6, 0))

    def clear(self) -> None:
        self.icon = None
        self._photo = None
        self.preview.config(image="")
        self.mso_box.config(state="normal")
        self._show_named()
        for widget in (self.preview, self.info, self.clear_button):
            widget.pack_forget()
        if self._detail is not None:
            self._detail.pack_forget()

    def _load(self, make) -> None:
        try:
            self.set_icon(make())
        except icon_service.IconError as exc:
            messagebox.showerror(APP_NAME, str(exc), parent=self.frame.winfo_toplevel())

    def paste(self) -> None:
        self._load(icon_service.icon_from_clipboard)

    def browse(self) -> None:
        name = ask_image_file(self.frame.winfo_toplevel())
        if name:
            self._load(lambda: icon_service.icon_from_file(Path(name)))


@dataclass(frozen=True)
class ButtonSpec:
    container: rs.RibbonContainer
    control_id: str
    label: str
    image_mso: str
    size: str
    screentip: str
    supertip: str
    icon: icon_service.IconImage | None = None  # custom picture; wins over image_mso


class AddButtonDialog:
    """Form for a new ribbon button bound to one callback."""

    def __init__(
        self,
        root,
        *,
        callback_name: str,
        note: str,
        containers: list[rs.RibbonContainer],
        existing_ids: set[str],
        image_suggestions: list[str],
        default_label: str,
        default_id: str,
        show_part: bool,
    ) -> None:
        self.root = root
        self.containers = containers
        self.existing_ids = {item.casefold() for item in existing_ids}
        self.result: ButtonSpec | None = None
        win = self.win = theme.dialog(root, "Add Ribbon Button")
        win.resizable(True, False)
        frame = ttk.Frame(win, padding=px(20, 16, 20, 16))
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(frame, text="Runs macro", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        ttk.Label(frame, text=callback_name, style="Code.TLabel").grid(
            row=row, column=1, sticky="w", padx=px(4)
        )
        if note:
            row += 1
            ttk.Label(frame, text=note, style="Faint.TLabel", wraplength=px(460)).grid(
                row=row, column=1, sticky="w", padx=px(4)
            )

        row += 1
        ttk.Label(frame, text="Label", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.label_var = tk.StringVar(value=default_label)
        self.label_entry = ttk.Entry(frame, textvariable=self.label_var, width=50)
        self.label_entry.grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Put it in", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        names = [
            (f"{c.display}   [{c.part_path.rsplit('/', 1)[-1]}]" if show_part else c.display)
            + ("" if c.element == "group" else f"   ({c.element})")
            for c in containers
        ]
        self.container_box = ttk.Combobox(frame, values=names, state="readonly", width=60)
        self.container_box.grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))
        if names:
            self.container_box.current(0)
        self.container_box.bind("<<ComboboxSelected>>", lambda _e: self._sync_size())

        row += 1
        ttk.Label(frame, text="Icon", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.icon_picker = IconPicker(frame, image_suggestions)
        self.icon_picker.frame.grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))
        self.image_var = self.icon_picker.image_var

        row += 1
        ttk.Label(frame, text="Size", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.size_var = tk.StringVar(value="large")
        self.size_box = ttk.Combobox(
            frame, textvariable=self.size_var, values=["large", "normal"], state="readonly", width=10
        )
        self.size_box.grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Screentip", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.screentip_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.screentip_var).grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Supertip", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.supertip_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.supertip_var).grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Control id", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.id_var = tk.StringVar(value=default_id)
        ttk.Entry(frame, textvariable=self.id_var, width=40).grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))

        row += 1
        buttons = ttk.Frame(frame)
        buttons.grid(row=row, column=0, columnspan=2, sticky="e", pady=px(18, 0))
        ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=px(8, 0))
        ttk.Button(buttons, text="Add Button", style="Accent.TButton", command=self.confirm).pack(side="right")
        win.bind("<Return>", lambda _e: self.confirm())
        win.bind("<Escape>", lambda _e: win.destroy())
        self._sync_size()
        self.label_entry.focus_set()
        self.label_entry.select_range(0, "end")

    def _selected_container(self) -> rs.RibbonContainer | None:
        index = self.container_box.current()
        return self.containers[index] if 0 <= index < len(self.containers) else None

    def _sync_size(self) -> None:
        # Only buttons directly in a group accept size; elsewhere it breaks the ribbon.
        container = self._selected_container()
        in_group = container is not None and container.element == "group"
        self.size_box.config(state="readonly" if in_group else "disabled")

    def validate(self) -> str | None:
        if not self.label_var.get().strip():
            return "Enter a label for the button."
        if self._selected_container() is None:
            return "Choose where to put the button."
        control_id = self.id_var.get().strip()
        if not _ID_RE.match(control_id):
            return "Control id must start with a letter or underscore and use letters, digits, _ . -"
        if control_id.casefold() in self.existing_ids:
            return f'A control with id "{control_id}" already exists.'
        return None

    def confirm(self) -> None:
        problem = self.validate()
        if problem:
            messagebox.showerror(APP_NAME, problem, parent=self.win)
            return
        container = self._selected_container()
        assert container is not None
        self.result = ButtonSpec(
            container=container,
            control_id=self.id_var.get().strip(),
            label=self.label_var.get().strip(),
            image_mso=self.icon_picker.image_mso,
            size=self.size_var.get() if container.element == "group" else "",
            screentip=self.screentip_var.get().strip(),
            supertip=self.supertip_var.get().strip(),
            icon=self.icon_picker.icon,
        )
        self.win.destroy()

    def wait(self) -> ButtonSpec | None:
        theme.present(self.win)
        self.root.wait_window(self.win)
        return self.result


@dataclass(frozen=True)
class MenuSpec:
    container: rs.RibbonContainer
    control_id: str
    label: str
    image_mso: str
    size: str
    item_size: str
    screentip: str
    macros: tuple[rs.ProcedureLocation, ...]  # one menu item per macro, in this order


class AddMenuDialog:
    """Form for a new ribbon menu, optionally filled with buttons for existing macros."""

    def __init__(
        self,
        root,
        *,
        containers: list[rs.RibbonContainer],
        existing_ids: set[str],
        image_suggestions: list[str],
        macros: list[rs.ProcedureLocation],
        show_part: bool,
        initial_container: int = 0,
    ) -> None:
        self.root = root
        self.containers = containers
        self.macros = macros
        self._taken = set(existing_ids)
        self.existing_ids = {item.casefold() for item in existing_ids}
        self.result: MenuSpec | None = None
        win = self.win = theme.dialog(root, "Add Ribbon Menu")
        frame = ttk.Frame(win, padding=px(20, 16, 20, 16))
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(frame, text="Label", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.label_var = tk.StringVar(value="Menu")
        self.label_entry = ttk.Entry(frame, textvariable=self.label_var, width=50)
        self.label_entry.grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Put it in", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        names = [
            (f"{c.display}   [{c.part_path.rsplit('/', 1)[-1]}]" if show_part else c.display)
            + ("" if c.element == "group" else f"   ({c.element})")
            for c in containers
        ]
        self.container_box = ttk.Combobox(frame, values=names, state="readonly", width=60)
        self.container_box.grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))
        if names:
            self.container_box.current(min(max(initial_container, 0), len(names) - 1))
        self.container_box.bind("<<ComboboxSelected>>", lambda _e: self._sync_size())

        row += 1
        ttk.Label(frame, text="Icon (imageMso)", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.image_var = tk.StringVar()
        ttk.Combobox(frame, textvariable=self.image_var, values=image_suggestions, width=40).grid(
            row=row, column=1, sticky="w", padx=px(4)
        )

        row += 1
        ttk.Label(frame, text="Size", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        sizes = ttk.Frame(frame)
        sizes.grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))
        self.size_var = tk.StringVar(value="large")
        self.size_box = ttk.Combobox(
            sizes, textvariable=self.size_var, values=["large", "normal"], state="readonly", width=10
        )
        self.size_box.pack(side="left")
        ttk.Label(sizes, text="   Items:").pack(side="left")
        self.item_size_var = tk.StringVar(value="normal")
        ttk.Combobox(
            sizes,
            textvariable=self.item_size_var,
            values=["normal", "large"],
            state="readonly",
            width=10,
        ).pack(side="left", padx=px(4))

        row += 1
        ttk.Label(frame, text="Screentip", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.screentip_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.screentip_var).grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Control id", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.id_var = tk.StringVar(value=rs.unique_control_id(self._taken, "Menu", "mnu"))
        self._auto_id = self.id_var.get()
        ttk.Entry(frame, textvariable=self.id_var, width=40).grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))
        self.label_var.trace_add("write", lambda *_a: self._sync_id())

        row += 1
        ttk.Label(frame, text="Menu items:").grid(row=row, column=0, sticky="ne", padx=px(4), pady=px(3))
        items = ttk.Frame(frame)
        items.grid(row=row, column=1, sticky="nsew", padx=px(4), pady=px(3))
        frame.rowconfigure(row, weight=1)
        self.macro_list = tk.Listbox(
            items, selectmode="extended", height=min(max(len(macros), 3), 10), exportselection=False
        )
        sb = ttk.Scrollbar(items, orient="vertical", command=self.macro_list.yview)
        self.macro_list.configure(yscrollcommand=sb.set)
        self.macro_list.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        for macro in macros:
            self.macro_list.insert("end", f"{macro.name}   ({macro.module_name})")
        row += 1
        ttk.Label(
            frame,
            text=(
                "Optional: select the macros to add as buttons in the menu (Ctrl+click for "
                "several). Listed are Subs in standard modules that take control As "
                "IRibbonControl. More buttons can be added later with Add Ribbon Button."
                if macros
                else "No Sub with a (control As IRibbonControl) argument exists yet, so the "
                "menu starts empty. Add buttons to it with Add Ribbon Button."
            ),
            style="Faint.TLabel",
            wraplength=px(460),
            justify="left",
        ).grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))

        row += 1
        buttons = ttk.Frame(frame)
        buttons.grid(row=row, column=0, columnspan=2, sticky="e", pady=px(18, 0))
        ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=px(8, 0))
        ttk.Button(buttons, text="Add Menu", style="Accent.TButton", command=self.confirm).pack(side="right")
        win.bind("<Return>", lambda _e: self.confirm())
        win.bind("<Escape>", lambda _e: win.destroy())
        self._sync_size()
        self.label_entry.focus_set()
        self.label_entry.select_range(0, "end")

    def _selected_container(self) -> rs.RibbonContainer | None:
        index = self.container_box.current()
        return self.containers[index] if 0 <= index < len(self.containers) else None

    def _sync_size(self) -> None:
        # As for buttons: only a control directly in a group accepts size.
        container = self._selected_container()
        in_group = container is not None and container.element == "group"
        self.size_box.config(state="readonly" if in_group else "disabled")

    def _sync_id(self) -> None:
        # Follow the label until the user types an id of their own.
        if self.id_var.get() != self._auto_id:
            return
        self._auto_id = rs.unique_control_id(self._taken, self.label_var.get() or "Menu", "mnu")
        self.id_var.set(self._auto_id)

    def validate(self) -> str | None:
        if not self.label_var.get().strip():
            return "Enter a label for the menu."
        if self._selected_container() is None:
            return "Choose where to put the menu."
        control_id = self.id_var.get().strip()
        if not _ID_RE.match(control_id):
            return "Control id must start with a letter or underscore and use letters, digits, _ . -"
        if control_id.casefold() in self.existing_ids:
            return f'A control with id "{control_id}" already exists.'
        return None

    def confirm(self) -> None:
        problem = self.validate()
        if problem:
            messagebox.showerror(APP_NAME, problem, parent=self.win)
            return
        container = self._selected_container()
        assert container is not None
        self.result = MenuSpec(
            container=container,
            control_id=self.id_var.get().strip(),
            label=self.label_var.get().strip(),
            image_mso=self.image_var.get().strip(),
            size=self.size_var.get() if container.element == "group" else "",
            item_size="large" if self.item_size_var.get() == "large" else "",
            screentip=self.screentip_var.get().strip(),
            macros=tuple(self.macros[int(i)] for i in self.macro_list.curselection()),
        )
        self.win.destroy()

    def wait(self) -> MenuSpec | None:
        theme.present(self.win)
        self.root.wait_window(self.win)
        return self.result


@dataclass(frozen=True)
class GroupMenuSpec:
    control_id: str
    label: str
    image_mso: str
    size: str
    item_size: str
    icon: icon_service.IconImage | None = None


class GroupMenuDialog:
    """Label, icon and id for a new menu that will hold the selected controls."""

    def __init__(
        self,
        root,
        *,
        controls: list[str],
        existing_ids: set[str],
        image_suggestions: list[str],
        in_group: bool,
    ) -> None:
        self.root = root
        self._taken = set(existing_ids)
        self.existing_ids = {item.casefold() for item in existing_ids}
        self.in_group = in_group
        self.result: GroupMenuSpec | None = None
        win = self.win = theme.dialog(root, "Group into Menu")
        frame = ttk.Frame(win, padding=px(20, 16, 20, 16))
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)

        row = 0
        shown = ", ".join(controls[:6]) + (f" and {len(controls) - 6} more" if len(controls) > 6 else "")
        ttk.Label(frame, text="Puts in a menu:").grid(row=row, column=0, sticky="ne", padx=px(4), pady=px(3))
        ttk.Label(frame, text=shown, wraplength=px(460)).grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Menu label", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.label_var = tk.StringVar(value="Menu")
        self.label_entry = ttk.Entry(frame, textvariable=self.label_var, width=50)
        self.label_entry.grid(row=row, column=1, sticky="ew", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Icon", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.icon_picker = IconPicker(frame, image_suggestions)
        self.icon_picker.frame.grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))

        row += 1
        ttk.Label(frame, text="Size", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        sizes = ttk.Frame(frame)
        sizes.grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))
        self.size_var = tk.StringVar(value="large")
        ttk.Combobox(
            sizes,
            textvariable=self.size_var,
            values=["large", "normal"],
            state="readonly" if in_group else "disabled",
            width=10,
        ).pack(side="left")
        ttk.Label(sizes, text="   Items:").pack(side="left")
        self.item_size_var = tk.StringVar(value="normal")
        ttk.Combobox(
            sizes,
            textvariable=self.item_size_var,
            values=["normal", "large"],
            state="readonly",
            width=10,
        ).pack(side="left", padx=px(4))

        row += 1
        ttk.Label(frame, text="Control id", style="Form.TLabel").grid(row=row, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.id_var = tk.StringVar(value=rs.unique_control_id(self._taken, "Menu", "mnu"))
        self._auto_id = self.id_var.get()
        ttk.Entry(frame, textvariable=self.id_var, width=40).grid(row=row, column=1, sticky="w", padx=px(4), pady=px(3))
        self.label_var.trace_add("write", lambda *_a: self._sync_id())

        row += 1
        ttk.Label(
            frame,
            text="Buttons in a menu have no size of their own, so their size attribute is removed.",
            style="Muted.TLabel",
            wraplength=px(460),
        ).grid(row=row, column=0, columnspan=2, sticky="w", padx=0, pady=px(6, 0))

        row += 1
        buttons = ttk.Frame(frame)
        buttons.grid(row=row, column=0, columnspan=2, sticky="e", pady=px(18, 0))
        ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=px(8, 0))
        ttk.Button(buttons, text="Create Menu", style="Accent.TButton", command=self.confirm).pack(side="right")
        win.bind("<Return>", lambda _e: self.confirm())
        win.bind("<Escape>", lambda _e: win.destroy())
        self.label_entry.focus_set()
        self.label_entry.select_range(0, "end")

    def _sync_id(self) -> None:
        if self.id_var.get() != self._auto_id:
            return
        self._auto_id = rs.unique_control_id(self._taken, self.label_var.get() or "Menu", "mnu")
        self.id_var.set(self._auto_id)

    def validate(self) -> str | None:
        if not self.label_var.get().strip():
            return "Enter a label for the menu."
        control_id = self.id_var.get().strip()
        if not _ID_RE.match(control_id):
            return "Control id must start with a letter or underscore and use letters, digits, _ . -"
        if control_id.casefold() in self.existing_ids:
            return f'A control with id "{control_id}" already exists.'
        return None

    def confirm(self) -> None:
        problem = self.validate()
        if problem:
            messagebox.showerror(APP_NAME, problem, parent=self.win)
            return
        self.result = GroupMenuSpec(
            control_id=self.id_var.get().strip(),
            label=self.label_var.get().strip(),
            image_mso=self.icon_picker.image_mso,
            size=self.size_var.get() if self.in_group else "",
            item_size="large" if self.item_size_var.get() == "large" else "",
            icon=self.icon_picker.icon,
        )
        self.win.destroy()

    def wait(self) -> GroupMenuSpec | None:
        theme.present(self.win)
        self.root.wait_window(self.win)
        return self.result


class StarterRibbonDialog:
    """Tab and group labels for a file's first ribbon.

    With ``optional`` (a new file), "No Ribbon" closes it with ``skipped`` set:
    the file is made without one.
    """

    def __init__(self, root, *, title: str, intro: str, optional: bool = False) -> None:
        self.root = root
        self.result: ss.StarterRibbonSpec | None = None
        self.skipped = False
        win = self.win = theme.dialog(root, title)
        frame = ttk.Frame(win, padding=px(20, 16, 20, 16))
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text=intro, wraplength=px(440)).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=0, pady=px(0, 8)
        )
        ttk.Label(frame, text="Tab label", style="Form.TLabel").grid(row=1, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.tab_var = tk.StringVar(master=win, value=ss.DEFAULT_TAB_LABEL)
        self.tab_entry = ttk.Entry(frame, textvariable=self.tab_var, width=40)
        self.tab_entry.grid(row=1, column=1, sticky="ew", padx=px(4), pady=px(3))
        ttk.Label(frame, text="Group label", style="Form.TLabel").grid(row=2, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.group_var = tk.StringVar(master=win, value=ss.DEFAULT_GROUP_LABEL)
        ttk.Entry(frame, textvariable=self.group_var, width=40).grid(
            row=2, column=1, sticky="ew", padx=px(4)
        )
        ttk.Label(
            frame,
            text="The group starts empty: put the cursor in a Sub and use "
            "Ribbon → Add Ribbon Button for This Macro… to fill it.",
            style="Muted.TLabel",
            wraplength=px(440),
        ).grid(row=3, column=0, columnspan=2, sticky="w", padx=0, pady=px(6, 0))

        buttons = ttk.Frame(frame)
        buttons.grid(row=4, column=0, columnspan=2, sticky="e", pady=px(18, 0))
        ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=px(8, 0))
        if optional:
            ttk.Button(buttons, text="No Ribbon", command=self.skip).pack(side="right", padx=px(8, 0))
        ttk.Button(buttons, text="Add Ribbon", style="Accent.TButton", command=self.confirm).pack(side="right")
        win.bind("<Return>", lambda _e: self.confirm())
        win.bind("<Escape>", lambda _e: win.destroy())
        self.tab_entry.focus_set()
        self.tab_entry.select_range(0, "end")

    def spec(self) -> ss.StarterRibbonSpec:
        return ss.StarterRibbonSpec(
            tab_label=self.tab_var.get().strip(), group_label=self.group_var.get().strip()
        )

    def confirm(self) -> None:
        spec = self.spec()
        problem = ss.validate_spec(spec)
        if problem:
            messagebox.showerror(APP_NAME, problem, parent=self.win)
            return
        self.result = spec
        self.win.destroy()

    def skip(self) -> None:
        self.skipped = True
        self.win.destroy()

    def wait(self) -> ss.StarterRibbonSpec | None:
        theme.present(self.win)
        self.root.wait_window(self.win)
        return self.result


class RibbonButtonsDialog:
    """Non-modal list of every ribbon callback with its resolved macro."""

    def __init__(self, root, window, initial_filter: str = "") -> None:
        self.window = window
        self.entries: list[rs.RibbonEntry] = []
        self.visible: list[rs.RibbonEntry] = []
        win = self.win = theme.dialog(root, "Ribbon Buttons", (900, 440))
        top = ttk.Frame(win, padding=px(20, 16, 20, 10))
        top.pack(fill="x")
        ttk.Label(top, text="Filter", style="Form.TLabel").pack(side="left", padx=px(0, 10))
        self.filter_var = tk.StringVar(value=initial_filter)
        entry = ttk.Entry(top, textvariable=self.filter_var, width=40)
        entry.pack(side="left")
        self.filter_var.trace_add("write", lambda *_a: self._populate())
        self.problems_only = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            top, text="Problems only", variable=self.problems_only, command=self._populate
        ).pack(side="left", padx=px(16))
        self.summary = ttk.Label(top, text="", style="Faint.TLabel")
        self.summary.pack(side="right")

        columns = ("label", "callback", "module", "status")
        body = ttk.Frame(win, padding=px(20, 0))
        body.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(body, columns=columns, show="headings", selectmode="browse")
        for col, title, width in (
            ("label", "Button", 260),
            ("callback", "Macro", 280),
            ("module", "Module", 180),
            ("status", "Status", 110),
        ):
            self.tree.heading(col, text=title, anchor="w")
            self.tree.column(col, width=px(width), anchor="w")
        sb = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("problem", foreground=theme.palette().danger)
        self.tree.bind("<Double-Button-1>", lambda _e: self.goto_macro())
        self.tree.bind("<Return>", lambda _e: self.goto_macro())
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._sync_buttons())

        buttons = ttk.Frame(win, padding=px(20, 14, 20, 16))
        # Ahead of the list in packing order, so a short window shrinks the list, not the buttons.
        buttons.pack(fill="x", side="bottom", before=body)
        self.macro_btn = ttk.Button(buttons, text="Go to Macro", style="Accent.TButton", command=self.goto_macro)
        self.macro_btn.pack(side="left")
        self.xml_btn = ttk.Button(buttons, text="Go to XML", command=self.goto_xml)
        self.xml_btn.pack(side="left", padx=px(8, 0))
        self.create_btn = ttk.Button(buttons, text="Create Callback…", command=self.create_callback)
        self.create_btn.pack(side="left", padx=px(8, 0))
        ttk.Button(buttons, text="Refresh", command=self.refresh).pack(side="right")
        win.bind("<Escape>", lambda _e: win.destroy())
        self.refresh()
        entry.focus_set()
        theme.present(win, modal=False)

    def refresh(self) -> None:
        self.window.flush_editors()
        draft = self.window.draft
        self.entries = rs.ribbon_entries(draft) if draft is not None else []
        self._populate()

    def _populate(self) -> None:
        needle = self.filter_var.get().strip().casefold()
        self.tree.delete(*self.tree.get_children())
        self.visible = []
        for entry in self.entries:
            cb = entry.callback
            module = ", ".join(sorted({m.module_name for m in entry.resolution.matches}))
            label = cb.label or cb.control_id or cb.element
            if cb.attribute != "onAction":
                label = f"{label}  ({cb.attribute})"
            haystack = f"{label} {cb.name} {module} {cb.control_id}".casefold()
            if needle and needle not in haystack:
                continue
            problem = entry.resolution.status != rs.STATUS_OK
            if self.problems_only.get() and not problem:
                continue
            self.tree.insert(
                "",
                "end",
                iid=str(len(self.visible)),
                values=(label, cb.name, module or "—", rs.STATUS_LABELS[entry.resolution.status]),
                tags=("problem",) if problem else (),
            )
            self.visible.append(entry)
        bad = sum(1 for e in self.entries if e.resolution.status != rs.STATUS_OK)
        self.summary.config(
            text=f"{len(self.entries)} callbacks" + (f", {bad} with problems" if bad else "")
        )
        if self.visible:
            self.tree.selection_set("0")
        self._sync_buttons()

    def _selected(self) -> rs.RibbonEntry | None:
        sel = self.tree.selection()
        return self.visible[int(sel[0])] if sel else None

    def _sync_buttons(self) -> None:
        entry = self._selected()
        has = entry is not None
        self.xml_btn.config(state="normal" if has else "disabled")
        self.macro_btn.config(state="normal" if has and entry.resolution.matches else "disabled")
        missing = has and entry.resolution.status == rs.STATUS_MISSING
        self.create_btn.config(state="normal" if missing else "disabled")

    def goto_macro(self) -> None:
        entry = self._selected()
        if entry is not None:
            self.window.goto_callback(entry.callback)

    def goto_xml(self) -> None:
        entry = self._selected()
        if entry is not None:
            self.window.goto_callback_xml(entry.callback)

    def create_callback(self) -> None:
        entry = self._selected()
        if entry is not None and self.window.create_callback(entry.callback):
            self.refresh()


class ImportControlDialog:
    """Pick a ribbon control of another add-in, where it goes here, and preview the import.

    ``plan`` is called as plan(control, target, suffix, group_label) -> PortPlan
    each time the choice changes; the dialog itself never edits anything.
    ``wait()`` returns the plan of the confirmed choice, or None.
    """

    def __init__(
        self,
        root,
        *,
        source_name: str,
        controls: list[port_service.PortableControl],
        targets_for,
        plan,
        suffix: str,
        show_part: bool,
    ) -> None:
        self.root = root
        self.controls = controls
        self.targets_for = targets_for
        self.planner = plan
        self.show_part = show_part
        self.targets: list[port_service.PortTarget] = []
        self.plan: port_service.PortPlan | None = None
        self.result: port_service.PortPlan | None = None
        self._pending: str | None = None
        win = self.win = theme.dialog(root, "Import Button from Another Add-in", (860, 640))
        frame = ttk.Frame(win, padding=px(20, 16, 20, 16))
        frame.columnconfigure(1, weight=1)

        buttons = ttk.Frame(win, padding=px(20, 0, 20, 16))
        # Ahead of the form in packing order, so a short window shrinks the preview, not these.
        buttons.pack(fill="x", side="bottom")
        frame.pack(fill="both", expand=True)
        ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=px(8, 0))
        self.import_btn = ttk.Button(buttons, text="Import", style="Accent.TButton", command=self.confirm)
        self.import_btn.pack(side="right")

        ttk.Label(frame, text="From", style="Form.TLabel").grid(row=0, column=0, sticky="nw", padx=px(0, 16), pady=px(4))
        ttk.Label(frame, text=source_name, font=theme.BOLD_FONT).grid(row=0, column=1, sticky="w", padx=px(4), pady=px(3))

        ttk.Label(frame, text="Control", style="Form.TLabel").grid(row=1, column=0, sticky="nw", padx=px(0, 16), pady=px(4))
        lists = ttk.Frame(frame)
        lists.grid(row=1, column=1, sticky="nsew", padx=px(4))
        self.listbox = tk.Listbox(lists, height=8, exportselection=False, activestyle="none")
        sb = ttk.Scrollbar(lists, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        for control in controls:
            self.listbox.insert("end", control.describe())
        self.listbox.bind("<<ListboxSelect>>", lambda _e: self._control_changed())

        ttk.Label(frame, text="Put it in", style="Form.TLabel").grid(row=2, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.target_box = ttk.Combobox(frame, state="readonly", width=70)
        self.target_box.grid(row=2, column=1, sticky="ew", padx=px(4), pady=px(3))
        self.target_box.bind("<<ComboboxSelected>>", lambda _e: self._sync())

        ttk.Label(frame, text="New group label", style="Form.TLabel").grid(row=3, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        self.group_var = tk.StringVar()
        self.group_entry = ttk.Entry(frame, textvariable=self.group_var, width=40)
        self.group_entry.grid(row=3, column=1, sticky="w", padx=px(4), pady=px(3))
        self.group_var.trace_add("write", lambda *_a: self._schedule())

        ttk.Label(frame, text="Name suffix", style="Form.TLabel").grid(row=4, column=0, sticky="w", padx=px(0, 16), pady=px(4))
        suffix_row = ttk.Frame(frame)
        suffix_row.grid(row=4, column=1, sticky="ew", padx=px(4), pady=px(3))
        self.suffix_var = tk.StringVar(value=suffix)
        ttk.Entry(suffix_row, textvariable=self.suffix_var, width=24).pack(side="left")
        ttk.Label(
            suffix_row,
            text="added to the button's macros, and to any name this add-in already uses",
            style="Muted.TLabel",
        ).pack(side="left", padx=px(8))
        self.suffix_var.trace_add("write", lambda *_a: self._schedule())

        ttk.Label(frame, text="What happens", style="Form.TLabel").grid(row=5, column=0, sticky="nw", padx=px(0, 16), pady=px(4))
        preview = ttk.Frame(frame)
        preview.grid(row=5, column=1, sticky="nsew", padx=px(4), pady=px(3, 0))
        frame.rowconfigure(5, weight=1)
        self.preview = tk.Text(preview, wrap="word", height=16, state="disabled")
        psb = ttk.Scrollbar(preview, orient="vertical", command=self.preview.yview)
        self.preview.configure(yscrollcommand=psb.set)
        self.preview.pack(side="left", fill="both", expand=True)
        psb.pack(side="right", fill="y")

        win.bind("<Escape>", lambda _e: win.destroy())
        if controls:
            self.listbox.selection_set(0)
        self._control_changed()
        self.listbox.focus_set()

    # -- state ---------------------------------------------------------------

    def _selected_control(self) -> port_service.PortableControl | None:
        sel = self.listbox.curselection()
        return self.controls[int(sel[0])] if sel else None

    def _selected_target(self) -> port_service.PortTarget | None:
        index = self.target_box.current()
        return self.targets[index] if 0 <= index < len(self.targets) else None

    def _control_changed(self) -> None:
        control = self._selected_control()
        self.targets = self.targets_for(control) if control is not None else []
        self.target_box.config(values=[t.describe(self.show_part) for t in self.targets])
        if self.targets:
            self.target_box.current(0)
        else:
            self.target_box.set("")
        self._sync()

    def _sync(self) -> None:
        target = self._selected_target()
        new_group = target is not None and target.new_group
        self.group_entry.config(state="normal" if new_group else "disabled")
        self._refresh()

    def _schedule(self) -> None:
        if self._pending is not None:
            self.win.after_cancel(self._pending)
        self._pending = self.win.after(300, self._refresh)

    def _refresh(self) -> None:
        self._pending = None
        control, target = self._selected_control(), self._selected_target()
        if control is None:
            self.plan, text = None, "Choose a control."
        elif target is None:
            self.plan = None
            text = (
                f"This add-in's ribbon has no place a {control.element} can go "
                "(it needs a custom group, menu or tab)."
            )
        else:
            plan = self.planner(control, target, self.suffix_var.get().strip(), self.group_var.get())
            self.plan, text = plan, plan.describe()
        self.preview.config(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.insert("1.0", text)
        self.preview.config(state="disabled")
        ok = self.plan is not None and self.plan.ok
        self.import_btn.config(state="normal" if ok else "disabled")

    def confirm(self) -> None:
        if self._pending is not None:
            self.win.after_cancel(self._pending)
            self._refresh()
        if self.plan is None or not self.plan.ok:
            return
        self.result = self.plan
        self.win.destroy()

    def wait(self) -> port_service.PortPlan | None:
        theme.present(self.win)
        self.root.wait_window(self.win)
        return self.result
