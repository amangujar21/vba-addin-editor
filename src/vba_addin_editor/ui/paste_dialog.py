"""Paste Macro: what the clipboard holds, where it goes, its button, and what will change."""

from __future__ import annotations

import tkinter as tk
from collections.abc import Callable
from dataclasses import dataclass
from tkinter import messagebox, ttk

from vba_addin_editor.domain.document import DocumentDraft, ModuleDraft
from vba_addin_editor.services import paste_service as ps
from vba_addin_editor.services import ribbon_service as rs
from vba_addin_editor.services.validation_service import validate_module_name
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.review_dialog import diff_stats, diff_view, draw_diff
from vba_addin_editor.ui.ribbon_dialogs import IconPicker
from vba_addin_editor.ui.theme import px
from vba_addin_editor.ui.widgets import Tooltip, icon
from vba_addin_editor.version import APP_NAME

FORM_WIDTH = 400
CHECK_MS = 250  # after the last change, before the checks run again
_KIND_NAMES = {ps.STANDARD: "Module", ps.CLASS: "Class module", ps.FORM: "UserForm"}
_NEW = {ps.STANDARD: "New module", ps.CLASS: "New class module", ps.FORM: "New UserForm"}
_SIZES = {"large": "Large", "normal": "Small"}


@dataclass
class PasteRequest:
    choices: list[ps.Choice]
    button: ps.ButtonChoice | None


def ask_paste(
    parent: tk.Misc, draft: DocumentDraft, plan: ps.Plan, changed_here: Callable[[ModuleDraft], bool]
) -> PasteRequest | None:
    """Show the dialog; None when cancelled. Tests replace this function."""
    return PasteDialog(parent, draft, plan, changed_here).wait()


class _Row:
    """The choices for one piece."""

    def __init__(self, master: tk.Misc, draft: DocumentDraft, piece: ps.Piece) -> None:
        self.found = self.piece = piece  # as it was read, and as the user chose
        # Only the user can tell some class modules from standard ones: both are offered.
        other = {ps.STANDARD: ps.CLASS, ps.CLASS: ps.STANDARD}.get(piece.kind)
        self.kinds = [piece.kind, other] if other else [piece.kind]
        self.targets = [
            m
            for kind in self.kinds
            for m in draft.modules
            if not m.is_deleted and ps.module_kind(m) == kind
        ]
        target = next((m for m in self.targets if m.id == piece.target_id), None)
        self.target_id = target.id if target is not None else None
        self.name = tk.StringVar(master=master, value=piece.name)
        self.keep = tk.BooleanVar(
            master=master, value=target is not None and ps.keep_by_default(draft, target, piece.code)
        )


class PasteDialog:
    def __init__(
        self,
        parent: tk.Misc,
        draft: DocumentDraft,
        plan: ps.Plan,
        changed_here: Callable[[ModuleDraft], bool] = lambda _module: False,
    ) -> None:
        self.draft = draft
        self.changed_here = changed_here
        self.result: PasteRequest | None = None
        self.notes: list[str] = []
        self._job: str | None = None
        win = self.win = theme.dialog(parent, "Paste macro", (1020, 680 + 30 * min(max(len(plan.pieces) - 2, 0), 3)))
        win.configure(background=theme.palette().bg1)
        win.minsize(*theme.window_size(760, 520, fit=win))
        self.rows = [_Row(win, draft, piece) for piece in plan.pieces]
        self.current = self.rows[0]

        # Header, footer and notes are packed before the expanding body.
        head = ttk.Frame(win, padding=px(20, 14, 20, 12))
        head.pack(fill="x", side="top")
        self.title = ttk.Label(head, text="", style="Title.TLabel")
        self.title.pack(side="left")
        ttk.Label(head, text=draft.baseline.path.name, style="Faint.TLabel").pack(
            side="left", padx=px(10, 0), pady=px(3, 0)
        )
        foot = ttk.Frame(win, padding=px(20, 12, 16, 14))
        foot.pack(fill="x", side="bottom")
        self.ok_btn = ttk.Button(foot, text="Paste", style="Accent.TButton", command=self.confirm)
        self.ok_btn.pack(side="right")
        ttk.Button(foot, text="Cancel", command=win.destroy).pack(side="right", padx=px(0, 8))
        ttk.Label(foot, text="One Undo takes it all back. Nothing is written until you save.", style="Faint.TLabel").pack(
            side="left"
        )
        self.notes_box = ttk.Frame(win, style="Banner.TFrame", padding=px(20, 8))

        body = self.body = ttk.Frame(win)
        body.pack(fill="both", expand=True, side="top")
        left = self.left = ttk.Frame(body, padding=px(20, 0, 16, 8), width=px(FORM_WIDTH))
        left.pack(side="left", fill="y")
        left.pack_propagate(False)
        self.list: ttk.Treeview | None = None
        if len(self.rows) > 1:
            self.list = ttk.Treeview(
                left, show="", columns=("name", "kind"), selectmode="browse", height=min(len(self.rows), 5)
            )
            self.list.column("name", width=px(190), stretch=True)
            self.list.column("kind", width=px(130), stretch=False, anchor="e")
            for index, row in enumerate(self.rows):
                self.list.insert("", "end", iid=str(index), values=(row.piece.title, _KIND_NAMES[row.piece.kind]))
            self.list.pack(fill="x", pady=px(0, 12))
            self.list.selection_set("0")
            self.list.bind("<<TreeviewSelect>>", lambda _e: self._on_row())
        self._build_target(left)
        self.button_area = ttk.Frame(left)
        self.button_area.pack(fill="x")
        self._build_button_area()

        right = ttk.Frame(body, style="Editor.TFrame")
        right.pack(side="left", fill="both", expand=True)
        self.stats = ttk.Label(right, text="", style="EditorMuted.TLabel", padding=px(18, 10, 18, 4))
        self.stats.pack(fill="x", side="top")
        self.preview = diff_view(right)

        win.bind("<Escape>", lambda _e: win.destroy())
        win.bind("<Return>", lambda _e: self.confirm())
        win.bind("<Destroy>", self._on_destroy, add=True)
        self._show_row()
        self.check()
        self.ok_btn.focus_set()

    # -- the form ----------------------------------------------------------------------

    def _field(self, parent: tk.Misc, label: str) -> None:
        ttk.Label(parent, text=label, style="Form.TLabel").pack(anchor="w", pady=px(8, 3))

    def _build_target(self, left: ttk.Frame) -> None:
        self._field(left, "Goes into")
        self.target_box = ttk.Combobox(left, state="readonly")
        self.target_box.pack(fill="x")
        self.target_box.bind("<<ComboboxSelected>>", lambda _e: self.set_target(self.target_box.current()))
        self.name_frame = ttk.Frame(left)
        self.name_frame.pack(fill="x")
        self.keep_check = ttk.Checkbutton(left, text="", command=self._changed)

    def _build_button_area(self) -> None:
        for child in self.button_area.winfo_children():
            child.destroy()
        self.button_area.configure(height=1)  # an emptied frame keeps its old height
        # The one button this paste can add: for the first macro that has none yet.
        self.button_row = next(
            (r for r in self.rows if ps.can_have_button(r.piece) and not ps.existing_button(self.draft, r.piece)), None
        )
        if self.button_row is not None:
            self._build_button(self.button_area, self.button_row.piece)
            return
        self.button_var = tk.BooleanVar(master=self.win, value=False)
        label = next((ps.existing_button(self.draft, r.piece) for r in self.rows if ps.can_have_button(r.piece)), None)
        if label:
            ttk.Label(
                self.button_area, text=f'Its ribbon button "{label}" stays as it is.', style="Faint.TLabel",
                wraplength=px(FORM_WIDTH - 40), justify="left",
            ).pack(anchor="w", pady=px(16, 0))

    def _build_button(self, left: ttk.Frame, piece: ps.Piece) -> None:
        hints = piece.hints
        self.places, best = ps.places(self.draft, hints)
        self.button_var = tk.BooleanVar(master=self.win, value=bool(self.places))
        check = ttk.Checkbutton(
            left, text="Add a ribbon button", variable=self.button_var, command=self._on_button_toggled
        )
        check.pack(anchor="w", pady=px(18, 0))
        if not self.places:
            check.configure(state="disabled")
        box = self.button_box = ttk.Frame(left)
        self.label_var = tk.StringVar(master=self.win, value=hints.button or rs.suggested_label(piece.main))
        line = ttk.Frame(box)
        line.pack(fill="x")
        cell = ttk.Frame(line)
        cell.pack(side="right", padx=px(12, 0))
        self._field(cell, "Size")
        self.size_box = ttk.Combobox(cell, values=list(_SIZES.values()), state="readonly", width=8)
        self.size_box.set(_SIZES[hints.size or "large"])
        self.size_box.pack()
        cell = ttk.Frame(line)
        cell.pack(side="left", fill="x", expand=True)
        self._field(cell, "Label")
        ttk.Entry(cell, textvariable=self.label_var).pack(fill="x")
        self._field(box, "Put it in")
        self.place_box = ttk.Combobox(box, values=[p.display for p in self.places], state="readonly")
        self.place_box.pack(fill="x")
        self.place_box.bind("<<ComboboxSelected>>", lambda _e: self._on_place())
        self.new_box = ttk.Frame(box)
        self.new_box.pack(fill="x")
        self.new_box.columnconfigure((0, 1), weight=1, uniform="half")
        self.tab_var = tk.StringVar(master=self.win, value=hints.tab or "Macros")
        self.group_var = tk.StringVar(master=self.win, value=hints.group or "Macros")
        self.menu_var = tk.StringVar(master=self.win)
        self._field(box, "Icon")
        images = {
            value
            for part in rs.ribbon_parts(self.draft)
            for value in rs.used_images(part.text or "")
        }
        self.icon_picker = IconPicker(box, sorted(images, key=str.casefold), stacked=True)
        self.icon_picker.mso_box.configure(width=18)
        self.icon_picker.image_var.set(hints.icon)
        self.icon_picker.frame.pack(anchor="w", fill="x")
        self.tip = hints.tip
        if self.places:
            self.place_box.current(best)
            self.menu_var.set(ps.menus_to_make(hints, self.places[best]))
            self._on_place(check=False)
            box.pack(fill="x")

    def _on_button_toggled(self) -> None:
        if self.button_var.get():
            self.button_box.pack(fill="x")
        else:
            self.button_box.pack_forget()
        self._changed()

    def _place(self) -> ps.Place | None:
        index = self.place_box.current()
        return self.places[index] if 0 <= index < len(self.places) else None

    def _on_place(self, check: bool = True) -> None:
        for child in self.new_box.winfo_children():
            child.destroy()
        place = self._place()
        fields: list[tuple[str, tk.StringVar]] = []
        if place is not None and place.new_tab:
            fields.append(("Tab name", self.tab_var))
        if place is not None and place.new_group:
            fields.append(("Group name", self.group_var))
        fields.append(("In a new menu (optional)", self.menu_var))
        for index, (label, var) in enumerate(fields):
            wide = index == len(fields) - 1 and index % 2 == 0
            cell = ttk.Frame(self.new_box)
            cell.grid(
                row=index // 2, column=index % 2, columnspan=2 if wide else 1, sticky="ew",
                padx=px(0, 0) if wide else px(0, 6) if index % 2 == 0 else px(6, 0),
            )
            self._field(cell, label)
            entry = ttk.Entry(cell, textvariable=var, width=8)
            entry.pack(fill="x")
            if var is self.menu_var:
                Tooltip(entry, "Makes a menu here and puts the button in it. For a submenu write: Exports > Month end")
        # Only a button directly in a group takes a size.
        sized = place is None or place.new_group or place.container is None or place.container.element == "group"
        self.size_box.configure(state="readonly" if sized else "disabled")
        if check:
            self._changed()

    # -- the piece shown -----------------------------------------------------------------

    def _on_row(self) -> None:
        if self.list is not None and self.list.selection():
            self.current = self.rows[int(self.list.selection()[0])]
            self._show_row()

    def _target(self, row: _Row) -> ModuleDraft | None:
        return next((m for m in row.targets if m.id == row.target_id), None)

    def set_target(self, index: int) -> None:
        """Choose a new module (of each of ``row.kinds``) or, after those, one of ``row.targets``."""
        row = self.current
        new = len(row.kinds)
        target = row.targets[index - new] if index >= new else None
        row.target_id = target.id if target is not None else None
        kind = ps.module_kind(target) if target is not None else row.kinds[max(index, 0)]
        if kind != row.piece.kind:
            row.piece = ps.as_kind(self.draft, row.found, kind)
            row.name.set(row.piece.name)
            if self.list is not None:
                self.list.item(str(self.rows.index(row)), values=(row.piece.title, _KIND_NAMES[kind]))
            self._build_button_area()
        row.keep.set(target is not None and ps.keep_by_default(self.draft, target, row.piece.code))
        self._show_row()
        self._changed()

    def _show_row(self) -> None:
        row = self.current
        self.target_box.configure(values=[*(_NEW[k] for k in row.kinds), *(m.current_name for m in row.targets)])
        target = self._target(row)
        self.target_box.current(
            row.kinds.index(row.piece.kind) if target is None else len(row.kinds) + row.targets.index(target)
        )
        for child in self.name_frame.winfo_children():
            child.destroy()
        self.keep_check.pack_forget()
        if target is None:
            self._field(self.name_frame, "Name")
            entry = ttk.Entry(self.name_frame, textvariable=row.name)
            entry.pack(fill="x")
            entry.bind("<KeyRelease>", lambda _e: self._changed(), add=True)
            if row.piece.unsure:
                ttk.Label(
                    self.name_frame, style="Faint.TLabel", wraplength=px(FORM_WIDTH - 40), justify="left",
                    text="If this is a class module, choose New class module above.",
                ).pack(anchor="w", pady=px(8, 0))
        else:
            self.name_frame.configure(height=1)
            left_out = ps.only_in_target(target, row.piece.code)
            if left_out:
                names = ", ".join(left_out[:3]) + (f" and {len(left_out) - 3} more" if len(left_out) > 3 else "")
                self.keep_check.configure(text=f"Keep what only the add-in has:\n{names}", variable=row.keep)
                self.keep_check.pack(anchor="w", pady=px(10, 0), after=self.name_frame)
        self._draw()

    def _draw(self) -> None:
        row, target = self.current, self._target(self.current)
        text = self.preview
        text.configure(state="normal")
        text.delete("1.0", "end")
        updating = any(self._target(r) is not None for r in self.rows)
        self.title.config(text=f"{'Update' if updating else 'Add'} {self.rows[0].piece.title}")
        self.ok_btn_text = "Update" if updating else "Add"
        self.ok_btn.config(text=self.ok_btn_text)
        if target is None:
            lines = row.piece.code.rstrip("\n").split("\n")
            self._say(f"{len(lines)} lines, all new")
            for number, line in enumerate(lines, 1):
                text.insert("end", f"{number:>6}    ", ("num",))
                text.insert("end", line + "\n")
        else:
            diff = ps.diff(target.body, ps.merged_body(target, row.piece.code, row.keep.get()))
            added, removed = diff_stats(diff)
            if diff:
                self._say(f"Changes in {target.current_name}:  +{added}  −{removed}")
                draw_diff(text, diff)
            else:
                self._say(f"{target.current_name} already has this version")
                text.insert("end", "Nothing to change.\n", ("info",))
        text.configure(state="disabled")

    def _say(self, text: str) -> None:
        self.stats_text = text
        self.stats.config(text=text)

    # -- checks ----------------------------------------------------------------------------

    def _changed(self) -> None:
        self._draw()
        if self._job is not None:
            self.win.after_cancel(self._job)
        self._job = self.win.after(CHECK_MS, self.check)

    def _on_destroy(self, event) -> None:
        if event.widget is self.win and self._job is not None:
            self.win.after_cancel(self._job)
            self._job = None

    def request(self) -> PasteRequest:
        button = None
        place = self._place() if self.button_row is not None else None
        if self.button_var.get() and place is not None:
            button = ps.ButtonChoice(
                label=self.label_var.get(),
                place=place,
                group_label=self.group_var.get(),
                tab_label=self.tab_var.get(),
                image_mso=self.icon_picker.image_mso,
                size=next(k for k, v in _SIZES.items() if v == self.size_box.get()),
                tip=self.tip,
                icon=self.icon_picker.icon,
                menu=self.menu_var.get(),
            )
        choices = [ps.Choice(r.piece, r.target_id, r.name.get().strip(), r.keep.get()) for r in self.rows]
        return PasteRequest(choices, button)

    def problem(self) -> str | None:
        """Why this cannot be pasted yet."""
        names: set[str] = set()
        for row in self.rows:
            if row.target_id is not None:
                if row.target_id in names:
                    return "Two parts of this paste go into the same module."
                names.add(row.target_id)
                continue
            name = row.name.get().strip()
            found = validate_module_name(name, self.draft)
            if found:
                return found
            if name.casefold() in names:
                return f"Two new modules are called {name}."
            names.add(name.casefold())
        if self.button_row is not None and self.button_var.get() and not self.label_var.get().strip():
            return "Enter a label for the button."
        return None

    def check(self) -> None:
        """Look for what may go wrong, and show it above the buttons."""
        self._job = None
        found: list[str] = []
        for row in self.rows:
            target = self._target(row)
            if target is not None and self.changed_here(target):
                found.append(
                    f"{target.current_name} was changed here since you last pasted it. "
                    "Pasting replaces those changes: check the red lines."
                )
        blocked = self.problem()
        if blocked:
            found.append(blocked)
        else:
            request = self.request()
            try:
                found += ps.problems(self.draft, request.choices, request.button)
            except ValueError as exc:  # PasteError and what the ribbon and form services raise
                found.append(str(exc))
        self.notes = found
        for child in self.notes_box.winfo_children():
            child.destroy()
        if not found:
            self.notes_box.pack_forget()
            return
        for line in found[:6]:
            ttk.Label(
                self.notes_box, text=f"{icon('alert')}  {line}", style="Banner.TLabel", wraplength=px(940), justify="left"
            ).pack(anchor="w")
        if len(found) > 6:
            ttk.Label(self.notes_box, text=f"and {len(found) - 6} more", style="BannerSub.TLabel").pack(anchor="w")
        self.notes_box.pack(fill="x", side="bottom", before=self.body)

    def confirm(self) -> None:
        problem = self.problem()
        if problem:
            messagebox.showerror(APP_NAME, problem, parent=self.win)
            return
        self.result = self.request()
        self.win.destroy()

    def wait(self) -> PasteRequest | None:
        theme.present(self.win)
        self.win.wait_window()
        return self.result
