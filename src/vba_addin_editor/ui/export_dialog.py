"""Copy ribbon controls, macros, modules, UserForms and worksheets from one add-in into another.

One dialog for both directions (Export to… from the add-in you are in, and
Import from… into it). On the left is what the source has, with what the target
has of it already: tick what to copy. On the right is what will happen, in
plain words. What a ticked thing needs comes along; a worksheet that does is
marked in the list and can be unticked there. What an earlier copy brought is
updated where it is. ``wait()`` returns the confirmed plan, or None; the dialog
never edits anything.

Plans are worked out on a thread when ``hold`` is given, so ticking stays
instant for a large add-in; without it (tests) ``refresh()`` does it at once.
After the first plan the dialog compares every earlier copy with its source
(``earlier``): the list shows which have changed, and one button updates them.

Rows are keyed as ``ExportItem.key`` is: ``c:<part>@<start>`` a control,
``m:<module>.<proc>`` a macro, ``mod:<module>`` a module, ``f:<form>`` a
UserForm, ``s:startup`` the code that runs when the add-in opens and closes,
``w:<sheet>`` a worksheet and ``n:names`` every defined name (Excel). Tests
drive it with ``check(key)``, ``set_where(key, index)``, ``refresh()``,
``update_earlier()`` and ``confirm()``.
"""

from __future__ import annotations

import re
import threading
import tkinter as tk
from collections.abc import Callable
from tkinter import ttk

from vba_addin_editor.services import port_service as ps
from vba_addin_editor.ui import theme
from vba_addin_editor.ui.theme import px

CHECKED, UNCHECKED, INCLUDED = "☑", "☐", "▣"
STARTUP = "s:startup"
NAMES = "n:names"
AUTO = -2  # a control goes where its copy is, else where it was, else in a new group

_STATES = {ps.UPDATE: "changed", ps.SAME: "up to date"}
_MAX_LINES = 8  # of one kind, before "and 12 more"


class ExportDialog:
    def __init__(
        self,
        root,
        *,
        source: ps.DocumentDraft,
        target_name: str,
        targets_for: Callable[[ps.PortableControl], list[ps.PortTarget]],
        plan: Callable[..., ps.PortPlan],
        suffix: str,
        show_part: bool = False,
        preselect: tuple[str, ...] | list[str] = (),
        title: str = "Copy to Another Add-in",
        everything: bool = False,
        earlier: Callable[[], ps.PortPlan | None] | None = None,
        hold: tuple[Callable[[], None], Callable[[], None]] | None = None,
    ) -> None:
        """``plan(items, suffix, group label, **options)``: options of ``plan_export`` when not the
        usual ones. ``earlier()``: the plan that brings all earlier copies up to date, None without
        any. ``hold``: called around work on a thread (pause and resume garbage collection)."""
        self.root = root
        self.source = source
        self.target_name = target_name
        self.targets_for = targets_for
        self.planner = plan
        self.show_part = show_part
        self.controls = {c.key: c for c in ps.portable_controls(source)}
        self.macros = {f"m:{m.module}.{m.name}": m for m in ps.portable_macros(source)}
        self.modules = {
            f"mod:{m.name}": m for m in ps.portable_modules(source) if m.kind != "form"
        }
        self.forms = {f"f:{f.name}": f for f in ps.portable_forms(source)}
        self.startup = ps.startup_code(source)
        self.sheets = {f"w:{name}": name for name in ps.portable_sheets(source)}
        self.sheets_used = set(ps.sheets_in_use(source))
        self.names = ps.defined_names(source)
        self.checked: list[str] = []  # in the order ticked
        self.left_out: set[str] = set()  # sheets (casefolded) that shall not come along
        self.where: dict[str, int] = {}  # control key -> index into its targets, or AUTO
        self._targets: dict[str, list[ps.PortTarget]] = {}
        self.plan: ps.PortPlan | None = None
        self.result: ps.PortPlan | None = None
        self.states: dict[str, str] = {}  # row -> UPDATE | SAME, for what an earlier copy brought
        self._earlier = earlier
        self.earlier_plan: ps.PortPlan | None = None
        self._hold = hold
        self._thread: threading.Thread | None = None  # working out the plan
        self._looking = False  # another one, at the earlier copies
        self._wanted: tuple | None = None  # the plan to work out next (see _work_out)
        self._pending: str | None = None
        self._focused_control: str | None = None
        self._stay = False  # the place box starts with "Where it is now"

        win = self.win = theme.dialog(root, title, (1000, 700))
        win.minsize(*theme.window_size(620, 400, fit=win))
        buttons = ttk.Frame(win, padding=px(20, 8, 20, 14))
        buttons.pack(fill="x", side="bottom")  # before the panes: a short window keeps these
        ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=px(8, 0))
        self.import_btn = ttk.Button(buttons, text="Copy", style="Accent.TButton", command=self.confirm)
        self.import_btn.pack(side="right")
        self.count_label = ttk.Label(buttons, text="", style="Muted.TLabel")
        self.count_label.pack(side="left", fill="x", expand=True, padx=px(0, 12))

        head = ttk.Frame(win, padding=px(20, 14, 20, 8))
        head.pack(fill="x", side="top")
        ttk.Label(head, text=f"{source.baseline.path.name}  →  {target_name}", font=theme.BOLD_FONT).pack(anchor="w")
        self.hint = ttk.Label(
            head, style="Muted.TLabel", justify="left",
            text="Tick what you want to copy. The macros, forms and worksheets it needs come along.",
        )
        self.hint.pack(fill="x", pady=px(2, 0))
        self.hint.bind("<Configure>", lambda e: self.hint.config(wraplength=e.width))

        # What an earlier copy brought, once it is known (see _show_earlier).
        self.earlier_bar = ttk.Frame(win, style="Banner.TFrame", padding=px(20, 6))
        self.update_btn = ttk.Button(self.earlier_bar, text="", style="Banner.TButton", command=self.update_earlier)
        self.update_btn.pack(side="right", padx=px(12, 0))
        self.earlier_label = ttk.Label(self.earlier_bar, text="", style="Banner.TLabel", justify="left")
        self.earlier_label.pack(side="left", fill="x", expand=True)
        self.earlier_label.bind("<Configure>", lambda e: self.earlier_label.config(wraplength=e.width))

        panes = self.panes = ttk.Panedwindow(win, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=px(20))
        self._build_list(panes)
        self._build_outcome(panes, suffix)
        win.bind("<Escape>", self._escape)
        self.tree.bind("<Return>", lambda _e: (self.confirm(), "break")[1])

        if everything:
            self.select_everything(refresh=False)
        for key in preselect:
            if self.tree.exists(key):
                self.check(key, True, refresh=False)
        first = next((k for k in preselect if self.tree.exists(k)), None)
        if first is not None:
            self.tree.see(first)
            self.tree.selection_set(first)
            self.tree.focus(first)
        self._show_place()
        self.refresh()
        self.tree.focus_set()

    # -- what is on screen ----------------------------------------------------------------

    def _build_list(self, panes: ttk.Panedwindow) -> None:
        left = ttk.Frame(panes)
        panes.add(left, weight=3)
        row = ttk.Frame(left)
        row.pack(fill="x", pady=px(2, 6))
        self.everything_btn = ttk.Button(row, text="Select All", command=self.select_everything)
        self.everything_btn.pack(side="right", padx=px(8, 0))
        ttk.Label(row, text="Find", style="Muted.TLabel").pack(side="left", padx=px(0, 8))
        self.find_var = tk.StringVar(master=self.win)
        self.find_entry = ttk.Entry(row, textvariable=self.find_var, width=10)
        self.find_entry.pack(side="left", fill="x", expand=True)
        self.find_var.trace_add("write", lambda *_a: self._filter())
        box = ttk.Frame(left)
        box.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(box, show="tree", selectmode="browse", columns=("state",), height=4)
        self.tree.column("#0", width=px(260), minwidth=px(120), stretch=True)
        self.tree.column("state", width=px(104), minwidth=px(90), stretch=False, anchor="w")
        bar = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        colors = theme.palette()
        self.tree.tag_configure("changed", foreground=colors.warn)
        self.tree.tag_configure("section", foreground=colors.muted)
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<space>", lambda _e: self._toggle_focused())
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._show_place())
        self._fill_tree()

    def _build_outcome(self, panes: ttk.Panedwindow, suffix: str) -> None:
        right = ttk.Frame(panes, padding=px(12, 0, 0, 0))
        panes.add(right, weight=2)
        # From the bottom up: the text in the middle gives way on a small screen.
        toggles = ttk.Frame(right)
        toggles.pack(side="bottom", fill="x", pady=px(6, 0))
        self.options_var = tk.BooleanVar(master=self.win, value=False)
        ttk.Checkbutton(toggles, text="More options", variable=self.options_var, command=self._show_options).pack(side="left")
        self.details_var = tk.BooleanVar(master=self.win, value=False)
        ttk.Checkbutton(toggles, text="Show details", variable=self.details_var, command=self._show_plan).pack(side="left", padx=px(14, 0))

        self.options = ttk.Frame(right, padding=px(0, 8, 0, 0))
        self.options.columnconfigure(1, weight=1)
        self.again_var = tk.BooleanVar(master=self.win, value=False)
        ttk.Checkbutton(
            self.options, text="Add a second copy, leave the one that is there", variable=self.again_var,
            command=self.refresh,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=px(0, 4))
        self.group_var = tk.StringVar(master=self.win)
        self.suffix_var = tk.StringVar(master=self.win, value=suffix)
        for number, (caption, var) in enumerate(
            (("Name of a new group", self.group_var), ("Added to macro names", self.suffix_var)), start=1
        ):
            ttk.Label(self.options, text=caption, style="Form.TLabel").grid(row=number, column=0, sticky="w", padx=px(0, 12))
            ttk.Entry(self.options, textvariable=var, width=12).grid(row=number, column=1, sticky="ew", pady=px(2))
            var.trace_add("write", lambda *_a: self._schedule())

        self.place = ttk.Frame(right)
        self.place_caption = ttk.Label(self.place, text="", style="Form.TLabel")
        self.place_caption.pack(anchor="w", pady=px(4, 3))
        self.target_box = ttk.Combobox(self.place, state="readonly", width=20)
        self.target_box.pack(fill="x", pady=px(0, 6))
        self.target_box.bind("<<ComboboxSelected>>", lambda _e: self._place_changed())

        self.outcome = ttk.Frame(right)
        self.outcome.pack(side="top", fill="both", expand=True)
        self.preview = tk.Text(
            self.outcome, wrap="word", width=30, height=4, state="disabled", cursor="arrow",
            padx=px(10), pady=px(8), spacing3=px(2),
        )
        bar = ttk.Scrollbar(self.outcome, orient="vertical", command=self.preview.yview)
        self.preview.configure(yscrollcommand=theme.autohide(bar, side="right", fill="y", before=self.preview))
        self.preview.pack(side="left", fill="both", expand=True)
        colors = theme.palette()
        self.preview.tag_configure("head", font=theme.BOLD_FONT, spacing1=px(8))
        self.preview.tag_configure("line", lmargin1=px(12), lmargin2=px(12))
        self.preview.tag_configure("muted", foreground=colors.muted)
        self.preview.tag_configure("warn", foreground=colors.warn)

    def _show_options(self) -> None:
        if self.options_var.get():
            self.options.pack(side="bottom", fill="x", before=self.outcome)
        else:
            self.options.pack_forget()

    def _escape(self, _event=None) -> str:
        if self.find_var.get():
            self.find_var.set("")
        else:
            self.win.destroy()
        return "break"

    # -- the list ------------------------------------------------------------------------

    def _fill_tree(self) -> None:
        tree = self.tree

        def section(iid: str, text: str, *, opened: bool) -> None:
            tree.insert("", "end", iid=iid, text=text, open=opened, tags=("section",))

        if self.controls:
            section("sec:ribbon", "Ribbon", opened=True)
            # Nest each control under the nearest chosen-able control around it.
            stack: list[ps.PortableControl] = []
            for control in sorted(self.controls.values(), key=lambda c: (c.part_path, c.start)):
                while stack and not (
                    stack[-1].part_path == control.part_path and control.end <= stack[-1].end
                ):
                    stack.pop()
                parent = f"c:{stack[-1].key}" if stack else "sec:ribbon"
                text = control.label or control.control_id
                if control.element != "button":
                    text += f"   ({control.element})"
                tree.insert(parent, "end", iid=f"c:{control.key}", text=text, open=True)
                stack.append(control)
        if self.macros:
            section("sec:macros", "Macros", opened=not self.controls)
            for key, macro in self.macros.items():
                module_iid = f"sec:macros/{macro.module}"
                if not tree.exists(module_iid):
                    tree.insert("sec:macros", "end", iid=module_iid, text=macro.module, open=False, tags=("section",))
                tree.insert(module_iid, "end", iid=key, text=macro.name + ("   (ribbon)" if macro.ribbon else ""))
        if self.modules:
            section("sec:modules", "Whole modules", opened=False)
            for key, module in self.modules.items():
                tree.insert("sec:modules", "end", iid=key, text=module.describe())
        if self.forms:
            section("sec:forms", "UserForms", opened=not self.controls)
            for key, form in self.forms.items():
                tree.insert("sec:forms", "end", iid=key, text=form.describe())
        if self.sheets or self.names:
            section("sec:sheets", "Worksheets", opened=False)
            for key, name in self.sheets.items():
                note = "" if name in self.sheets_used else "   (empty)"
                tree.insert("sec:sheets", "end", iid=key, text=name + note)
            if self.names:
                shown = ", ".join(n.removeprefix("_xlnm.") for n in self.names[:4])
                shown += " …" if len(self.names) > 4 else ""
                tree.insert("sec:sheets", "end", iid=NAMES, text=f"Defined names ({len(self.names)}: {shown})")
        if self.startup:
            section("sec:startup", "When the add-in opens and closes", opened=False)
            tree.insert("sec:startup", "end", iid=STARTUP, text=f"Startup and shutdown code   ({self.startup})")
        # The whole list: rows the Find box hides are not among the tree's children.
        self._children: dict[str, tuple[str, ...]] = {}

        def remember(parent: str) -> None:
            self._children[parent] = tree.get_children(parent)
            for iid in self._children[parent]:
                remember(iid)

        remember("")
        self._labels = {iid: tree.item(iid, "text") for iid in self._all_items()}
        self._opened = {iid for iid in self._labels if tree.item(iid, "open")}
        self._parents = {iid: parent for parent, below in self._children.items() for iid in below}
        self._painted: dict[str, tuple] = {}
        self._paint()

    def _all_items(self, parent: str = "") -> list[str]:
        out: list[str] = []
        for iid in self._children[parent]:
            out.append(iid)
            out += self._all_items(iid)
        return out

    def _filter(self) -> None:
        """Show the rows the Find box asks for, with what they are in and what is in them."""
        words = self.find_var.get().casefold().split()

        def visible(iid: str, above: bool) -> bool:
            found = above or all(w in self._labels[iid].casefold() for w in words)
            shown = [child for child in self._children[iid] if visible(child, found and self._checkable(iid))]
            self.tree.set_children(iid, *shown)
            self.tree.item(iid, open=bool(words and shown) or (not words and iid in self._opened))
            return found or bool(shown)

        if not words:
            for iid in self._labels:
                self.tree.set_children(iid, *self._children[iid])
                self.tree.item(iid, open=iid in self._opened)
            self.tree.set_children("", *self._children[""])
        else:
            self.tree.set_children("", *[iid for iid in self._children[""] if visible(iid, False)])

    @staticmethod
    def _checkable(iid: str) -> bool:
        return not iid.startswith("sec:")

    def _included(self, iid: str) -> bool:
        """Copied with something that is ticked: a control inside a control, or a sheet it needs."""
        if iid.startswith("w:"):
            return iid not in self.checked and self.plan is not None and self.sheets[iid] in self.plan.sheets
        parent = self._parents.get(iid, "")
        while parent.startswith("c:"):
            if parent in self.checked:
                return True
            parent = self._parents.get(parent, "")
        return False

    def _paint(self) -> None:
        sections: set[str] = set()  # with something changed in them, seen while they are closed
        for iid in [iid for iid, state in self.states.items() if state == ps.UPDATE]:
            while iid:
                iid = self._parents.get(iid, "")
                sections.add(iid)
        for iid, label in self._labels.items():
            if not self._checkable(iid):
                look = (label, "", ("section", "changed") if iid in sections else ("section",))
            else:
                included = self._included(iid)
                mark = INCLUDED if included else CHECKED if iid in self.checked else UNCHECKED
                state = self.states.get(iid, "")
                note = _STATES.get(state, "comes along" if included and iid.startswith("w:") else "")
                if iid.startswith("w:") and self.sheets[iid].casefold() in self.left_out:
                    note = "left out"
                look = (f"{mark}  {label}", note, ("changed",) if state == ps.UPDATE else ())
            if self._painted.get(iid) != look:
                self._painted[iid] = look
                self.tree.item(iid, text=look[0], values=(look[1],), tags=look[2])

    def check(self, iid: str, on: bool = True, *, refresh: bool = True) -> None:
        if not self._checkable(iid):
            return
        sheet = self.sheets[iid].casefold() if iid.startswith("w:") else ""
        if on and iid not in self.checked:
            self.checked.append(iid)
            self.left_out.discard(sheet)
            if iid.startswith("c:"):
                self.where.setdefault(iid, AUTO)
        elif not on and iid in self.checked:
            self.checked.remove(iid)
        self._paint()
        self._show_place()
        if refresh:
            self.refresh()

    def toggle(self, iid: str) -> None:
        """A click on a row. A sheet that only comes along is left out, or brought back."""
        if iid.startswith("w:") and iid not in self.checked:
            sheet = self.sheets[iid].casefold()
            if self._included(iid):
                self.left_out.add(sheet)
                self.refresh()
                return
            if sheet in self.left_out:
                self.left_out.discard(sheet)
                self.refresh()
                return
        elif self._included(iid):
            return  # with the control it is in
        self.check(iid, iid not in self.checked)

    def select_everything(self, *, refresh: bool = True) -> None:
        """Tick all of it: every tab and group (each going where it was), module, form and the
        startup code, every worksheet that holds something and the defined names. Only one ribbon
        part's controls when the add-in has two (customUI14.xml)."""
        parts = sorted(
            {c.part_path for c in self.controls.values()},
            key=lambda path: not path.lower().endswith("customui14.xml"),
        )
        for iid in self._children.get("sec:ribbon", ()):
            if self.controls[iid[2:]].part_path == parts[0]:
                self.check(iid, True, refresh=False)
        sheets = [key for key, name in self.sheets.items() if name in self.sheets_used]
        for key in [*self.modules, *self.forms, *([STARTUP] if self.startup else []), *sheets,
                    *([NAMES] if self.names else [])]:
            self.check(key, True, refresh=False)
        if refresh:
            self.refresh()

    def _on_click(self, event) -> str | None:
        iid = self.tree.identify_row(event.y)
        if not iid or not self._checkable(iid):
            return None
        if self.tree.identify_element(event.x, event.y) == "Treeitem.indicator":
            return None
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        self.tree.focus_set()
        self.toggle(iid)
        return "break"

    def _toggle_focused(self) -> str:
        iid = self.tree.focus()
        if iid and self._checkable(iid):
            self.toggle(iid)
        return "break"

    # -- where ribbon controls go ------------------------------------------------------------

    def _targets_of(self, iid: str) -> list[ps.PortTarget]:
        if iid not in self._targets:
            self._targets[iid] = self.targets_for(self.controls[iid[2:]])
        return self._targets[iid]

    def set_where(self, iid: str, index: int) -> None:
        self.where[iid] = index
        self._show_place()
        self.refresh()

    def _show_place(self) -> None:
        """The place box follows the selected ribbon control (or the first ticked one)."""
        selected = self.tree.selection()
        iid = selected[0] if selected else ""
        if not (iid.startswith("c:") and iid in self.checked and not self._included(iid)):
            iid = next((k for k in self.checked if k.startswith("c:") and not self._included(k)), "")
        self._focused_control = iid or None
        if not iid:
            self.place.pack_forget()
            return
        if not self.place.winfo_manager():
            self.place.pack(side="top", fill="x", before=self.outcome)
        control = self.controls[iid[2:]]
        targets = self._targets_of(iid)
        self.place_caption.config(text=f"“{control.label or control.control_id}” goes in")
        values = [t.describe(self.show_part) for t in targets]
        index = self.where.get(iid, AUTO)
        self._stay = self.plan is not None and self.plan.outcomes.get(iid) in _STATES and iid in self.plan.places
        if not self._stay and index != AUTO:
            self._stay = self.states.get(iid) is not None and not self.again_var.get()
        if self._stay:
            at = self.plan.places.get(iid, "") if self.plan is not None and index == AUTO else ""
            values.insert(0, "Where it is now" + (f": {at}" if at else ""))
        self.target_box.config(values=values)
        if index == AUTO:
            index = 0 if self._stay else ps.default_target(control, targets)
        elif self._stay:
            index += 1
        if 0 <= index < len(values):
            self.target_box.current(index)
        else:
            self.target_box.set("(its ribbon has no place for it)")

    def _place_changed(self) -> None:
        if self._focused_control is not None:
            index = self.target_box.current() - (1 if self._stay else 0)
            self.where[self._focused_control] = index if index >= 0 else AUTO
            self.refresh()

    # -- the plan ---------------------------------------------------------------------------

    def items(self) -> list[ps.ExportItem] | str:
        """The ticked rows as export items, or why they cannot be."""
        items: list[ps.ExportItem] = []
        for iid in self.checked:
            if iid.startswith("c:"):
                if self._included(iid):
                    continue
                control = self.controls[iid[2:]]
                targets = self._targets_of(iid)
                index = self.where.get(iid, AUTO)
                if not targets or not (index == AUTO or 0 <= index < len(targets)):
                    return (
                        f"This add-in's ribbon has no place a {control.element} can go. Create a "
                        "ribbon in it first (Ribbon → Create Ribbon), or untick "
                        f"“{control.label or control.control_id}”."
                    )
                items.append(ps.ExportItem.of_control(control, None if index == AUTO else targets[index]))
            elif iid.startswith("m:"):
                macro = self.macros[iid]
                items.append(ps.ExportItem.of_macro(macro.module, macro.name))
            elif iid.startswith("mod:"):
                items.append(ps.ExportItem.of_module(self.modules[iid].name))
            elif iid.startswith("f:"):
                items.append(ps.ExportItem.of_form(self.forms[iid].name))
            elif iid == STARTUP:
                items.append(ps.ExportItem.of_startup())
            elif iid.startswith("w:"):
                items.append(ps.ExportItem.of_sheet(self.sheets[iid]))
            elif iid == NAMES:
                items.append(ps.ExportItem.of_names())
        return items

    def _schedule(self) -> None:
        if self._pending is not None:
            self.win.after_cancel(self._pending)
        self._pending = self.win.after(300, self.refresh)

    def refresh(self) -> None:
        """Work out the plan for what is ticked now."""
        if self._pending is not None:
            self.win.after_cancel(self._pending)
            self._pending = None
        items = self.items()
        self._message = ""
        if isinstance(items, str) or not items:
            self._message = items if isinstance(items, str) else "Nothing ticked yet."
            self._wanted = None
            self.plan = None
            self._planned()
            self._work_out()
            return
        options: dict = {}
        if self.again_var.get():
            options["update"] = False
        if self.left_out:
            options["skip_sheets"] = frozenset(self.left_out)
        self._wanted = (items, self.suffix_var.get().strip(), self.group_var.get(), options)
        self._work_out()

    @property
    def busy(self) -> bool:
        return (
            self._thread is not None or self._looking or self._wanted is not None or self._pending is not None
        )

    def _work_out(self) -> None:
        """Do what is wanted next: the plan for what is ticked, then the look at earlier copies."""
        if self._thread is not None:
            self._waiting()
            return  # its end calls this again
        if self._wanted is not None:
            (items, suffix, label, options), self._wanted = self._wanted, None
            self._run(lambda: self.planner(items, suffix, label, **options), self._take_plan)
            self._waiting()
        elif self._earlier is not None:
            earlier, self._earlier = self._earlier, None
            self._run(earlier, self._take_earlier)

    def _run(self, work: Callable[[], ps.PortPlan | None], done: Callable[[ps.PortPlan | None], None]) -> None:
        if self._hold is None:
            done(work())
            self._work_out()
            return
        outcome: list = [None, None]

        def target() -> None:
            try:
                outcome[0] = work()
            except Exception as exc:  # noqa: BLE001 - shown in the dialog
                outcome[1] = exc

        planning = done == self._take_plan
        pause, resume = self._hold
        pause()  # a Tk variable collected on the thread would call into Tk from it
        thread = threading.Thread(target=target, name="vbaae-export-plan", daemon=True)
        if planning:
            self._thread = thread
        else:
            self._looking = True  # ticking something does not wait for this one
        thread.start()

        def poll() -> None:
            if thread.is_alive():
                self.root.after(15, poll)
                return
            resume()
            if planning:
                self._thread = None
            else:
                self._looking = False
            if not self.win.winfo_exists():
                return
            if planning and outcome[1] is not None:
                self._message = f"This cannot be copied: {outcome[1]}"
            done(outcome[0])
            self._work_out()

        self.root.after(15, poll)

    def _waiting(self) -> None:
        if self._hold is not None and self._thread is not None and self.checked:
            self.import_btn.config(state="disabled")
            self.count_label.config(text="Working out what comes along…")

    def _take_plan(self, plan: ps.PortPlan | None) -> None:
        if self._wanted is not None:
            return  # ticked something else meanwhile
        self.plan = plan
        self._planned()

    def _planned(self) -> None:
        """Show ``self.plan``, or ``self._message`` when there is none."""
        plan = self.plan
        if plan is not None and not self.again_var.get():
            known = {**plan.outcomes, **{f"w:{name}": state for name, state in plan.sheets.items()}}
            self.states |= {k: v for k, v in known.items() if k in self._labels and v in _STATES}
        self._paint()
        self._show_place()
        self._show_plan()
        ok = plan is not None and plan.ok
        kinds = {*plan.outcomes.values(), *plan.sheets.values()} if ok and plan is not None else set()
        nothing = ok and kinds == {ps.SAME} and not (plan and (plan.summary or plan.updates))
        updating = ps.UPDATE in kinds or (ps.SAME in kinds and not nothing)
        self.import_btn.config(
            text="Copy and Update" if updating and ps.NEW in kinds else "Update" if updating else "Copy",
            state="normal" if ok and not nothing else "disabled",
        )
        n = len(self.checked)
        self.count_label.config(text="Already up to date: nothing to copy." if nothing else f"{n} ticked" if n else "")

    # -- in words ---------------------------------------------------------------------------

    def _show_plan(self) -> None:
        plan = self.plan
        out: list[tuple[str, tuple[str, ...]]] = []

        def add(head: str, lines: list[str], *tags: str) -> None:
            if not lines:
                return
            out.append((head + "\n", ("head", *tags)))
            shown = lines if self.details_var.get() or len(lines) <= _MAX_LINES + 1 else lines[:_MAX_LINES]
            out.extend((f"{line}\n", ("line",)) for line in shown)
            if len(shown) < len(lines):
                out.append((f"and {len(lines) - len(shown)} more\n", ("line", "muted")))

        if plan is None:
            out.append((self._message + "\n", ("muted",)))
        elif not plan.ok:
            add("This cannot be copied", plan.problems, "warn")
        elif self.details_var.get():
            out.append((plan.describe() + "\n", ()))
        else:
            name = self.target_name
            checks = [w for w in plan.warnings if w not in plan.minor]
            add(f"New in {name}", _plain(plan.summary))
            add(f"Updated in {name}", _plain(plan.updates))
            add("Already up to date", _plain(plan.unchanged))
            if any(f"w:{name}" not in self.checked for name in plan.sheets):
                out.append(("Untick a worksheet in the list to leave it out.\n", ("line", "muted")))
            add("Please check", checks, "warn")
        self.preview.config(state="normal")
        self.preview.delete("1.0", "end")
        for text, tags in out:
            self.preview.insert("end", text, tags)
        self.preview.config(state="disabled")

    # -- what was copied before -------------------------------------------------------------

    def _take_earlier(self, plan: ps.PortPlan | None) -> None:
        if plan is None or not plan.ok:
            return
        self.earlier_plan = plan
        found = {**plan.outcomes, **{f"w:{name}": state for name, state in plan.sheets.items()}}
        for key, state in found.items():
            if key in self._labels and state in _STATES:
                self.states.setdefault(key, state)
        self._paint()
        self._show_place()
        changed = self.earlier_changes()
        if not changed:
            if any(state == ps.SAME for state in found.values()) and not self.checked:
                self.hint.config(text=f"What you copied to {self.target_name} before is up to date there. "
                                      "Tick anything else you want to copy.")
            return
        self.earlier_label.config(text=f"Changed since you copied it: {_listed(changed)}")
        self.update_btn.config(text="Update It" if len(changed) == 1 else "Update All")
        self.earlier_bar.pack(fill="x", side="top", before=self.panes, pady=px(0, 8))

    def earlier_changes(self) -> list[str]:
        """What earlier copies brought that has changed: the outermost rows of it, as shown."""
        plan = self.earlier_plan
        if plan is None:
            return []
        keys = [k for k, state in plan.outcomes.items() if state == ps.UPDATE and k in self._labels]
        keys += [f"w:{n}" for n, state in plan.sheets.items() if state == ps.UPDATE and f"w:{n}" in self._labels]
        shown: list[str] = []
        controls = [k for k in keys if k.startswith("c:")]
        for key in dict.fromkeys(controls or keys):
            above = self._parents.get(key, "")
            if above not in keys:
                shown.append(re.sub(r"\s{3}\(.*", "", self._labels[key]))
        if controls:  # the buttons say it; a sheet or module behind them needs no mention
            return shown
        return shown or ([plan.updates[0]] if plan.updates else [])

    def update_earlier(self) -> None:
        """Bring everything copied before up to date, and nothing else."""
        if self.earlier_plan is not None and self.earlier_plan.ok:
            self.result = self.earlier_plan
            self.win.destroy()

    def confirm(self) -> None:
        if self._pending is not None:
            self.refresh()
        if self._thread is not None or self._wanted is not None:
            return  # the button is off until the plan is there
        if self.plan is None or not self.plan.ok or str(self.import_btn.cget("state")) == "disabled":
            return
        self.result = self.plan
        self.win.destroy()

    def wait(self) -> ps.PortPlan | None:
        theme.present(self.win)
        selected = self.tree.selection()
        if selected:  # with the rows above it, which say where it is
            self.tree.see(selected[0])
            self.tree.yview_scroll(-3, "units")
        self.root.wait_window(self.win)
        return self.result


def _listed(names: list[str], most: int = 4) -> str:
    more = len(names) - most
    return ", ".join(names[:most]) + (f" and {more} more" if more > 0 else "")


def _plain(lines: list[str]) -> list[str]:
    """The plan's lines without what only matters to someone who writes the code."""
    out: list[str] = []
    sheets: list[str] = []
    for line in lines:
        if line.startswith("Library references"):
            continue
        sheet = re.match(r"Worksheet (.+?)(?:, code module \S+)?$", line)
        if sheet is not None:
            sheets.append(sheet.group(1))
            continue
        line = re.sub(r": copied whole from .*|: code and layout copied exactly.*", "", line)
        line = re.sub(r": (\d+) procedure\(s\).*", lambda m: f" ({m.group(1)} macro{'s' * (m.group(1) != '1')})", line)
        out.append(line[:1].upper() + line[1:])
    if sheets:  # before the modules: a template is what one looks for
        code = [n for n, line in enumerate(out) if line.startswith(("Module", "Class", "UserForm"))]
        out.insert(code[0] if code else len(out), f"Worksheet{'s' * (len(sheets) > 1)} {', '.join(sheets)}")
    return out
