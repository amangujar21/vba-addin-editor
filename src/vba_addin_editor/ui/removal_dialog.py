"""Delete ribbon controls with the code behind them: tick what goes.

Shows a ``removal_service.RemovalPlan``: the controls that are deleted (always),
the modules, class modules and UserForms their code reaches (ticked unless
something else uses them), the procedures only these controls use inside
modules that stay, and the worksheets the code uses (listed only). A ticked row
that other code still needs, or that may not be these controls' code (an
ambiguous callback, a #If block holding other procedures), is marked ⚠; Delete
asks before going ahead with one. The dialog never edits anything: ``wait()`` returns the ticked keys, or
None.

Row keys: ``ctl:<n>`` a deleted control, ``<module>`` (casefolded) a module,
``p:<module.proc>`` a procedure, ``w:<sheet>`` a worksheet. Tests drive it
with ``check(key, on)``, ``select(key)``, ``details()`` and ``confirm()``.
"""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

from vba_addin_editor.services import removal_service as rm
from vba_addin_editor.ui import theme
from vba_addin_editor.version import APP_NAME

CHECKED, UNCHECKED, INCLUDED, LOCKED = "☑", "☐", "▣", "🔒"


class RemovalDialog:
    def __init__(self, root, plan: rm.RemovalPlan, *, title: str = "Delete with Its Code") -> None:
        self.root = root
        self.plan = plan
        self.ticked: set[str] = plan.default_ticks()
        self.result: frozenset[str] | None = None
        self._modules = {c.key: c for c in plan.candidates}
        self._orphans = {o.key: (c, o) for c in plan.candidates for o in c.orphans}
        self._sheets = {f"w:{s.name.casefold()}": s for s in plan.sheets}

        win = self.win = tk.Toplevel(root)
        win.title(title)
        win.transient(root)
        win.geometry("1040x640")
        buttons = ttk.Frame(win, padding=(10, 0, 10, 10))
        buttons.pack(fill="x", side="bottom")  # before the panes: a short window keeps these
        ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="right", padx=4)
        self.delete_btn = ttk.Button(buttons, text="Delete", style="Accent.TButton", command=self.confirm)
        self.delete_btn.pack(side="right")
        self.count_label = ttk.Label(buttons, text="", style="Muted.TLabel")
        self.count_label.pack(side="left")

        head = ttk.Frame(win, padding=(10, 10, 10, 4))
        head.pack(fill="x", side="top")
        what = plan.controls[0].display if len(plan.controls) == 1 else f"{len(plan.controls)} controls"
        ttk.Label(head, text=f"Delete {what}", font=theme.BOLD_FONT).pack(side="left")
        ttk.Label(
            win,
            text="The control goes. Tick the code to delete with it: what other buttons, startup code "
            "or formulas still use starts unticked and is marked ⚠. Nothing is written until Save File; "
            "Ctrl+Z brings it all back.",
            style="Muted.TLabel",
            wraplength=1000,
            justify="left",
            padding=(10, 0, 10, 6),
        ).pack(fill="x", side="top")

        panes = ttk.Panedwindow(win, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=10)
        left = ttk.Frame(panes)
        panes.add(left, weight=1)
        self.tree = ttk.Treeview(left, show="tree", selectmode="browse")
        self.tree.column("#0", width=460, stretch=True)
        sb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<space>", lambda _e: self._toggle_focused())
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._show_details())
        right = ttk.Frame(panes, padding=(10, 0, 0, 0))
        panes.add(right, weight=1)
        self.text = tk.Text(right, wrap="word", width=48, height=20, state="disabled")
        tsb = ttk.Scrollbar(right, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=tsb.set)
        self.text.pack(side="left", fill="both", expand=True)
        tsb.pack(side="right", fill="y")
        colors = theme.palette()
        self.tree.tag_configure("warn", foreground=colors.warn)
        self.tree.tag_configure("muted", foreground=colors.muted)
        self.text.tag_configure("warn", foreground=colors.warn)

        self._fill()
        win.bind("<Escape>", lambda _e: win.destroy())
        self.refresh()
        self.tree.focus_set()

    # -- the list ------------------------------------------------------------------------

    def _fill(self) -> None:
        tree, plan = self.tree, self.plan
        tree.insert("", "end", iid="sec:ribbon", text="Ribbon (deleted)", open=True)
        for n, control in enumerate(plan.controls):
            inside = f", {control.inside} inside" if control.inside else ""
            tree.insert("sec:ribbon", "end", iid=f"ctl:{n}", text=f"✕  {control.display}   ({control.element}{inside})")
        tree.insert("", "end", iid="sec:code", text="Code its callbacks use", open=True)
        if not plan.candidates:
            tree.insert("sec:code", "end", iid="none", text="(no VBA code in this file)", tags=("muted",))
        for c in plan.candidates:
            tree.insert("sec:code", "end", iid=c.key, text=c.name, open=True)
            for o in c.orphans:
                tree.insert(c.key, "end", iid=o.key, text=o.display)
        if plan.sheets:
            tree.insert("", "end", iid="sec:sheets", text="Worksheets the code uses (not deleted)", open=True)
            for key, sheet in self._sheets.items():
                tree.insert("sec:sheets", "end", iid=key, text=sheet.name, tags=("muted",))
        first = next((c.key for c in plan.candidates), "ctl:0")
        if tree.exists(first):
            tree.selection_set(first)
            tree.focus(first)

    def _checkable(self, key: str) -> bool:
        if key in self._modules:
            return self._modules[key].deletable
        if key in self._orphans:
            return self._orphans[key][0].key not in self.ticked
        return False

    def _paint(self) -> None:
        warnings = self.plan.warnings(self.ticked)
        doubts = self.plan.doubts(self.ticked)
        for c in self.plan.candidates:
            if not c.deletable:
                mark, note = LOCKED, "   (can't be deleted)"
            else:
                mark = CHECKED if c.key in self.ticked else UNCHECKED
                note = ""
            if c.key in warnings:
                note += "   ⚠ breaks other code"
            elif c.uncertain:
                note += "   ⚠ its callback is ambiguous"
            elif c.shared:
                note += "   ⚠ used elsewhere"
            elif c.deletable and c.key not in self.ticked and "refers to it" in self.plan.why_kept(c, self.ticked):
                note += "   ⚠ code that stays refers to it"
            tags = ("warn",) if "⚠" in note else ()
            self.tree.item(c.key, text=f"{mark}  {c.name}   ({c.kind_label}){note}", tags=tags)
            for o in c.orphans:
                if c.key in self.ticked:
                    mark, onote = INCLUDED, "   (goes with its module)"
                else:
                    mark = CHECKED if o.key in self.ticked else UNCHECKED
                    if o.key in warnings:
                        onote = "   ⚠ breaks other code"
                    elif o.uncertain:
                        onote = "   ⚠ its callback is ambiguous"
                    elif o.together or o.key in doubts:
                        onote = "   ⚠ takes its #If block with it"
                    else:
                        onote = "   only these controls use it"
                self.tree.item(o.key, text=f"{mark}  {o.display}{onote}", tags=("warn",) if "⚠" in onote else ())

    def check(self, key: str, on: bool = True) -> None:
        key = key.casefold() if not key.startswith(("ctl:", "w:")) else key
        if not self._checkable(key):
            return
        if on:
            self.ticked.add(key)
        else:
            self.ticked.discard(key)
        self.refresh()

    def select(self, key: str) -> None:
        self.tree.selection_set(key)
        self.tree.focus(key)
        self._show_details()

    def _on_click(self, event) -> str | None:
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        if self.tree.identify_element(event.x, event.y) == "Treeitem.indicator":
            return None
        self.select(iid)
        if self._checkable(iid):
            self.check(iid, iid not in self.ticked)
        return "break"

    def _toggle_focused(self) -> str:
        iid = self.tree.focus()
        if iid:
            self.check(iid, iid not in self.ticked)
        return "break"

    # -- the text --------------------------------------------------------------------------

    def details(self, key: str | None = None) -> list[tuple[str, str]]:
        """What the right pane says about row ``key`` (default: the selected one), as
        (text, tag) lines."""
        if key is None:
            selected = self.tree.selection()
            key = selected[0] if selected else ""
        plan, out = self.plan, []
        warnings = plan.warnings(self.ticked)
        if key.startswith("ctl:"):
            control = plan.controls[int(key[4:])]
            out.append((f"{control.display} ({control.element})", ""))
            if control.inside:
                out.append((f"Deleted with the {control.inside} control(s) inside it.", ""))
            if plan.callbacks:
                out.append(("Callbacks: " + ", ".join(plan.callbacks), ""))
        elif key in self._modules:
            c = self._modules[key]
            out.append((f"{c.name} ({c.kind_label})", ""))
            out.append(("Reached through: " + " → ".join(c.reached), ""))
            if c.used:
                out.append(("These controls use: " + ", ".join(c.used), ""))
            if c.unrelated:
                out.append(("Also in it, and deleted with it: " + ", ".join(c.unrelated), ""))
            if c.blocked:
                out.append((f"Can't be deleted: {c.blocked}", "warn"))
            if c.uncertain:
                out.append((f"⚠ Reached {c.uncertain}.", "warn"))
            if c.users:
                out.append(("⚠ Also used by:", "warn"))
                out += [(f"   • {u.describe()}", "warn") for u in c.users]
            for line in warnings.get(key, []):
                if line.startswith("still referred"):
                    out.append((f"⚠ {line}", "warn"))
            if key not in self.ticked and not c.blocked:
                out.append((f"Kept: {plan.why_kept(c, self.ticked)}.", ""))
        elif key in self._orphans:
            c, o = self._orphans[key]
            out.append((o.label, ""))
            why = plan.why_kept(c, self.ticked)
            note = (
                f"Only the deleted controls use this procedure. {c.name} stays ({why}), "
                "so it can be removed from it on its own."
            )
            out.append((note, ""))
            if o.together:
                out.append((f"⚠ It is in a #If block with {', '.join(o.together)}, which goes with it.", "warn"))
            if o.uncertain:
                out.append((f"⚠ Reached {o.uncertain}.", "warn"))
            out += [(f"⚠ {line}", "warn") for line in warnings.get(key, [])]
        elif key in self._sheets:
            sheet = self._sheets[key]
            out.append((f"Worksheet {sheet.name}", ""))
            out.append(("The code uses it. Worksheets are never deleted here.", ""))
            if sheet.users:
                out.append(("Also used by:", ""))
                out += [(f"   • {u.who}", "") for u in sheet.users]
        return out

    def _show_details(self) -> None:
        text = self.text
        text.config(state="normal")
        text.delete("1.0", "end")
        for line, tag in self.details():
            text.insert("end", line + "\n", tag)
        if self.details():
            text.insert("end", "\n" + "─" * 40 + "\n\n")
        text.insert("end", self.plan.describe(self.ticked))
        text.config(state="disabled")

    def refresh(self) -> None:
        self._paint()
        self._show_details()
        modules = sum(1 for k in self.ticked if k in self._modules)
        procs = sum(1 for k in self.ticked if k in self._orphans and self._orphans[k][0].key not in self.ticked)
        parts = [f"{modules} module(s)"] + ([f"{procs} procedure(s)"] if procs else [])
        self.count_label.config(text=" and ".join(parts) + " ticked")

    def confirm(self) -> None:
        names = {c.key: c.name for c in self.plan.candidates}
        names.update({o.key: o.label for o in self.plan.orphans()})
        for found, question in (
            (self.plan.warnings(self.ticked), "Other code still needs what is ticked"),
            (self.plan.doubts(self.ticked), "What is ticked may not be these controls' code"),
        ):
            if not found:
                continue
            lines = [f"• {names[k]}: {line}" for k, why in found.items() for line in why]
            shown = "\n".join(lines[:12]) + ("\n…" if len(lines) > 12 else "")
            if not messagebox.askyesno(
                APP_NAME,
                f"{question}:\n\n{shown}\n\nDelete it anyway?",
                icon="warning",
                parent=self.win,
            ):
                return
        self.result = frozenset(self.ticked)
        self.win.destroy()

    def wait(self) -> frozenset[str] | None:
        self.win.grab_set()
        self.root.wait_window(self.win)
        return self.result
