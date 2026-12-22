"""Monospaced code editor with line numbers, find/replace, undo (plan 9.4)."""

from __future__ import annotations

import bisect
import difflib
import re
import tkinter as tk
from collections.abc import Callable
from tkinter import ttk

from vba_addin_editor.ui import theme
from vba_addin_editor.ui.highlight import TAGS, Highlighter
from vba_addin_editor.ui.text_context_menu import install_text_context_menu
from vba_addin_editor.ui.theme import px
from vba_addin_editor.ui.widgets import Ground, Tooltip, icon

LINE_SPACING = 2  # pixels above each line
CHANGE_MARK_DELAY_MS = 300
MAX_MARKED_LINES = 20000  # past this, change bars are skipped (diffing would lag typing)


def changed_lines(baseline: str | None, current: str) -> dict[int, str]:
    """1-based line -> "add" or "mod" for lines that differ from ``baseline``."""
    new = current.split("\n")
    if baseline is None:
        return {n: "add" for n in range(1, len(new) + 1)} if current else {}
    if baseline == current:
        return {}
    old = baseline.split("\n")
    marks: dict[int, str] = {}
    # Only the part between the first and the last difference is compared: an
    # edit touches a few lines, and comparing whole modules costs milliseconds.
    # One equal line stays in on each side, for a deletion to be marked on.
    limit = min(len(old), len(new))
    head = 0
    while head < limit and old[head] == new[head]:
        head += 1
    tail = 0
    while tail < limit - head and old[-1 - tail] == new[-1 - tail]:
        tail += 1
    head, tail = max(head - 1, 0), max(tail - 1, 0)
    matcher = difflib.SequenceMatcher(
        None, old[head : len(old) - tail], new[head : len(new) - tail], autojunk=False
    )
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        i1, i2, j1, j2 = i1 + head, i2 + head, j1 + head, j2 + head
        if tag == "insert":
            for n in range(j1, j2):
                marks[n + 1] = "add"
        elif tag == "replace":
            for n in range(j1, j2):
                marks[n + 1] = "mod" if n - j1 < i2 - i1 else "add"
        elif tag == "delete" and j1 < len(new):
            marks.setdefault(j1 + 1, "mod")
    return marks


class CodeEditor(Ground):
    def __init__(self, master, on_change=None, language: str = "vba") -> None:
        super().__init__(master)
        self.on_change = on_change
        self._find_token = ""
        self._view_after = None
        # Change bars in the gutter: lines that differ from what the file holds.
        self.baseline_provider: Callable[[], tuple[bool, str | None]] | None = None
        self._marks: dict[int, str] = {}
        self._marks_after = None
        self._gutter: tuple | None = None  # what the gutter shows, to skip equal redraws
        self.linenumbers = tk.Canvas(self, width=px(44), highlightthickness=0)
        self.text = tk.Text(
            self,
            wrap="none",
            font=theme.code_font(self),
            undo=False,
            tabs=("4c",),
            blockcursor=False,
            spacing1=px(LINE_SPACING),
            insertwidth=2,
        )
        self.vsb = ttk.Scrollbar(
            self, orient="vertical", command=self.text.yview, style="Editor.Vertical.TScrollbar"
        )
        self.hsb = ttk.Scrollbar(
            self, orient="horizontal", command=self.text.xview, style="Editor.Horizontal.TScrollbar"
        )
        self.text.configure(
            yscrollcommand=self._on_yscroll,
            xscrollcommand=theme.autohide(self.hsb, manager="place", relx=0, rely=1, relwidth=1, anchor="sw", in_=self.text),
        )
        self.linenumbers.grid(row=0, column=0, sticky="ns")
        self.text.grid(row=0, column=1, sticky="nsew")
        self.vsb.grid(row=0, column=2, sticky="ns")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self.highlighter = Highlighter(self.text, language)
        self.text.bind("<<Modified>>", self._on_modified, add=True)
        self.text.bind("<KeyRelease>", lambda _e: self._schedule_view_update(), add=True)
        self.text.bind("<ButtonRelease-1>", lambda _e: self._schedule_view_update(), add=True)
        self.text.bind("<B1-Motion>", lambda _e: self._schedule_view_update(), add=True)
        self.text.bind("<Configure>", lambda _e: self._schedule_view_update(), add=True)
        # "break": the window binds the same keys for when focus is elsewhere,
        # and Tk's own Text bindings for them move the cursor / delete a character.
        self.text.event_add("<<Find>>", "<Control-f>")
        self.text.bind("<<Find>>", lambda _e: self._break(self.show_find()))
        self.text.event_add("<<Replace>>", "<Control-h>")
        self.text.bind("<<Replace>>", lambda _e: self._break(self.show_find(replace=True)))
        self.text.bind("<F3>", lambda _e: self._break(self.find_next()))
        self.text.bind("<Shift-F3>", lambda _e: self._break(self.find_next(backwards=True)))
        self.apply_palette()
        # Selection over find matches over syntax colours; the current line underneath all.
        self.text.tag_lower("current_line")
        self.text.tag_raise("sel")
        # Pasting can put back the same characters without their colours.
        self.text.bind("<<Paste>>", lambda _e: self.highlighter.forget(), add=True)
        self.text.bind("<Control-z>", self._on_undo, add=True)
        self.text.bind("<Control-y>", self._on_redo, add=True)
        self.on_undo = None
        self.on_redo = None
        self.context_menu = install_text_context_menu(self.text)

        self.header = None  # optional metadata label set by subclasses (XmlEditor)
        self._build_find_bar()

    def apply_palette(self) -> None:
        """Colour the parts ttk styles do not reach (also after a theme switch)."""
        colors = theme.palette()
        self.linenumbers.configure(background=colors.bg2)
        self.text.configure(
            background=colors.bg2,
            foreground=colors.text,
            insertbackground=colors.text,
            selectbackground=colors.select,
            selectforeground=colors.select_text,
            # Keep the current match visible while the find box has the focus.
            inactiveselectbackground=colors.select,
        )
        self.text.tag_configure("current_line", background=colors.current_line)
        self.text.tag_configure("find_match", background=colors.find_match)
        for tag in TAGS:
            self.text.tag_configure(tag, foreground=getattr(colors, tag))
        self._gutter = None
        self._redraw_line_numbers()

    # -- content ---------------------------------------------------------

    def get_text(self) -> str:
        return self.text.get("1.0", "end-1c")

    def set_text(self, value: str) -> None:
        self.text.delete("1.0", "end")
        self.text.insert("1.0", value)
        self.text.edit_reset()
        self.highlighter.forget()
        self._update_marks()
        self._redraw_line_numbers()

    def goto_line(self, line: int) -> None:
        self.text.mark_set("insert", f"{line}.0")
        self.text.see("insert")

    def goto_position(self, line: int, column: int, length: int = 0) -> None:
        start = f"{line}.{max(column - 1, 0)}"
        self.text.mark_set("insert", start)
        self.text.tag_remove("sel", "1.0", "end")
        if length:
            self.text.tag_add("sel", start, f"{start}+{length}c")
        # Before layout, see() can scroll sideways to the column; start from the left edge.
        self.text.xview_moveto(0)
        self.text.see("insert")

    # -- internals ---------------------------------------------------------

    def _on_modified(self, event) -> None:
        self.text.edit_modified(False)
        self._schedule_view_update()
        self._schedule_marks()
        if self.find_bar.winfo_manager() and self._highlight_after is None:
            self._highlight_after = self.after_idle(self._highlight_matches)
        if self.on_change is not None:
            self.on_change()

    def _schedule_marks(self) -> None:
        if self._marks_after is not None:
            self.after_cancel(self._marks_after)
        self._marks_after = self.after(CHANGE_MARK_DELAY_MS, self._update_marks)

    def _update_marks(self) -> None:
        """Recompute the change bars against the provider's baseline text."""
        if self._marks_after is not None:
            self.after_cancel(self._marks_after)
            self._marks_after = None
        if not self.winfo_exists():
            return
        provided = self.baseline_provider() if self.baseline_provider is not None else (False, None)
        has_baseline, baseline = provided
        current = self.get_text()
        if not has_baseline or current.count("\n") > MAX_MARKED_LINES:
            marks: dict[int, str] = {}
        else:
            marks = changed_lines(baseline, current)
        if marks != self._marks:
            self._marks = marks
            self._schedule_view_update()

    def _on_undo(self, _event=None):
        self.highlighter.forget()
        if self.on_undo is not None:
            self.on_undo()
            return "break"
        return None

    def _on_redo(self, _event=None):
        self.highlighter.forget()
        if self.on_redo is not None:
            self.on_redo()
            return "break"
        return None

    def _on_yscroll(self, first, last) -> None:
        self.vsb.set(first, last)
        self._schedule_view_update()

    def _schedule_view_update(self) -> None:
        """Redraw gutter and colours once the pending scroll or edit has settled."""
        if self._view_after is None:
            self._view_after = self.after_idle(self._redraw_line_numbers)

    def _redraw_line_numbers(self) -> None:
        if self._view_after is not None:
            self.after_cancel(self._view_after)
            self._view_after = None
        if not self.winfo_exists():
            return
        text = self.text
        font = str(text.cget("font"))
        spacing = px(LINE_SPACING)
        linespace = int(self.tk.call("font", "metrics", font, "-linespace")) + spacing
        total = int(text.index("end-1c").split(".")[0])
        digit = int(self.tk.call("font", "measure", font, "0"))
        width = digit * max(len(str(total)), 3) + 3 * digit
        if int(self.linenumbers.cget("width")) != width:
            self.linenumbers.configure(width=width)
        current = int(text.index("insert").split(".")[0])
        first = int(text.index("@0,0").split(".")[0])
        last = first + text.winfo_height() // linespace + 2
        rows = []
        for line in range(first, last + 1):
            dline = text.dlineinfo(f"{line}.0")
            if dline is not None:
                rows.append((line, dline[1], dline[3], line == current, self._marks.get(line)))
        gutter = (width, font, linespace, tuple(rows))
        if gutter != self._gutter:
            self._gutter = gutter
            self._draw_gutter(rows, width, font, spacing)
        # The tag moves with the text; it is set again only when it covers something else.
        wanted = (f"{current}.0", f"{current + 1}.0")
        if tuple(map(str, text.tag_ranges("current_line"))) != wanted:
            text.tag_remove("current_line", "1.0", "end")
            text.tag_add("current_line", *wanted)
        self.highlighter.refresh()
        self.event_generate("<<CursorMove>>")

    def _draw_gutter(self, rows: list[tuple], width: int, font: str, spacing: int) -> None:
        colors = theme.palette()
        canvas = self.linenumbers
        digit = int(self.tk.call("font", "measure", font, "0"))
        canvas.delete("all")
        for line, top, height, current, mark in rows:
            canvas.create_text(
                width - 2 * digit, top + spacing, anchor="ne", text=str(line), font=font,
                fill=colors.muted if current else colors.gutter,
            )
            if mark is not None:
                # Joined to the next line's bar, so a changed block reads as one stroke.
                canvas.create_rectangle(
                    width - px(4), top, width - px(2), top + height, width=0,
                    fill=colors.ok if mark == "add" else colors.warn,
                )

    def cursor_position(self) -> str:
        return self.text.index("insert")

    # -- find / replace ----------------------------------------------------

    @staticmethod
    def _break(_result=None) -> str:
        return "break"

    def _build_find_bar(self) -> None:
        """One find/replace box per editor, floating over the text's top right corner.

        It floats, so opening it moves no line and lays nothing out again.
        """
        self._highlight_after = None
        self.find_var = tk.StringVar(value=self._find_token)
        self.replace_var = tk.StringVar()
        self.match_case = tk.BooleanVar(value=False)
        self.whole_word = tk.BooleanVar(value=False)
        self.find_bar = tk.Frame(self)
        bar = ttk.Frame(self.find_bar, padding=px(8, 7), style="Raised.TFrame")
        bar.pack(padx=1, pady=1)
        self.find_entry = ttk.Entry(bar, textvariable=self.find_var, width=26, style="Raised.TEntry")
        self.find_entry.grid(row=0, column=0, sticky="ew")
        self.find_status = ttk.Label(bar, text="", width=12, anchor="center", style="RaisedFaint.TLabel")
        self.find_status.grid(row=0, column=1, padx=px(4))
        tools = ttk.Frame(bar, style="Raised.TFrame")
        tools.grid(row=0, column=2, sticky="e")
        for text, variable, tip in (("Aa", self.match_case, "Match case"), ("“ ”", self.whole_word, "Whole word")):
            toggle = ttk.Checkbutton(
                tools, text=text, variable=variable, command=self._highlight_matches, style="Raised.Toolbutton",
                takefocus=False,
            )
            toggle.pack(side="left", padx=px(0, 2))
            Tooltip(toggle, tip)
        for glyph, command, tip in (
            ("up", lambda: self.find_next(backwards=True), "Previous match   Shift+Enter"),
            ("down", self.find_next, "Next match   Enter"),
            ("x", self.hide_find, "Close   Esc"),
        ):
            button = ttk.Button(tools, text=icon(glyph), style="RaisedIcon.TButton", command=command, takefocus=False)
            button.pack(side="left")
            Tooltip(button, tip)
        self.replace_entry = ttk.Entry(bar, textvariable=self.replace_var, width=26, style="Raised.TEntry")
        actions = ttk.Frame(bar, style="Raised.TFrame")
        ttk.Button(actions, text="Replace", style="Raised.TButton", command=self.replace_current, takefocus=False).pack(
            side="left", padx=px(4, 0)
        )
        ttk.Button(actions, text="Replace all", style="Raised.TButton", command=self.replace_all, takefocus=False).pack(
            side="left"
        )
        self._replace_actions = actions
        self.find_var.trace_add("write", lambda *_a: self._highlight_matches())
        self.find_entry.bind("<Return>", lambda _e: self._break(self.find_next()))
        self.find_entry.bind("<Shift-Return>", lambda _e: self._break(self.find_next(backwards=True)))
        self.replace_entry.bind("<Return>", lambda _e: self._break(self.replace_current()))
        for widget in (self.find_entry, self.replace_entry):
            widget.bind("<Escape>", lambda _e: self._break(self.hide_find()))
            widget.bind("<F3>", lambda _e: self._break(self.find_next()))
            widget.bind("<Shift-F3>", lambda _e: self._break(self.find_next(backwards=True)))
        self.text.bind("<Escape>", lambda _e: self.hide_find(), add=True)

    def show_find(self, replace: bool = False) -> None:
        """Show the bar (with the replace row if asked) and focus the find box."""
        try:
            selected = self.text.get("sel.first", "sel.last")
        except tk.TclError:
            selected = ""
        if selected and "\n" not in selected:
            self.find_var.set(selected)
        self.find_bar.configure(background=theme.palette().border_strong)
        if replace:
            self.replace_entry.grid(row=1, column=0, sticky="ew", pady=px(6, 0))
            self._replace_actions.grid(row=1, column=1, columnspan=2, sticky="w", pady=px(6, 0))
        else:
            self.replace_entry.grid_remove()
            self._replace_actions.grid_remove()
        self.find_bar.place(in_=self.text, relx=1.0, x=-px(12), y=px(8), anchor="ne")
        self.find_bar.lift()
        self._highlight_matches()
        self.find_entry.focus_set()
        self.find_entry.select_range(0, "end")
        self.find_entry.icursor("end")

    def hide_find(self) -> None:
        if not self.find_bar.winfo_manager():
            return
        self.find_bar.place_forget()
        self.text.tag_remove("find_match", "1.0", "end")
        self.text.focus_set()

    def _matches(self, token: str, content: str) -> list[tuple[int, int]]:
        if not token:
            return []
        pattern = re.escape(token)
        if self.whole_word.get():
            pattern = rf"(?<!\w){pattern}(?!\w)"
        flags = 0 if self.match_case.get() else re.IGNORECASE
        return [(m.start(), m.end()) for m in re.finditer(pattern, content, flags)]

    @staticmethod
    def _indexer(content: str):
        """offset -> Tk "line.column" index, without Tk counting characters."""
        starts = [0] + [m.end() for m in re.finditer("\n", content)]

        def index(offset: int) -> str:
            line = bisect.bisect_right(starts, offset) - 1
            return f"{line + 1}.{offset - starts[line]}"

        return index

    def _highlight_matches(self) -> list[tuple[int, int]]:
        self._highlight_after = None
        self.text.tag_remove("find_match", "1.0", "end")
        token = self.find_var.get()
        content = self.get_text()
        matches = self._matches(token, content)
        if self.find_bar.winfo_manager():
            index = self._indexer(content)
            for start, end in matches[:2000]:
                self.text.tag_add("find_match", index(start), index(end))
            selection = self._selection_offsets()
            if not token:
                self.find_status.config(text="")
            elif not matches:
                self.find_status.config(text="No matches")
            elif selection in matches:
                self.find_status.config(text=f"{matches.index(selection) + 1} of {len(matches)}")
            else:
                self.find_status.config(
                    text=f"{len(matches)} match" + ("es" if len(matches) > 1 else "")
                )
        return matches

    def _selection_offsets(self) -> tuple[int, int] | None:
        try:
            return (
                len(self.text.get("1.0", "sel.first")),
                len(self.text.get("1.0", "sel.last")),
            )
        except tk.TclError:
            return None

    def find_next(self, token: str | None = None, backwards: bool = False) -> bool:
        """Select the next (or previous) match from the cursor, wrapping around."""
        if token is not None:
            self.find_var.set(token)
        token = self.find_var.get()
        if not token:
            return False
        self._find_token = token
        content = self.get_text()
        matches = self._highlight_matches()
        if not matches:
            return False
        try:
            # From the far edge of the selection, so the current match is skipped.
            cursor = len(self.text.get("1.0", "sel.first" if backwards else "sel.last"))
        except tk.TclError:
            cursor = len(self.text.get("1.0", "insert"))
        if backwards:
            position = bisect.bisect_right([end for _start, end in matches], cursor) - 1
        else:
            position = bisect.bisect_left([start for start, _end in matches], cursor)
        position %= len(matches)
        start, end = matches[position]
        index = self._indexer(content)
        self.text.tag_remove("sel", "1.0", "end")
        self.text.tag_add("sel", index(start), index(end))
        self.text.mark_set("insert", index(end))
        self.text.see(index(start))
        self._schedule_view_update()  # once the view has scrolled
        if self.find_bar.winfo_manager():
            self.find_status.config(text=f"{position + 1} of {len(matches)}")
        return True

    def _editable(self) -> bool:
        return str(self.text.cget("state")) != "disabled"

    def replace_current(self) -> bool:
        """Replace the selected match, then move to the next one."""
        token = self.find_var.get()
        if not token or not self._editable():
            return False
        if self._selection_offsets() not in self._matches(token, self.get_text()):
            return self.find_next()
        self.text.delete("sel.first", "sel.last")
        self.text.insert("insert", self.replace_var.get())
        self.find_next()
        return True

    def replace_all(self, token: str | None = None, replacement: str | None = None) -> int:
        """Replace every match in this editor. Returns how many were replaced."""
        if token is not None:
            self.find_var.set(token)
        if replacement is not None:
            self.replace_var.set(replacement)
        token, replacement = self.find_var.get(), self.replace_var.get()
        if not token or not self._editable():
            return 0
        content = self.get_text()
        matches = self._matches(token, content)
        if not matches:
            self._highlight_matches()
            return 0
        index = self._indexer(content)
        # Back to front, so earlier indices stay valid and the view does not jump.
        for start, end in reversed(matches):
            self.text.delete(index(start), index(end))
            self.text.insert(index(start), replacement)
        self._highlight_matches()
        if self.find_bar.winfo_manager():
            self.find_status.config(text=f"Replaced {len(matches)}")
        return len(matches)
