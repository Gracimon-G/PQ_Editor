"""
Reusable M Code Editor widget with:
- Single-pass M syntax highlighting (no URL '//' corruption)
- Synchronized line-number gutter
- Current-line highlight & matching bracket highlight ((), [], {})
- Font zoom (Ctrl+Wheel, Ctrl+Plus, Ctrl+Minus, Ctrl+0)
- Read-Only audit mode toggle
- Atomic Undo grouping for multi-line comment/uncomment & Replace All
- Editor-scoped shortcuts (never fires while typing in Find/Search entries)
- Enhanced Find & Replace bar (Match Case, Whole Word, Regex)
"""

from __future__ import annotations

import re
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Callable

from ..m_parser import tokenize_m
from .themes import THEMES

_OPEN_TO_CLOSE = {"(": ")", "[": "]", "{": "}"}
_CLOSE_TO_OPEN = {")": "(", "]": "[", "}": "{"}


class MCodeEditorFrame(ttk.Frame):
    """Self-contained M code editor pane with gutter, highlighting, and Find/Replace."""

    def __init__(
        self,
        parent: tk.Widget,
        *,
        font_size: int = 10,
        wrap_text: bool = False,
        show_line_numbers: bool = True,
        on_content_changed: Callable[[], None] | None = None,
        on_cursor_moved: Callable[[int, int], None] | None = None,
        on_font_size_changed: Callable[[int], None] | None = None,
    ):
        super().__init__(parent)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        self._theme: dict = THEMES["light"]
        self._font_size = max(7, min(28, font_size))
        self._read_only = False
        self._enabled = False
        self._hl_job: str | None = None
        self._find_matches: list[tuple[str, str]] = []
        self._find_idx = -1
        self._last_find_key: tuple[str, bool, bool, bool] | None = None

        self._on_content_changed = on_content_changed
        self._on_cursor_moved = on_cursor_moved
        self._on_font_size_changed = on_font_size_changed

        # --- Editor + Line Numbers Container ---
        self._ewrap = ttk.Frame(self)
        self._ewrap.grid(row=0, column=0, sticky="nsew")
        self._ewrap.columnconfigure(1, weight=1)
        self._ewrap.rowconfigure(0, weight=1)

        self.line_canvas = tk.Canvas(self._ewrap, width=48, highlightthickness=0)
        self.line_canvas.grid(row=0, column=0, sticky="ns")

        self.text = tk.Text(
            self._ewrap,
            wrap="word" if wrap_text else "none",
            undo=True,
            autoseparators=True,
            maxundo=-1,
            font=("Consolas", self._font_size),
            state="disabled",
            borderwidth=0,
            padx=6,
            pady=4,
        )
        self.text.grid(row=0, column=1, sticky="nsew")

        self._ysb = ttk.Scrollbar(self._ewrap, orient="vertical", command=self.text.yview)
        self._ysb.grid(row=0, column=2, sticky="ns")
        self._xsb = ttk.Scrollbar(self._ewrap, orient="horizontal", command=self.text.xview)
        self._xsb.grid(row=1, column=1, sticky="ew")
        if wrap_text:
            self._xsb.grid_remove()

        self._show_line_numbers = show_line_numbers
        if not show_line_numbers:
            self.line_canvas.grid_remove()

        def _sync_scroll(*args):
            self._ysb.set(*args)
            self.redraw_line_numbers()

        self.text.configure(yscrollcommand=_sync_scroll, xscrollcommand=self._xsb.set)

        # --- Collapsible Find & Replace Bar ---
        self._build_find_bar()

        # --- Bindings (strictly scoped to self.text!) ---
        self._bind_editor_events()

    # ---------- Find & Replace Bar ----------
    def _build_find_bar(self) -> None:
        self.find_frame = ttk.Frame(self, style="Find.TFrame", padding=(8, 6, 8, 6))
        self.find_frame.columnconfigure(1, weight=1)

        ttk.Label(self.find_frame, text="Find:", style="Find.TLabel").grid(row=0, column=0, padx=(0, 4), sticky="e")
        self.find_var = tk.StringVar()
        self.find_entry = ttk.Entry(self.find_frame, textvariable=self.find_var, width=26)
        self.find_entry.grid(row=0, column=1, sticky="ew")

        # Search option checkboxes
        opts = ttk.Frame(self.find_frame, style="Find.TFrame")
        opts.grid(row=0, column=2, padx=(6, 4))
        self._opt_case = tk.BooleanVar(value=False)
        self._opt_word = tk.BooleanVar(value=False)
        self._opt_regex = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text="Aa", variable=self._opt_case, style="Find.TCheckbutton", command=self.do_find).pack(side="left", padx=2)
        ttk.Checkbutton(opts, text="Word", variable=self._opt_word, style="Find.TCheckbutton", command=self.do_find).pack(side="left", padx=2)
        ttk.Checkbutton(opts, text=".*", variable=self._opt_regex, style="Find.TCheckbutton", command=self.do_find).pack(side="left", padx=2)

        self.match_lbl = ttk.Label(self.find_frame, text="", style="Find.TLabel", width=13, anchor="center")
        self.match_lbl.grid(row=0, column=3, padx=2)

        ttk.Button(self.find_frame, text="▲ Prev", width=7, command=lambda: self.find_step(-1)).grid(row=0, column=4, padx=2)
        ttk.Button(self.find_frame, text="▼ Next", width=7, command=lambda: self.find_step(1)).grid(row=0, column=5, padx=2)
        ttk.Button(self.find_frame, text="✕", width=3, command=lambda: self.toggle_find_bar(False)).grid(row=0, column=6, padx=(6, 0))

        ttk.Label(self.find_frame, text="Replace:", style="Find.TLabel").grid(row=1, column=0, padx=(0, 4), pady=(4, 0), sticky="e")
        self.replace_var = tk.StringVar()
        self.replace_entry = ttk.Entry(self.find_frame, textvariable=self.replace_var, width=26)
        self.replace_entry.grid(row=1, column=1, columnspan=2, sticky="ew", pady=(4, 0))

        self._btn_replace_one = ttk.Button(self.find_frame, text="Replace", width=8, command=self.replace_one)
        self._btn_replace_all = ttk.Button(self.find_frame, text="Replace All", width=10, command=self.replace_all)
        self._btn_replace_one.grid(row=1, column=4, padx=2, pady=(4, 0))
        self._btn_replace_all.grid(row=1, column=5, padx=2, pady=(4, 0))

        def _on_find_key(event=None) -> None:
            if event and event.keysym in (
                "Return", "KP_Enter", "Shift_L", "Shift_R", "Control_L",
                "Control_R", "Alt_L", "Alt_R", "Escape", "Up", "Down", "Tab",
            ):
                return
            key = (self.find_var.get(), self._opt_case.get(), self._opt_word.get(), self._opt_regex.get())
            if key != self._last_find_key:
                self._last_find_key = key
                self.do_find()

        self.find_entry.bind("<Return>", lambda e: (self.find_step(1), "break")[1])
        self.find_entry.bind("<Shift-Return>", lambda e: (self.find_step(-1), "break")[1])
        self.find_entry.bind("<KeyRelease>", _on_find_key)
        self.find_entry.bind("<Escape>", lambda e: (self.toggle_find_bar(False), "break")[1])
        self.replace_entry.bind("<Return>", lambda e: (self.replace_one(), "break")[1])
        self.replace_entry.bind("<Escape>", lambda e: (self.toggle_find_bar(False), "break")[1])

    # ---------- Event Bindings ----------
    def _bind_editor_events(self) -> None:
        # Remove Tkinter default Ctrl+/ -> <<SelectAll>>
        try:
            self.winfo_toplevel().event_delete("<<SelectAll>>", "<Control-Key-/>")
        except Exception:
            pass

        # Comment / Uncomment bound ONLY to self.text (never hijacks Search/Find boxes!)
        for seq in ("<Control-slash>", "<Control-Key-slash>", "<Control-KP_Divide>"):
            self.text.bind(seq, self.toggle_comment)
        for seq in (
            "<Control-Shift-slash>",
            "<Control-Shift-Key-slash>",
            "<Control-question>",
            "<Control-Key-question>",
            "<Control-Shift-question>",
            "<Control-Shift-KP_Divide>",
        ):
            self.text.bind(seq, self.uncomment_lines)

        # Font zoom shortcuts
        self.text.bind("<Control-MouseWheel>", self._on_ctrl_wheel)
        self.text.bind("<Control-plus>", lambda e: (self.adjust_font_size(1), "break")[1])
        self.text.bind("<Control-equal>", lambda e: (self.adjust_font_size(1), "break")[1])
        self.text.bind("<Control-minus>", lambda e: (self.adjust_font_size(-1), "break")[1])
        self.text.bind("<Control-0>", lambda e: (self.set_font_size(10), "break")[1])

        # Cursor & modification tracking (includes mouse clicks!)
        self.text.bind("<KeyRelease>", self._on_key_release)
        self.text.bind("<ButtonRelease-1>", self._on_cursor_event)
        self.text.bind("<MouseWheel>", lambda e: self.after_idle(self.redraw_line_numbers))
        self.text.bind("<Configure>", lambda e: self.after_idle(self.redraw_line_numbers))

        # Block edits cleanly in Read-Only mode while still allowing copy & navigation
        self.text.bind("<Key>", self._on_key_press)

    def _on_key_press(self, event) -> str | None:
        if not self._read_only:
            return None
        # Allow navigation, selection, copy (Ctrl+C), Select All (Ctrl+A), Find (Ctrl+F), Zoom
        ctrl = bool(event.state & 0x4)
        nav_keys = {
            "Left", "Right", "Up", "Down", "Home", "End", "Prior", "Next",
            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R", "Escape",
        }
        if event.keysym in nav_keys:
            return None
        if ctrl and event.keysym.lower() in ("c", "a", "f", "h", "s", "0", "plus", "minus", "equal"):
            return None
        return "break"

    def _on_ctrl_wheel(self, event) -> str:
        delta = 1 if event.delta > 0 else -1
        self.adjust_font_size(delta)
        return "break"

    def _on_key_release(self, event=None) -> None:
        self._update_cursor_decorations()
        self.redraw_line_numbers()
        if not self._read_only and self._enabled:
            # Ignore pure navigation keys from triggering full re-highlight
            if event and event.keysym in (
                "Left", "Right", "Up", "Down", "Home", "End", "Prior", "Next",
                "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R", "Caps_Lock",
            ):
                return
            self.schedule_highlight()

    def _on_cursor_event(self, event=None) -> None:
        self._update_cursor_decorations()
        self.redraw_line_numbers()

    # ---------- Public Configuration ----------
    def apply_theme(self, theme: dict) -> None:
        self._theme = theme
        self.text.configure(
            bg=theme["editor_bg"],
            fg=theme["editor_fg"],
            insertbackground=theme["editor_insert"],
            selectbackground=theme["editor_select"],
        )
        self.line_canvas.configure(bg=theme["gutter_bg"])

        # Configure tag priorities: cur_line lowest, then syntax, then bracket/find/sel on top
        self.text.tag_configure("cur_line", background=theme["cur_line_bg"])
        self.text.tag_configure("qhit", background=theme["qhit_bg"])
        for tag, color in theme["colors"].items():
            if tag == "find_match":
                self.text.tag_configure(tag, background=color)
            elif tag == "find_active":
                self.text.tag_configure(tag, background=color, foreground="#FFFFFF")
            else:
                self.text.tag_configure(tag, foreground=color)
        self.text.tag_configure(
            "bracket_match",
            background=theme["bracket_bg"],
            foreground=theme["bracket_fg"],
            font=("Consolas", self._font_size, "bold"),
        )
        self.text.tag_lower("cur_line")
        self.text.tag_raise("find_match")
        self.text.tag_raise("find_active")
        self.text.tag_raise("bracket_match")
        self.text.tag_raise("sel")

        self.redraw_line_numbers()
        self._update_cursor_decorations()
        if self.get_text():
            self.highlight_now()

    def set_enabled(self, on: bool) -> None:
        self._enabled = on
        self.text.configure(state="normal" if on else "disabled")
        self._sync_replace_buttons()

    def set_read_only(self, read_only: bool) -> None:
        self._read_only = read_only
        self._sync_replace_buttons()

    def _sync_replace_buttons(self) -> None:
        can_edit = self._enabled and not self._read_only
        st = "normal" if can_edit else "disabled"
        self._btn_replace_one.configure(state=st)
        self._btn_replace_all.configure(state=st)

    def set_wrap(self, wrap: bool) -> None:
        if wrap:
            self.text.configure(wrap="word")
            self._xsb.grid_remove()
        else:
            self.text.configure(wrap="none")
            self._xsb.grid()
        self.redraw_line_numbers()

    def set_show_line_numbers(self, show: bool) -> None:
        self._show_line_numbers = show
        if show:
            self.line_canvas.grid()
            self.redraw_line_numbers()
        else:
            self.line_canvas.grid_remove()

    def set_font_size(self, size: int) -> None:
        self._font_size = max(7, min(28, size))
        self.text.configure(font=("Consolas", self._font_size))
        self.text.tag_configure("bracket_match", font=("Consolas", self._font_size, "bold"))
        self.redraw_line_numbers()
        if self._on_font_size_changed:
            self._on_font_size_changed(self._font_size)

    def adjust_font_size(self, delta: int) -> None:
        self.set_font_size(self._font_size + delta)

    @property
    def font_size(self) -> int:
        return self._font_size

    # ---------- Text Access ----------
    def get_text(self) -> str:
        return self.text.get("1.0", "end-1c")

    def set_text(self, content: str, reset_undo: bool = True) -> None:
        was_disabled = str(self.text.cget("state")) == "disabled"
        if was_disabled:
            self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.insert("1.0", content)
        if reset_undo:
            self.text.edit_reset()
        if was_disabled and not self._enabled:
            self.text.configure(state="disabled")
        self.highlight_now()
        self.redraw_line_numbers()
        self._update_cursor_decorations()

    def jump_to_offset(self, char_offset: int, highlight_line: bool = True) -> None:
        idx = f"1.0+{char_offset}c"
        self.text.tag_remove("qhit", "1.0", "end")
        if highlight_line:
            self.text.tag_add("qhit", f"{idx} linestart", f"{idx} lineend")
        self.text.see(idx)
        self.text.mark_set("insert", idx)
        self.text.focus_set()
        self._update_cursor_decorations()
        self.redraw_line_numbers()

    def jump_to_line(self, line_no: int) -> None:
        idx = f"{max(1, line_no)}.0"
        self.text.see(idx)
        self.text.mark_set("insert", idx)
        self.text.focus_set()
        self._update_cursor_decorations()
        self.redraw_line_numbers()

    # ---------- Line Numbers & Cursor Decorations ----------
    def redraw_line_numbers(self) -> None:
        if not self._show_line_numbers:
            return
        self.line_canvas.delete("all")
        total_lines = int(self.text.index("end-1c").split(".")[0])
        digits = max(3, len(str(total_lines)))
        gutter_w = max(44, digits * (self._font_size - 1) + 18)
        if int(self.line_canvas.cget("width")) != gutter_w:
            self.line_canvas.configure(width=gutter_w)

        i = self.text.index("@0,0")
        fg = self._theme["gutter_fg"]
        gfont = ("Consolas", max(8, self._font_size - 1))
        while True:
            dline = self.text.dlineinfo(i)
            if dline is None:
                break
            y = dline[1]
            line_num = str(i).split(".")[0]
            self.line_canvas.create_text(
                gutter_w - 8,
                y + dline[3] // 2,
                anchor="e",
                text=line_num,
                fill=fg,
                font=gfont,
            )
            i = self.text.index(f"{i}+1line")

    def _update_cursor_decorations(self) -> None:
        # 1. Current line highlight
        self.text.tag_remove("cur_line", "1.0", "end")
        try:
            pos = self.text.index("insert")
            line_s, col_s = pos.split(".")
            self.text.tag_add("cur_line", f"{line_s}.0", f"{line_s}.end+1c")
            if self._on_cursor_moved:
                self._on_cursor_moved(int(line_s), int(col_s) + 1)
        except Exception:
            return

        # 2. Matching bracket highlight
        self._highlight_matching_bracket(pos)

    def _highlight_matching_bracket(self, insert_idx: str) -> None:
        self.text.tag_remove("bracket_match", "1.0", "end")
        try:
            # Check character immediately before or at cursor
            candidates = [(f"{insert_idx}-1c", self.text.get(f"{insert_idx}-1c")), (insert_idx, self.text.get(insert_idx))]
        except tk.TclError:
            return

        for idx_expr, ch in candidates:
            if ch in _OPEN_TO_CLOSE:
                start = self.text.index(idx_expr)
                match_idx = self._find_matching_bracket(start, ch, _OPEN_TO_CLOSE[ch], forward=True)
                if match_idx:
                    self.text.tag_add("bracket_match", start, f"{start}+1c")
                    self.text.tag_add("bracket_match", match_idx, f"{match_idx}+1c")
                return
            if ch in _CLOSE_TO_OPEN:
                start = self.text.index(idx_expr)
                match_idx = self._find_matching_bracket(start, ch, _CLOSE_TO_OPEN[ch], forward=False)
                if match_idx:
                    self.text.tag_add("bracket_match", start, f"{start}+1c")
                    self.text.tag_add("bracket_match", match_idx, f"{match_idx}+1c")
                return

    def _find_matching_bracket(self, start_idx: str, src_ch: str, tgt_ch: str, *, forward: bool) -> str | None:
        # Bounded window search (±4000 chars) to guarantee instant responsiveness
        if forward:
            chunk = self.text.get(f"{start_idx}+1c", f"{start_idx}+4001c")
            depth = 1
            for offset, c in enumerate(chunk, 1):
                if c == src_ch:
                    depth += 1
                elif c == tgt_ch:
                    depth -= 1
                    if depth == 0:
                        return self.text.index(f"{start_idx}+{offset}c")
        else:
            chunk = self.text.get(f"{start_idx}-4000c", start_idx)
            depth = 1
            for offset, c in enumerate(reversed(chunk), 1):
                if c == src_ch:
                    depth += 1
                elif c == tgt_ch:
                    depth -= 1
                    if depth == 0:
                        return self.text.index(f"{start_idx}-{offset}c")
        return None

    # ---------- Single-Pass Syntax Highlighting ----------
    def highlight_now(self) -> None:
        text = self.get_text()
        for tag in ("comment", "string", "atname", "keyword", "number"):
            self.text.tag_remove(tag, "1.0", "end")
        if not text:
            return
        for start, end, tag in tokenize_m(text):
            self.text.tag_add(tag, f"1.0+{start}c", f"1.0+{end}c")

    def schedule_highlight(self) -> None:
        if self._hl_job:
            self.after_cancel(self._hl_job)
        self._hl_job = self.after(160, self._run_scheduled_update)

    def _run_scheduled_update(self) -> None:
        self._hl_job = None
        self.highlight_now()
        if self._on_content_changed:
            self._on_content_changed()

    # ---------- Comment / Uncomment (Atomic Undo) ----------
    def _selected_line_range(self) -> tuple[int, int, bool]:
        try:
            sel_first = self.text.index("sel.first")
            sel_last = self.text.index("sel.last")
            start_line = int(sel_first.split(".")[0])
            end_line = int(sel_last.split(".")[0])
            if int(sel_last.split(".")[1]) == 0 and end_line > start_line:
                end_line -= 1
            return start_line, end_line, True
        except tk.TclError:
            cur_line = int(self.text.index("insert").split(".")[0])
            return cur_line, cur_line, False

    def toggle_comment(self, event=None) -> str:
        if self._read_only or not self._enabled:
            return "break"
        start_line, end_line, had_selection = self._selected_line_range()
        lines = [self.text.get(f"{l}.0", f"{l}.end") for l in range(start_line, end_line + 1)]
        all_commented = all((not s.strip()) or s.lstrip().startswith("//") for s in lines)

        new_lines = [
            re.sub(r"^(\s*)//\s?", r"\1", s) if all_commented else f"// {s}"
            for s in lines
        ]
        self._replace_line_block_atomic(start_line, end_line, new_lines, had_selection)
        return "break"

    def uncomment_lines(self, event=None) -> str:
        if self._read_only or not self._enabled:
            return "break"
        start_line, end_line, had_selection = self._selected_line_range()
        lines = [self.text.get(f"{l}.0", f"{l}.end") for l in range(start_line, end_line + 1)]
        new_lines = [re.sub(r"^(\s*)//\s?", r"\1", s) for s in lines]
        if new_lines != lines:
            self._replace_line_block_atomic(start_line, end_line, new_lines, had_selection)
        return "break"

    def _replace_line_block_atomic(
        self, start_line: int, end_line: int, new_lines: list[str], keep_selection: bool
    ) -> None:
        self.text.edit_separator()
        self.text.configure(autoseparators=False)
        try:
            self.text.delete(f"{start_line}.0", f"{end_line}.end")
            self.text.insert(f"{start_line}.0", "\n".join(new_lines))
        finally:
            self.text.configure(autoseparators=True)
            self.text.edit_separator()

        if keep_selection:
            self.text.tag_remove("sel", "1.0", "end")
            self.text.tag_add("sel", f"{start_line}.0", f"{end_line}.end")

        self.schedule_highlight()
        self.redraw_line_numbers()
        self._update_cursor_decorations()

    # ---------- Find / Replace Logic ----------
    def toggle_find_bar(self, show: bool, focus_replace: bool = False) -> None:
        if show:
            self.find_frame.grid(row=1, column=0, sticky="ew", pady=(4, 0))
            # Pre-fill with active selection if single-line
            try:
                sel = self.text.get("sel.first", "sel.last")
                if sel and "\n" not in sel and len(sel) <= 120:
                    self.find_var.set(sel)
            except tk.TclError:
                pass
            target = self.replace_entry if focus_replace else self.find_entry
            target.focus_set()
            target.select_range(0, "end")
            self._last_find_key = (
                self.find_var.get(),
                self._opt_case.get(),
                self._opt_word.get(),
                self._opt_regex.get(),
            )
            self.do_find()
        else:
            self.find_frame.grid_remove()
            self.text.tag_remove("find_match", "1.0", "end")
            self.text.tag_remove("find_active", "1.0", "end")
            self.text.focus_set()

    def _compile_find_regex(self) -> re.Pattern | None:
        term = self.find_var.get()
        if not term:
            return None
        flags = 0 if self._opt_case.get() else re.IGNORECASE
        pattern = term if self._opt_regex.get() else re.escape(term)
        if self._opt_word.get():
            pattern = r"\b" + pattern + r"\b"
        try:
            return re.compile(pattern, flags)
        except re.error:
            return None

    def do_find(self) -> None:
        self.text.tag_remove("find_match", "1.0", "end")
        self.text.tag_remove("find_active", "1.0", "end")
        self._find_matches = []
        self._find_idx = -1

        term = self.find_var.get()
        if not term:
            self.match_lbl.config(text="")
            return

        rx = self._compile_find_regex()
        if rx is None:
            self.match_lbl.config(text="Invalid regex")
            return

        content = self.get_text()
        for m in rx.finditer(content):
            if m.start() == m.end():
                continue
            pos = self.text.index(f"1.0+{m.start()}c")
            end = self.text.index(f"1.0+{m.end()}c")
            self.text.tag_add("find_match", pos, end)
            self._find_matches.append((pos, end))

        if self._find_matches:
            self._find_idx = 0
            self._highlight_active_find()
        else:
            self.match_lbl.config(text="0 matches")

    def _highlight_active_find(self) -> None:
        if 0 <= self._find_idx < len(self._find_matches):
            self.text.tag_remove("find_active", "1.0", "end")
            pos, end = self._find_matches[self._find_idx]
            self.text.tag_add("find_active", pos, end)
            self.text.see(pos)
            self.text.mark_set("insert", pos)
            self.match_lbl.config(text=f"{self._find_idx + 1} of {len(self._find_matches)}")
            self._update_cursor_decorations()
            self.redraw_line_numbers()
        else:
            self.match_lbl.config(text=f"{len(self._find_matches)} matches")

    def find_step(self, direction: int) -> None:
        if not self._find_matches:
            self.do_find()
            if not self._find_matches:
                return
        self._find_idx = (self._find_idx + direction) % len(self._find_matches)
        self._highlight_active_find()

    def replace_one(self) -> None:
        if self._read_only or not self._enabled:
            return
        if not self._find_matches or not (0 <= self._find_idx < len(self._find_matches)):
            return
        pos, end = self._find_matches[self._find_idx]
        rep = self.replace_var.get()
        self.text.edit_separator()
        self.text.delete(pos, end)
        self.text.insert(pos, rep)
        self.text.edit_separator()
        prev_idx = self._find_idx
        self.do_find()
        if self._find_matches:
            self._find_idx = min(prev_idx, len(self._find_matches) - 1)
            self._highlight_active_find()
        self.schedule_highlight()

    def replace_all(self) -> None:
        if self._read_only or not self._enabled:
            return
        rx = self._compile_find_regex()
        if rx is None:
            return
        rep = self.replace_var.get()
        content = self.get_text()
        matches = list(rx.finditer(content))
        if not matches:
            return

        # Preserve scroll & cursor position and group into a single Undo step
        yview = self.text.yview()
        cur_pos = self.text.index("insert")

        self.text.edit_separator()
        self.text.configure(autoseparators=False)
        try:
            for m in reversed(matches):
                start = f"1.0+{m.start()}c"
                end = f"1.0+{m.end()}c"
                replacement = m.expand(rep) if self._opt_regex.get() else rep
                self.text.delete(start, end)
                self.text.insert(start, replacement)
        finally:
            self.text.configure(autoseparators=True)
            self.text.edit_separator()

        try:
            self.text.mark_set("insert", cur_pos)
            self.text.yview_moveto(yview[0])
        except tk.TclError:
            pass

        self.do_find()
        self.schedule_highlight()
        messagebox.showinfo("Replace All", f"Replaced {len(matches)} occurrence(s).")
