"""
Main application window for PQ Editor.

Improvements over v1:
- Modular composition with MCodeEditorFrame, themes, settings, and graph_window
- Safe Save As state synchronization (updates active file, badge, and Recent Files)
- Dual backup restore: Latest (.bak) and Original Snapshot (.orig.bak)
- Nested Query Groups tree with safe synthetic iids & preserved fold/selection state
- Isolated Query View vs Full Section1.m View toggle
- Read-Only Audit Mode toggle
- Right-click context menu on sidebar queries (Focus Lineage Subgraph, Copy, Export)
- Caps-Lock-safe global shortcuts + persistent user settings + optional Drag & Drop
"""

from __future__ import annotations

import re
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from ..engine import ExcelPowerQuery, PowerQueryError
from ..exporter import export_single_query_markdown, export_workbook_markdown
from ..m_parser import (
    build_dependencies,
    dependencies_to_mermaid,
    filter_subgraph,
    parse_queries,
    query_bodies,
    replace_query_body,
    validate_m_syntax,
)
from ..settings import load_settings, push_recent_file, save_settings
from .editor_widget import MCodeEditorFrame
from .graph_window import open_browser_graph, show_dependencies_canvas
from .themes import THEMES, apply_ttk_theme, style_menu, style_toplevel

FILETYPES = [("Excel workbooks", "*.xlsx *.xlsm *.xlsb"), ("All files", "*.*")]
_SEARCH_PLACEHOLDER = "Search queries…"


class PQEditorApp:
    """Main PQ Editor desktop application controller."""

    def __init__(self, initial_file: str | None = None):
        self.settings = load_settings()
        self._dnd_available = False

        # Optional drag-and-drop via tkinterdnd2 if installed
        try:
            from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore
            self.root: tk.Tk = TkinterDnD.Tk()
            self._dnd_available = True
            self._dnd_files_token = DND_FILES
        except Exception:
            self.root = tk.Tk()
            self._dnd_files_token = None

        self.root.title("PQ Editor — Standalone M Engine & Visualizer")
        try:
            self.root.geometry(self.settings["geometry"])
        except Exception:
            self.root.geometry("1160x780")
        self.root.minsize(880, 560)

        self.style = ttk.Style(self.root)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

        # Application state
        self.pq: ExcelPowerQuery | None = None
        self.loaded_text: str = ""          # Last saved/loaded full Section1.m
        self.full_buffer: str = ""          # Current working full Section1.m (even in isolated view)
        self.queries: list[tuple[str, int]] = []
        self._last_query_names: list[str] = []
        self.active_query: str | None = None
        self._isolated_original_body: str = ""
        self.view_mode: str = self.settings["view_mode"]  # "full" | "isolated"
        self.theme_name: str = self.settings["theme"]
        self._tree_iid_to_query: dict[str, str] = {}
        self._tree_group_open: dict[str, bool] = {}

        self._build_ui()
        self._bind_global_shortcuts()
        self._apply_theme(self.theme_name)
        self._refresh_recent_menu()

        if self._dnd_available and self._dnd_files_token is not None:
            self._setup_drag_drop()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        if initial_file and Path(initial_file).exists():
            self.root.after(50, lambda: self.open_workbook(initial_file))

    # ---------- UI Construction ----------
    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(2, weight=1)

        # 1. Header Banner
        header = ttk.Frame(self.root, style="Header.TFrame", padding=(12, 10, 12, 10))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(1, weight=1)

        ttk.Label(header, text="PQ Editor", style="HeaderTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="Unchained M Engine · Zero Locks, Zero Freezes",
            style="HeaderSub.TLabel",
        ).grid(row=0, column=1, padx=(14, 0), sticky="w")

        hdr_right = ttk.Frame(header, style="Header.TFrame")
        hdr_right.grid(row=0, column=2, sticky="e")

        self.btn_theme = ttk.Button(hdr_right, text="🌙 Dark Mode", command=self._toggle_theme)
        self.btn_theme.pack(side="left", padx=(0, 8))

        self.file_badge = ttk.Label(hdr_right, text="No File Open", style="Badge.TLabel")
        self.file_badge.pack(side="left")

        # 2. Action Toolbar
        tb = ttk.Frame(self.root, style="Toolbar.TFrame", padding=(8, 6, 8, 6))
        tb.grid(row=1, column=0, sticky="ew")

        # Open ▾ (Open + Recent Files)
        self.mb_open = ttk.Menubutton(tb, text="📂 Open ▾")
        self.menu_open = tk.Menu(self.mb_open, tearoff=False)
        self.menu_open.add_command(label="Open Workbook…", command=self._choose_file)
        self.menu_recent = tk.Menu(self.menu_open, tearoff=False)
        self.menu_open.add_cascade(label="Recent Files", menu=self.menu_recent)
        self.mb_open.configure(menu=self.menu_open)
        self.mb_open.grid(row=0, column=0, padx=2)

        # Save ▾
        self.mb_save = ttk.Menubutton(tb, text="💾 Save ▾", state="disabled")
        self.menu_save = tk.Menu(self.mb_save, tearoff=False)
        self.menu_save.add_command(label="Save (in place)        Ctrl+S", command=lambda: self._save(False))
        self.menu_save.add_command(label="Save As New File…", command=lambda: self._save(True))
        self.menu_save.add_separator()
        self.menu_save.add_command(label="🔄 Restore Latest Backup (.bak)", command=lambda: self._restore_backup(False))
        self.menu_save.add_command(label="⏮ Restore Original Snapshot (.orig.bak)", command=lambda: self._restore_backup(True))
        self.menu_save.add_separator()
        self.menu_save.add_command(label="Reload from Disk", command=self._reload)
        self.mb_save.configure(menu=self.menu_save)
        self.mb_save.grid(row=0, column=1, padx=2)

        # Find
        self.btn_find = ttk.Button(
            tb, text="🔍 Find (Ctrl+F)", command=lambda: self.editor_pane.toggle_find_bar(True), state="disabled"
        )
        self.btn_find.grid(row=0, column=2, padx=2)

        # Dependencies ▾
        self.mb_dep = ttk.Menubutton(tb, text="📊 Dependencies ▾", state="disabled")
        self.menu_dep = tk.Menu(self.mb_dep, tearoff=False)
        self.menu_dep.add_command(label="Interactive Canvas View…", command=lambda: self._show_dependencies())
        self.menu_dep.add_command(label="🌐 Web Graph in Browser…", command=lambda: self._open_browser_graph())
        self.menu_dep.add_separator()
        self.menu_dep.add_command(label="Copy Mermaid Code", command=self._copy_mermaid_direct)
        self.menu_dep.add_command(label="Save Mermaid (.mmd)…", command=self._save_mermaid_direct)
        self.mb_dep.configure(menu=self.menu_dep)
        self.mb_dep.grid(row=0, column=3, padx=2)

        # Export ▾
        self.mb_exp = ttk.Menubutton(tb, text="📤 Export ▾", state="disabled")
        self.menu_exp = tk.Menu(self.mb_exp, tearoff=False)
        self.menu_exp.add_command(label="📝 Export Markdown Report (.md)…", command=self._export_markdown_report)
        self.menu_exp.add_separator()
        self.menu_exp.add_command(label="Export Single File… (.m / .pq / .txt / .md)", command=self._export_single)
        self.menu_exp.add_command(label="Export Split (per query)… (.pq / .m / .txt / .md)", command=self._export_split)
        self.mb_exp.configure(menu=self.menu_exp)
        self.mb_exp.grid(row=0, column=4, padx=2)

        # View Mode & Read-Only Controls on right of toolbar
        tb.columnconfigure(5, weight=1)
        self.view_mode_var = tk.StringVar(value=self.view_mode)
        self.btn_view_mode = ttk.Button(
            tb,
            text=self._view_mode_label(),
            command=self._toggle_view_mode,
            state="disabled",
        )
        self.btn_view_mode.grid(row=0, column=6, padx=(8, 4))

        self.read_only_var = tk.BooleanVar(value=self.settings["read_only"])
        self.chk_readonly = ttk.Checkbutton(
            tb, text="🔒 Read-Only", variable=self.read_only_var, command=self._toggle_read_only
        )
        self.chk_readonly.grid(row=0, column=7, padx=4)

        # 3. Main PanedWindow
        paned = ttk.PanedWindow(self.root, orient="horizontal")
        paned.grid(row=2, column=0, sticky="nsew", padx=6, pady=4)

        # --- Left Pane: Sidebar ---
        sidebar_frame = ttk.Frame(paned, padding=(4, 4, 4, 4))
        sidebar_frame.columnconfigure(0, weight=1)
        sidebar_frame.rowconfigure(1, weight=1)
        paned.add(sidebar_frame, weight=1)

        filter_box = ttk.Frame(sidebar_frame)
        filter_box.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        filter_box.columnconfigure(0, weight=1)

        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(filter_box, textvariable=self.search_var)
        self.search_entry.grid(row=0, column=0, sticky="ew")
        self.search_entry.insert(0, _SEARCH_PLACEHOLDER)

        def _on_search_in(_e):
            if self.search_var.get() == _SEARCH_PLACEHOLDER:
                self.search_entry.delete(0, "end")

        def _on_search_out(_e):
            if not self.search_var.get().strip():
                self.search_entry.insert(0, _SEARCH_PLACEHOLDER)

        self.search_entry.bind("<FocusIn>", _on_search_in)
        self.search_entry.bind("<FocusOut>", _on_search_out)
        self.search_entry.bind("<KeyRelease>", lambda _e: self._populate_treeview(force=True))

        ttk.Button(
            filter_box, text="✕", width=3,
            command=lambda: (self.search_var.set(""), self._populate_treeview(force=True)),
        ).grid(row=0, column=1, padx=(2, 0))

        tree_scroll = ttk.Scrollbar(sidebar_frame, orient="vertical")
        self.tree = ttk.Treeview(
            sidebar_frame,
            columns=("destination",),
            show="tree headings",
            selectmode="browse",
            yscrollcommand=tree_scroll.set,
            style="Sidebar.Treeview",
        )
        self.tree.heading("#0", text="Queries / Groups")
        self.tree.heading("destination", text="Excel Destination")
        self.tree.column("#0", width=195, stretch=True)
        self.tree.column("destination", width=145, stretch=True)
        tree_scroll.config(command=self.tree.yview)
        self.tree.grid(row=1, column=0, sticky="nsew")
        tree_scroll.grid(row=1, column=1, sticky="ns")

        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Button-3>", self._on_tree_context_menu)

        # Sidebar context menu
        self.tree_ctx_menu = tk.Menu(self.tree, tearoff=False)

        # --- Right Pane: Code Editor ---
        editor_container = ttk.Frame(paned, padding=(4, 4, 4, 4))
        editor_container.columnconfigure(0, weight=1)
        editor_container.rowconfigure(1, weight=1)
        paned.add(editor_container, weight=4)

        loc_bar = ttk.Frame(editor_container)
        loc_bar.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        loc_bar.columnconfigure(1, weight=1)

        self.current_query_lbl = ttk.Label(loc_bar, text="Section1.m", font=("Segoe UI", 9, "bold"))
        self.current_query_lbl.grid(row=0, column=0, sticky="w")
        self.dest_pill = ttk.Label(loc_bar, text="", style="Muted.TLabel")
        self.dest_pill.grid(row=0, column=1, padx=(10, 0), sticky="w")

        self.wrap_var = tk.BooleanVar(value=self.settings["wrap_text"])
        self.line_nums_var = tk.BooleanVar(value=self.settings["show_line_numbers"])

        ttk.Checkbutton(
            loc_bar, text="Wrap Text", variable=self.wrap_var,
            command=lambda: self.editor_pane.set_wrap(self.wrap_var.get()),
        ).grid(row=0, column=2, padx=4)
        ttk.Checkbutton(
            loc_bar, text="Line Numbers", variable=self.line_nums_var,
            command=lambda: self.editor_pane.set_show_line_numbers(self.line_nums_var.get()),
        ).grid(row=0, column=3, padx=4)

        self.editor_pane = MCodeEditorFrame(
            editor_container,
            font_size=self.settings["font_size"],
            wrap_text=self.settings["wrap_text"],
            show_line_numbers=self.settings["show_line_numbers"],
            on_content_changed=self._on_editor_content_changed,
            on_cursor_moved=self._on_cursor_moved,
            on_font_size_changed=self._on_font_size_changed,
        )
        self.editor_pane.grid(row=1, column=0, sticky="nsew")
        self.editor_pane.set_read_only(self.read_only_var.get())

        # 4. Status Bar
        status_bar = ttk.Frame(self.root, style="Status.TFrame", relief="sunken", padding=(8, 3))
        status_bar.grid(row=3, column=0, sticky="ew")
        status_bar.columnconfigure(0, weight=1)

        self.status_var = tk.StringVar(value="Ready. Click 'Open ▾' to choose an Excel workbook (.xlsx, .xlsm, .xlsb).")
        ttk.Label(status_bar, style="Status.TLabel", textvariable=self.status_var, anchor="w").grid(row=0, column=0, sticky="w")

        self.font_lbl = ttk.Label(status_bar, style="Status.TLabel", text=f"{self.settings['font_size']}pt", anchor="e")
        self.font_lbl.grid(row=0, column=1, padx=(8, 6), sticky="e")

        self.cur_pos_lbl = ttk.Label(status_bar, style="Status.TLabel", text="Ln 1, Col 1", anchor="e")
        self.cur_pos_lbl.grid(row=0, column=2, padx=(6, 6), sticky="e")

        self.dirty_lbl = ttk.Label(status_bar, style="Status.TLabel", text="✓ Clean", anchor="e", font=("Segoe UI", 9, "bold"))
        self.dirty_lbl.grid(row=0, column=3, padx=(4, 8), sticky="e")

    def _bind_global_shortcuts(self) -> None:
        # Bind both lowercase and uppercase so Caps Lock never breaks shortcuts
        for seq in ("<Control-s>", "<Control-S>"):
            self.root.bind(seq, lambda _e: (self._save(False), "break")[1])
        for seq in ("<Control-f>", "<Control-F>"):
            self.root.bind(seq, lambda _e: (self.editor_pane.toggle_find_bar(True, focus_replace=False) if self.pq else None, "break")[1])
        for seq in ("<Control-h>", "<Control-H>"):
            self.root.bind(seq, lambda _e: (self.editor_pane.toggle_find_bar(True, focus_replace=True) if self.pq else None, "break")[1])

    def _setup_drag_drop(self) -> None:
        def _on_drop(event):
            raw = event.data.strip()
            # TkDND wraps paths with spaces in {...}
            if raw.startswith("{") and raw.endswith("}"):
                raw = raw[1:-1]
            else:
                raw = raw.split()[0]
            if Path(raw).suffix.lower() in {".xlsx", ".xlsm", ".xlsb"}:
                self.open_workbook(raw)
            else:
                messagebox.showwarning("Unsupported File", f"Please drop an .xlsx, .xlsm, or .xlsb workbook.\n\nGot: {raw}")

        try:
            self.root.drop_target_register(self._dnd_files_token)
            self.root.dnd_bind("<<Drop>>", _on_drop)
        except Exception:
            pass

    # ---------- Theme & Visual Sync ----------
    def _apply_theme(self, theme_name: str) -> None:
        self.theme_name = theme_name
        t = apply_ttk_theme(self.root, self.style, theme_name)
        self.editor_pane.apply_theme(t)
        for m in (self.menu_open, self.menu_recent, self.menu_save, self.menu_dep, self.menu_exp, self.tree_ctx_menu):
            style_menu(m, t)
        self.btn_theme.config(text="☀️ Light Mode" if theme_name == "dark" else "🌙 Dark Mode")
        self._update_status_indicators()

    def _toggle_theme(self) -> None:
        self._apply_theme("dark" if self.theme_name == "light" else "light")

    def _toggle_read_only(self) -> None:
        ro = self.read_only_var.get()
        self.editor_pane.set_read_only(ro)
        self._update_status_indicators()
        self.status_var.set("Read-Only Audit Mode enabled (edits disabled)." if ro else "Edit Mode enabled.")

    def _view_mode_label(self) -> str:
        return "📄 Single Query" if self.view_mode == "isolated" else "📚 Full Section1.m"

    def _toggle_view_mode(self) -> None:
        if not self.pq:
            return
        self._sync_editor_to_full_buffer()
        self.view_mode = "isolated" if self.view_mode == "full" else "full"
        self.btn_view_mode.config(text=self._view_mode_label())
        if self.view_mode == "isolated":
            target = self.active_query or (self.queries[0][0] if self.queries else None)
            if target:
                self._load_isolated_query(target)
            else:
                self.view_mode = "full"
                self.btn_view_mode.config(text=self._view_mode_label())
        else:
            self.editor_pane.set_text(self.full_buffer, reset_undo=False)
            if self.active_query:
                self._jump_to_query_in_full(self.active_query)
            else:
                self.current_query_lbl.config(text="Section1.m")
                self.dest_pill.config(text="")
        self._update_status_indicators()

    # ---------- Buffer Synchronization (Full vs Isolated) ----------
    def _sync_editor_to_full_buffer(self) -> str:
        """Merge current editor contents into self.full_buffer and return full Section1.m text."""
        if not self.pq:
            return ""
        if self.view_mode == "full":
            self.full_buffer = self.editor_pane.get_text()
        elif self.active_query:
            cur_body = self.editor_pane.get_text()
            if cur_body != self._isolated_original_body:
                self.full_buffer = replace_query_body(self.full_buffer, self.active_query, cur_body)
                self._isolated_original_body = cur_body
        return self.full_buffer

    def _dirty(self) -> bool:
        if not self.pq:
            return False
        current_full = self._sync_editor_to_full_buffer()
        return current_full != self.loaded_text

    def _on_editor_content_changed(self) -> None:
        self._sync_editor_to_full_buffer()
        self._refresh_query_list()
        self._update_status_indicators()

    def _on_cursor_moved(self, line: int, col: int) -> None:
        t = THEMES[self.theme_name]
        self.cur_pos_lbl.config(text=f"Ln {line}, Col {col}", foreground=t["gutter_fg"])

    def _on_font_size_changed(self, size: int) -> None:
        self.font_lbl.config(text=f"{size}pt")

    def _update_status_indicators(self) -> None:
        t = THEMES[self.theme_name]
        if self.read_only_var.get():
            self.dirty_lbl.config(text="🔒 Read-Only", foreground=t["readonly_fg"])
        elif self._dirty():
            self.dirty_lbl.config(text="● Modified", foreground=t["dirty_fg"])
        else:
            self.dirty_lbl.config(text="✓ Clean", foreground=t["clean_fg"])

    def _set_controls_enabled(self, on: bool) -> None:
        st = "normal" if on else "disabled"
        self.mb_save.configure(state=st)
        self.btn_find.configure(state=st)
        self.mb_dep.configure(state=st)
        self.mb_exp.configure(state=st)
        self.btn_view_mode.configure(state=st)
        self.editor_pane.set_enabled(on)

    # ---------- Sidebar Treeview (Nested Groups, Safe IIDs, Preserved State) ----------
    def _refresh_query_list(self, force: bool = False) -> None:
        self.queries = parse_queries(self.full_buffer)
        names = [n for n, _ in self.queries]
        if force or names != self._last_query_names:
            self._last_query_names = names
            self._populate_treeview(force=True)

    def _snapshot_tree_open_state(self) -> None:
        def _walk(parent: str):
            for iid in self.tree.get_children(parent):
                if iid.startswith("grp::"):
                    self._tree_group_open[iid] = bool(self.tree.item(iid, "open"))
                    _walk(iid)
        _walk("")

    def _populate_treeview(self, force: bool = False) -> None:
        self._snapshot_tree_open_state()
        for item in self.tree.get_children():
            self.tree.delete(item)
        self._tree_iid_to_query.clear()

        groups = self.pq.query_groups if self.pq else {}
        destinations = self.pq.query_destinations if self.pq else {}
        filter_text = self.search_var.get().strip().lower()
        if filter_text == _SEARCH_PLACEHOLDER.lower():
            filter_text = ""

        # Group queries by hierarchical folder path (e.g. "Parent / Child")
        by_group: dict[str, list[tuple[str, int]]] = {}
        for name, off in self.queries:
            if filter_text and filter_text not in name.lower():
                continue
            grp = groups.get(name, "Other Queries")
            by_group.setdefault(grp, []).append((name, off))

        created_groups: dict[str, str] = {}

        def _ensure_group_node(group_path: str) -> str:
            if group_path in created_groups:
                return created_groups[group_path]
            segments = [s.strip() for s in group_path.split("/") if s.strip()] or ["Other Queries"]
            parent_iid = ""
            acc = []
            for seg in segments:
                acc.append(seg)
                full_key = " / ".join(acc)
                if full_key not in created_groups:
                    giid = f"grp::{full_key}"
                    is_open = self._tree_group_open.get(giid, True)
                    self.tree.insert(parent_iid, "end", iid=giid, text=f"📁 {seg}", open=is_open)
                    created_groups[full_key] = giid
                parent_iid = created_groups[full_key]
            return parent_iid

        selected_iid: str | None = None
        q_counter = 0
        for grp in sorted(by_group, key=lambda g: (g == "Other Queries", g.lower())):
            grp_iid = _ensure_group_node(grp)
            for name, _off in sorted(by_group[grp], key=lambda x: x[0].lower()):
                dest = destinations.get(name, "Connection Only")
                icon = "📊" if "Table:" in dest else ("📈" if "Pivot" in dest or "Data Model" in dest else "🔗")
                qiid = f"q::{q_counter}"
                q_counter += 1
                self._tree_iid_to_query[qiid] = name
                self.tree.insert(grp_iid, "end", iid=qiid, text=f"{icon} {name}", values=(dest,))
                if name == self.active_query:
                    selected_iid = qiid

        if selected_iid:
            try:
                self.tree.selection_set(selected_iid)
            except tk.TclError:
                pass

    def _on_tree_select(self, _event=None) -> None:
        selected = self.tree.selection()
        if not selected:
            return
        iid = selected[0]
        qname = self._tree_iid_to_query.get(iid)
        if not qname:
            return
        self._select_query(qname)

    def _select_query(self, name: str) -> None:
        if self.view_mode == "isolated":
            self._sync_editor_to_full_buffer()
            self._load_isolated_query(name)
        else:
            self._jump_to_query_in_full(name)

    def _load_isolated_query(self, name: str) -> None:
        bodies = dict(query_bodies(self.full_buffer))
        if name not in bodies:
            return
        self.active_query = name
        self._isolated_original_body = bodies[name]
        self.editor_pane.set_text(bodies[name], reset_undo=True)
        dest = self.pq.query_destinations.get(name, "Connection Only") if self.pq else ""
        self.current_query_lbl.config(text=f"Query (Isolated): {name}")
        self.dest_pill.config(text=f"[{dest}]")
        self.status_var.set(f"Editing query in isolation: {name}")

    def _jump_to_query_in_full(self, name: str) -> None:
        for n, off in self.queries:
            if n == name:
                self.active_query = n
                self.editor_pane.jump_to_offset(off, highlight_line=True)
                dest = self.pq.query_destinations.get(n, "Connection Only") if self.pq else ""
                self.current_query_lbl.config(text=f"Query: {n}")
                self.dest_pill.config(text=f"[{dest}]")
                self.status_var.set(f"Jumped to query: {n}")
                return

    def _on_tree_context_menu(self, event) -> None:
        iid = self.tree.identify_row(event.y)
        if not iid or iid not in self._tree_iid_to_query:
            return
        qname = self._tree_iid_to_query[iid]
        self.tree.selection_set(iid)
        self.tree_ctx_menu.delete(0, "end")
        self.tree_ctx_menu.add_command(
            label=f"📊 Focus Lineage Subgraph ({qname})",
            command=lambda: self._show_dependencies(focus_query=qname),
        )
        self.tree_ctx_menu.add_command(
            label="🌐 Open Lineage Subgraph in Browser",
            command=lambda: self._open_browser_graph(focus_query=qname),
        )
        self.tree_ctx_menu.add_separator()
        self.tree_ctx_menu.add_command(
            label="📋 Copy Query M Code",
            command=lambda: self._copy_single_query(qname),
        )
        self.tree_ctx_menu.add_command(
            label="📤 Export This Query…",
            command=lambda: self._export_one_query(qname),
        )
        try:
            self.tree_ctx_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.tree_ctx_menu.grab_release()

    def _copy_single_query(self, qname: str) -> None:
        self._sync_editor_to_full_buffer()
        bodies = dict(query_bodies(self.full_buffer))
        if qname in bodies:
            self.root.clipboard_clear()
            self.root.clipboard_append(bodies[qname])
            self.status_var.set(f"Copied M code for '{qname}' to clipboard.")

    def _export_one_query(self, qname: str) -> None:
        self._sync_editor_to_full_buffer()
        bodies = dict(query_bodies(self.full_buffer))
        if qname not in bodies:
            return
        safe = re.sub(r"[^\w.\- ]", "_", qname).strip() or "query"
        out = filedialog.asksaveasfilename(
            title=f"Export query '{qname}'",
            defaultextension=".pq",
            initialfile=f"{safe}.pq",
            filetypes=[
                ("Power Query (*.pq)", "*.pq"),
                ("Power Query M (*.m)", "*.m"),
                ("Markdown (*.md)", "*.md"),
                ("Text File (*.txt)", "*.txt"),
                ("All files (*.*)", "*.*"),
            ],
        )
        if out:
            out_path = Path(out)
            if out_path.suffix.lower() == ".md":
                _names, deps, _j, _f = build_dependencies(self.full_buffer)
                grp = self.pq.query_groups.get(qname, "Other Queries") if self.pq else "Other Queries"
                dest = self.pq.query_destinations.get(qname, "Connection Only") if self.pq else "Connection Only"
                content = export_single_query_markdown(
                    qname,
                    bodies[qname],
                    group=grp,
                    destination=dest,
                    upstream=deps.get(qname, set()),
                )
            else:
                content = f"// Power Query: {qname}\n{bodies[qname]}\n"
            out_path.write_text(content, encoding="utf-8")
            self.status_var.set(f"Exported '{qname}' → {out}")

    # ---------- File Operations ----------
    def _refresh_recent_menu(self) -> None:
        self.menu_recent.delete(0, "end")
        recent = self.settings.get("recent_files", [])
        if not recent:
            self.menu_recent.add_command(label="(No recent files)", state="disabled")
            return
        for fp in recent:
            p = Path(fp)
            label = f"{p.name}  —  {p.parent}"
            self.menu_recent.add_command(label=label, command=lambda f=fp: self.open_workbook(f))
        self.menu_recent.add_separator()
        self.menu_recent.add_command(label="Clear Recent List", command=self._clear_recent)

    def _clear_recent(self) -> None:
        self.settings["recent_files"] = []
        save_settings(self.settings)
        self._refresh_recent_menu()

    def _choose_file(self) -> None:
        if self._dirty() and not messagebox.askyesno("Unsaved changes", "Discard unsaved M code changes?"):
            return
        fp = filedialog.askopenfilename(title="Select an Excel workbook", filetypes=FILETYPES)
        if fp:
            self.open_workbook(fp)

    def open_workbook(self, fp: str) -> None:
        try:
            pq = ExcelPowerQuery(fp)
            text = pq.read()
        except PowerQueryError as exc:
            messagebox.showerror("Cannot open", str(exc))
            self.status_var.set(f"Error: {exc}")
            return
        except Exception as exc:
            messagebox.showerror("Unexpected error", repr(exc))
            self.status_var.set(f"Error: {exc}")
            return

        self.pq = pq
        self.loaded_text = text
        self.full_buffer = text
        self.active_query = None
        self._last_query_names = []

        self.file_badge.config(text=pq.path.name)
        self.root.title(f"PQ Editor — {pq.path.name}")
        self._set_controls_enabled(True)
        self._refresh_query_list(force=True)

        if self.view_mode == "isolated" and self.queries:
            self._load_isolated_query(self.queries[0][0])
        else:
            self.view_mode = "full"
            self.btn_view_mode.config(text=self._view_mode_label())
            self.editor_pane.set_text(text, reset_undo=True)
            self.current_query_lbl.config(text="Section1.m")
            self.dest_pill.config(text="")

        push_recent_file(self.settings, pq.path)
        save_settings(self.settings)
        self._refresh_recent_menu()
        self._update_status_indicators()

        n = len(self.queries)
        self.status_var.set(
            f"Loaded {len(text.splitlines())} lines, {n} quer{'y' if n == 1 else 'ies'} from {pq.path.name}"
        )

    def _reload(self) -> None:
        if not self.pq:
            return
        if self._dirty() and not messagebox.askyesno("Discard changes", "Discard unsaved changes and reload from disk?"):
            return
        self.open_workbook(str(self.pq.path))

    def _restore_backup(self, use_original: bool = False) -> None:
        if not self.pq:
            return
        b = self.pq.backups
        bak = b.orig_bak if use_original else b.latest_bak
        label = "original snapshot (.orig.bak)" if use_original else "latest backup (.bak)"
        if not bak.exists():
            messagebox.showinfo("No Backup", f"No {label} exists for this workbook.")
            return
        if messagebox.askyesno(
            "Restore Backup",
            f"Restore workbook from {label}:\n{bak.name}?\n\nThis will replace the current file on disk.",
        ):
            try:
                self.pq.restore_backup(use_original=use_original)
                self.open_workbook(str(self.pq.path))
                messagebox.showinfo("Restored", f"Workbook restored successfully from {bak.name}.")
            except PermissionError:
                messagebox.showerror(
                    "File Locked by Excel",
                    f"Cannot restore '{self.pq.path.name}' because it is currently open in Excel.\n\n"
                    "Please close the file in Excel first, then try restoring again.",
                )
            except Exception as exc:
                messagebox.showerror("Restore Failed", str(exc))

    def _save(self, as_new: bool) -> None:
        if not self.pq:
            return
        if self.read_only_var.get() and not as_new:
            messagebox.showinfo("Read-Only Mode", "Read-Only Audit Mode is enabled.\nDisable 'Read-Only' or use 'Save As New File…'.")
            return

        new_m = self._sync_editor_to_full_buffer()

        # 1. Pre-Save Syntax Validation
        syntax_errors = validate_m_syntax(new_m)
        if syntax_errors:
            msg = "Syntax analysis detected potential issues in your Power Query M code:\n\n"
            msg += "\n".join(f"• {err}" for err in syntax_errors[:6])
            if len(syntax_errors) > 6:
                msg += f"\n... and {len(syntax_errors) - 6} more errors."
            msg += "\n\nSaving invalid M code may cause Excel to fail on open or refresh.\nDo you want to save anyway?"
            if not messagebox.askyesno("Syntax Warning Before Save", msg, icon="warning"):
                m_line = re.search(r"Line (\d+)", syntax_errors[0])
                if m_line and self.view_mode == "full":
                    self.editor_pane.jump_to_line(int(m_line.group(1)))
                return

        # 2. Gentle check if shared query declarations were renamed/added/removed
        old_names = {n for n, _ in parse_queries(self.loaded_text)}
        new_names = {n for n, _ in parse_queries(new_m)}
        if old_names != new_names:
            added = sorted(new_names - old_names)
            removed = sorted(old_names - new_names)
            notes = []
            if added:
                notes.append(f"Added/Renamed: {', '.join(added[:5])}")
            if removed:
                notes.append(f"Removed/Renamed: {', '.join(removed[:5])}")
            warn_msg = (
                "Query declaration names changed compared to the loaded workbook:\n\n"
                + "\n".join(f"• {n}" for n in notes)
                + "\n\nNote: Excel stores Query Groups and Load Connections separately from Section1.m. "
                  "After saving, open the workbook in Excel to verify query connections.\n\nContinue saving?"
            )
            if not messagebox.askyesno("Query Names Changed", warn_msg, icon="warning"):
                return

        out = None
        if as_new:
            out = filedialog.asksaveasfilename(
                title="Save edited workbook as",
                defaultextension=self.pq.path.suffix,
                initialfile=self.pq.path.stem + "_edited" + self.pq.path.suffix,
                filetypes=FILETYPES,
            )
            if not out:
                return

        try:
            dest = self.pq.write(new_m, out_path=out)
        except PermissionError:
            target_name = Path(out).name if out else self.pq.path.name
            messagebox.showerror(
                "File Locked by Excel",
                f"Cannot save to '{target_name}' because the file is currently open and locked by Excel.\n\n"
                f"Please close '{target_name}' in Excel and try saving again,\n"
                f"or use 'Save As New File…' to save your changes to a new file.",
            )
            self.status_var.set(f"Save failed: '{target_name}' is locked by Excel.")
            return
        except PowerQueryError as exc:
            messagebox.showerror("Save failed", str(exc))
            self.status_var.set(f"Save failed: {exc}")
            return
        except Exception as exc:
            messagebox.showerror("Unexpected error", repr(exc))
            self.status_var.set(f"Save failed: {exc}")
            return

        # Properly switch active workbook context on BOTH Save and Save As!
        self.loaded_text = new_m
        self.full_buffer = new_m
        if self.view_mode == "isolated" and self.active_query:
            self._isolated_original_body = self.editor_pane.get_text()
        self.pq = ExcelPowerQuery(str(dest))
        self.file_badge.config(text=self.pq.path.name)
        self.root.title(f"PQ Editor — {self.pq.path.name}")
        push_recent_file(self.settings, dest)
        save_settings(self.settings)
        self._refresh_recent_menu()
        self._refresh_query_list(force=True)
        self._update_status_indicators()

        messagebox.showinfo(
            "Saved",
            f"Power Query updated safely:\n{dest}\n\n"
            "Backups (.orig.bak / .bak) preserved. Open in Excel and Refresh to apply.",
        )
        self.status_var.set(f"Saved safely → {dest.name}")

    # ---------- Exports ----------
    def _export_markdown_report(self) -> None:
        if not self.pq:
            return
        full_text = self._sync_editor_to_full_buffer()
        out = filedialog.asksaveasfilename(
            title="Export Power Query documentation as Markdown (.md)",
            defaultextension=".md",
            initialfile=f"{self.pq.path.stem}_PowerQuery.md",
            filetypes=[
                ("Markdown Documentation (*.md)", "*.md"),
                ("All files (*.*)", "*.*"),
            ],
        )
        if not out:
            return
        try:
            md_doc = export_workbook_markdown(
                self.pq.path.name,
                full_text,
                query_groups=self.pq.query_groups,
                query_destinations=self.pq.query_destinations,
            )
            Path(out).write_text(md_doc, encoding="utf-8")
        except Exception as exc:
            messagebox.showerror("Export failed", repr(exc))
            return
        self.status_var.set(f"Exported Markdown report → {out}")
        messagebox.showinfo("Exported", f"Markdown documentation written to:\n{out}")

    def _export_single(self) -> None:
        if not self.pq:
            return
        full_text = self._sync_editor_to_full_buffer()
        out = filedialog.asksaveasfilename(
            title="Export all M code to one file",
            defaultextension=".m",
            initialfile=f"{self.pq.path.stem}.m",
            filetypes=[
                ("Power Query M (*.m)", "*.m"),
                ("Power Query (*.pq)", "*.pq"),
                ("Markdown Documentation (*.md)", "*.md"),
                ("Text File (*.txt)", "*.txt"),
                ("All files (*.*)", "*.*"),
            ],
        )
        if not out:
            return
        try:
            out_path = Path(out)
            if out_path.suffix.lower() == ".md":
                content = export_workbook_markdown(
                    self.pq.path.name,
                    full_text,
                    query_groups=self.pq.query_groups,
                    query_destinations=self.pq.query_destinations,
                )
            else:
                content = full_text
            out_path.write_text(content, encoding="utf-8")
        except Exception as exc:
            messagebox.showerror("Export failed", repr(exc))
            return
        self.status_var.set(f"Exported single file → {out}")
        messagebox.showinfo("Exported", f"All queries written to:\n{out}")

    def _export_split(self) -> None:
        if not self.pq:
            return
        full_text = self._sync_editor_to_full_buffer()
        bodies = query_bodies(full_text)
        if not bodies:
            messagebox.showinfo("Nothing to split", "No queries were detected.")
            return

        t = THEMES[self.theme_name]
        dlg = tk.Toplevel(self.root)
        dlg.title("Export Split Queries")
        dlg.geometry("380x260")
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()
        style_toplevel(dlg, t)

        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - 380) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 260) // 2
        dlg.geometry(f"+{x}+{y}")

        ttk.Label(dlg, text=f"Export {len(bodies)} queries to separate files", font=("Segoe UI", 10, "bold")).pack(pady=(12, 6))

        ext_frame = ttk.LabelFrame(dlg, text="Select File Extension", padding=10)
        ext_frame.pack(fill="x", padx=16, pady=4)

        ext_var = tk.StringVar(value=".pq")
        ttk.Radiobutton(ext_frame, text=".pq   (Power Query file)", value=".pq", variable=ext_var).pack(anchor="w", pady=2)
        ttk.Radiobutton(ext_frame, text=".m    (Power Query M script)", value=".m", variable=ext_var).pack(anchor="w", pady=2)
        ttk.Radiobutton(ext_frame, text=".md   (Markdown with metadata & code block)", value=".md", variable=ext_var).pack(anchor="w", pady=2)
        ttk.Radiobutton(ext_frame, text=".txt  (Plain text file)", value=".txt", variable=ext_var).pack(anchor="w", pady=2)

        def _do_split():
            ext = ext_var.get()
            dlg.destroy()
            folder = filedialog.askdirectory(title=f"Choose a folder for split {ext} files")
            if not folder:
                return
            dest = Path(folder)
            written = 0
            _names, deps, _j, _f = build_dependencies(full_text) if ext == ".md" else ([], {}, {}, {})
            try:
                for name, rhs in bodies:
                    safe = re.sub(r"[^\w.\- ]", "_", name).strip() or f"query_{written}"
                    if ext == ".md":
                        content = export_single_query_markdown(
                            name,
                            rhs,
                            group=self.pq.query_groups.get(name, "Other Queries"),
                            destination=self.pq.query_destinations.get(name, "Connection Only"),
                            upstream=deps.get(name, set()),
                        )
                    else:
                        content = f"// Power Query: {name}\n{rhs}\n"
                    (dest / f"{safe}{ext}").write_text(content, encoding="utf-8")
                    written += 1
                self.status_var.set(f"Split export → {written} file(s) ({ext}) in {dest}")
                messagebox.showinfo("Exported", f"Wrote {written} {ext} file(s) to:\n{dest}")
            except Exception as exc:
                messagebox.showerror("Split export failed", repr(exc))

        btn_frame = ttk.Frame(dlg)
        btn_frame.pack(fill="x", padx=16, pady=(12, 8))
        ttk.Button(btn_frame, text="Choose Folder & Export…", command=_do_split).pack(side="right", padx=(6, 0))
        ttk.Button(btn_frame, text="Cancel", command=dlg.destroy).pack(side="right")

    # ---------- Dependencies & Graphs ----------
    def _get_dep_data(self, focus_query: str | None = None):
        names, deps, join_details, field_details = build_dependencies(self._sync_editor_to_full_buffer())
        if focus_query:
            names, deps = filter_subgraph(focus_query, names, deps)
        return names, deps, join_details, field_details

    def _copy_mermaid_direct(self) -> None:
        names, deps, join_details, field_details = self._get_dep_data()
        if not names:
            messagebox.showinfo("No queries", "No queries detected to visualize.")
            return
        mmd = dependencies_to_mermaid(names, deps, join_details, field_details)
        self.root.clipboard_clear()
        self.root.clipboard_append(mmd)
        self.status_var.set("Mermaid code copied to clipboard.")
        messagebox.showinfo("Copied", "Mermaid diagram code copied to clipboard!")

    def _save_mermaid_direct(self) -> None:
        names, deps, join_details, field_details = self._get_dep_data()
        if not names:
            messagebox.showinfo("No queries", "No queries detected to visualize.")
            return
        mmd = dependencies_to_mermaid(names, deps, join_details, field_details)
        fp = filedialog.asksaveasfilename(
            title="Save Mermaid diagram",
            defaultextension=".mmd",
            initialfile="query_dependencies.mmd",
            filetypes=[("Mermaid", "*.mmd *.md"), ("Text", "*.txt")],
        )
        if fp:
            Path(fp).write_text(mmd, encoding="utf-8")
            self.status_var.set(f"Mermaid saved → {fp}")

    def _open_browser_graph(self, focus_query: str | None = None) -> None:
        names, deps, join_details, field_details = self._get_dep_data(focus_query)
        if not names:
            messagebox.showinfo("No queries", "No queries detected to visualize.")
            return
        try:
            open_browser_graph(
                names, deps, join_details, field_details,
                theme_name=self.theme_name, title_suffix=focus_query or "",
            )
            self.status_var.set("Opened interactive graph in web browser.")
        except Exception as exc:
            messagebox.showerror("Cannot open browser", str(exc))

    def _show_dependencies(self, focus_query: str | None = None) -> None:
        names, deps, join_details, field_details = self._get_dep_data(focus_query)
        if not names:
            messagebox.showinfo("No queries", "No queries were detected to analyze.")
            return
        show_dependencies_canvas(
            self.root,
            names,
            deps,
            join_details,
            field_details,
            theme_name=self.theme_name,
            on_jump_to_query=self._select_query,
            on_status=self.status_var.set,
            focus_query=focus_query,
        )

    # ---------- Close & Persist Preferences ----------
    def _on_close(self) -> None:
        if self._dirty() and not messagebox.askyesno("Unsaved changes", "Discard unsaved M code changes?"):
            return
        self.settings.update({
            "theme": self.theme_name,
            "geometry": self.root.geometry(),
            "font_size": self.editor_pane.font_size,
            "wrap_text": self.wrap_var.get(),
            "show_line_numbers": self.line_nums_var.get(),
            "view_mode": self.view_mode,
            "read_only": self.read_only_var.get(),
        })
        save_settings(self.settings)
        self.root.destroy()

    def run(self) -> None:
        self.root.mainloop()


def launch_gui(initial_file: str | None = None) -> None:
    app = PQEditorApp(initial_file=initial_file)
    app.run()
