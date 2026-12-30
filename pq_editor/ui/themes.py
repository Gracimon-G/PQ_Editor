"""
Light and Dark theme palettes and ttk styling helpers for PQ Editor.
Covers root window, Toplevel dialogs, menus, scrollbars, entries, and syntax tags.
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

THEMES: dict[str, dict] = {
    "light": {
        "name": "light",
        "bg": "#F3F2F1",
        "card_bg": "#EAE8E6",
        "fg": "#201F1E",
        "muted_fg": "#605E5C",
        "header_bg": "#0E703C",
        "header_fg": "#FFFFFF",
        "header_sub": "#C8E6C9",
        "badge_bg": "#0B5630",
        "badge_fg": "#FFFFFF",
        "toolbar_bg": "#F3F2F1",
        "sidebar_bg": "#FFFFFF",
        "sidebar_fg": "#201F1E",
        "tree_sel_bg": "#CCE8D8",
        "tree_sel_fg": "#0B5630",
        "gutter_bg": "#F3F2F1",
        "gutter_fg": "#707070",
        "editor_bg": "#FFFFFF",
        "editor_fg": "#000000",
        "editor_insert": "#000000",
        "editor_select": "#ADD6FF",
        "cur_line_bg": "#F5F9F6",
        "bracket_bg": "#D4EDDA",
        "bracket_fg": "#0B5630",
        "qhit_bg": "#FFF2A8",
        "input_bg": "#FFFFFF",
        "input_fg": "#000000",
        "border_color": "#D2D0CE",
        "btn_bg": "#E1DFDD",
        "btn_active": "#EDEBE9",
        "scroll_bg": "#E1DFDD",
        "scroll_trough": "#F3F2F1",
        "menu_active_bg": "#0E703C",
        "menu_active_fg": "#FFFFFF",
        "status_bg": "#F3F2F1",
        "status_fg": "#201F1E",
        "clean_fg": "#0E703C",
        "dirty_fg": "#D83B01",
        "readonly_fg": "#8A6D3B",
        "canvas_bg": "#FFFFFF",
        "line_color": "#707070",
        "line_dim": "#DCDCDC",
        "line_up": "#0E703C",
        "line_down": "#D83B01",
        "node_src_fill": "#E2EFDA",
        "node_src_outline": "#375623",
        "node_dest_fill": "#DDEBF7",
        "node_dest_outline": "#41719C",
        "node_focus_outline": "#D83B01",
        "node_text": "#201F1E",
        "colors": {
            "keyword": "#0000CD",
            "string": "#A31515",
            "comment": "#008000",
            "number": "#098658",
            "atname": "#795E26",
            "find_match": "#FFF2A8",
            "find_active": "#FF8C00",
        },
    },
    "dark": {
        "name": "dark",
        "bg": "#1E1E1E",
        "card_bg": "#2D2D30",
        "fg": "#D4D4D4",
        "muted_fg": "#9A9A9A",
        "header_bg": "#104E2D",
        "header_fg": "#FFFFFF",
        "header_sub": "#A3D9B5",
        "badge_bg": "#0B361F",
        "badge_fg": "#E0E0E0",
        "toolbar_bg": "#252526",
        "sidebar_bg": "#252526",
        "sidebar_fg": "#D4D4D4",
        "tree_sel_bg": "#1F4B32",
        "tree_sel_fg": "#FFFFFF",
        "gutter_bg": "#1E1E1E",
        "gutter_fg": "#858585",
        "editor_bg": "#1E1E1E",
        "editor_fg": "#D4D4D4",
        "editor_insert": "#FFFFFF",
        "editor_select": "#264F78",
        "cur_line_bg": "#262A27",
        "bracket_bg": "#264F38",
        "bracket_fg": "#A3D9B5",
        "qhit_bg": "#5F5010",
        "input_bg": "#2D2D2D",
        "input_fg": "#E0E0E0",
        "border_color": "#4A4A4C",
        "btn_bg": "#333333",
        "btn_active": "#3E3E42",
        "scroll_bg": "#3E3E42",
        "scroll_trough": "#1E1E1E",
        "menu_active_bg": "#0E703C",
        "menu_active_fg": "#FFFFFF",
        "status_bg": "#252526",
        "status_fg": "#D4D4D4",
        "clean_fg": "#6A9955",
        "dirty_fg": "#E5A93C",
        "readonly_fg": "#DCDCAA",
        "canvas_bg": "#1E1E1E",
        "line_color": "#888888",
        "line_dim": "#333333",
        "line_up": "#4EC9B0",
        "line_down": "#CE9178",
        "node_src_fill": "#203A20",
        "node_src_outline": "#3F753F",
        "node_dest_fill": "#1B3047",
        "node_dest_outline": "#36618F",
        "node_focus_outline": "#E5A93C",
        "node_text": "#E0E0E0",
        "colors": {
            "keyword": "#569CD6",
            "string": "#CE9178",
            "comment": "#6A9955",
            "number": "#B5CEA8",
            "atname": "#DCDCAA",
            "find_match": "#495057",
            "find_active": "#E5A93C",
        },
    },
}


def apply_ttk_theme(root: tk.Tk, style: ttk.Style, theme_name: str) -> dict:
    """Configure all ttk styles and root background for the selected theme."""
    t = THEMES.get(theme_name, THEMES["light"])
    root.configure(bg=t["bg"])

    style.configure(".", font=("Segoe UI", 9), background=t["bg"], foreground=t["fg"])
    style.configure("TFrame", background=t["bg"])
    style.configure("TLabel", background=t["bg"], foreground=t["fg"])
    style.configure("Muted.TLabel", background=t["bg"], foreground=t["muted_fg"])
    style.configure("TLabelframe", background=t["bg"], foreground=t["fg"], bordercolor=t["border_color"])
    style.configure("TLabelframe.Label", background=t["bg"], foreground=t["fg"])
    style.configure("TRadiobutton", background=t["bg"], foreground=t["fg"])
    style.map("TRadiobutton", background=[("active", t["bg"])], foreground=[("active", t["fg"])])
    style.configure("TCheckbutton", background=t["bg"], foreground=t["fg"])
    style.map("TCheckbutton", background=[("active", t["bg"])], foreground=[("active", t["fg"])])
    style.configure("TPanedwindow", background=t["border_color"])

    # Header banner
    style.configure("Header.TFrame", background=t["header_bg"])
    style.configure("HeaderTitle.TLabel", background=t["header_bg"], foreground=t["header_fg"], font=("Segoe UI", 13, "bold"))
    style.configure("HeaderSub.TLabel", background=t["header_bg"], foreground=t["header_sub"], font=("Segoe UI", 9))
    style.configure("Badge.TLabel", background=t["badge_bg"], foreground=t["badge_fg"], font=("Segoe UI", 8, "bold"), padding=(6, 2))

    # Toolbar
    style.configure("Toolbar.TFrame", background=t["toolbar_bg"])

    # Treeview sidebar
    style.configure(
        "Sidebar.Treeview",
        background=t["sidebar_bg"],
        foreground=t["sidebar_fg"],
        fieldbackground=t["sidebar_bg"],
        bordercolor=t["border_color"],
        font=("Segoe UI", 9),
        rowheight=24,
    )
    style.map(
        "Sidebar.Treeview",
        background=[("selected", t["tree_sel_bg"])],
        foreground=[("selected", t["tree_sel_fg"])],
    )
    style.configure(
        "Sidebar.Treeview.Heading",
        background=t["toolbar_bg"],
        foreground=t["fg"],
        font=("Segoe UI", 9, "bold"),
        relief="flat",
    )

    # Entries
    style.configure(
        "TEntry",
        fieldbackground=t["input_bg"],
        foreground=t["input_fg"],
        insertcolor=t["input_fg"],
        bordercolor=t["border_color"],
        lightcolor=t["border_color"],
        darkcolor=t["border_color"],
    )
    style.map(
        "TEntry",
        fieldbackground=[("focus", t["input_bg"]), ("!disabled", t["input_bg"])],
        foreground=[("focus", t["input_fg"]), ("!disabled", t["input_fg"])],
    )

    # Buttons & Menubuttons
    style.configure("TButton", background=t["btn_bg"], foreground=t["fg"], bordercolor=t["border_color"])
    style.map("TButton", background=[("active", t["btn_active"])], foreground=[("active", t["fg"])])
    style.configure("TMenubutton", background=t["btn_bg"], foreground=t["fg"], bordercolor=t["border_color"])
    style.map("TMenubutton", background=[("active", t["btn_active"])], foreground=[("active", t["fg"])])

    # Scrollbars
    style.configure("Vertical.TScrollbar", background=t["scroll_bg"], troughcolor=t["scroll_trough"], bordercolor=t["border_color"])
    style.configure("Horizontal.TScrollbar", background=t["scroll_bg"], troughcolor=t["scroll_trough"], bordercolor=t["border_color"])

    # Find & Replace Bar
    style.configure("Find.TFrame", background=t["card_bg"])
    style.configure("Find.TLabel", background=t["card_bg"], foreground=t["fg"])
    style.configure("Find.TCheckbutton", background=t["card_bg"], foreground=t["fg"])
    style.map("Find.TCheckbutton", background=[("active", t["card_bg"])], foreground=[("active", t["fg"])])

    # Status bar
    style.configure("Status.TFrame", background=t["status_bg"])
    style.configure("Status.TLabel", background=t["status_bg"], foreground=t["status_fg"])

    return t


def style_menu(menu: tk.Menu, theme: dict) -> None:
    """Apply active theme palette to a tk.Menu widget."""
    try:
        menu.configure(
            bg=theme["card_bg"],
            fg=theme["fg"],
            activebackground=theme["menu_active_bg"],
            activeforeground=theme["menu_active_fg"],
            disabledforeground=theme["muted_fg"],
        )
    except Exception:
        pass


def style_toplevel(win: tk.Toplevel, theme: dict) -> None:
    """Ensure secondary Toplevel dialogs match the current light/dark background."""
    try:
        win.configure(bg=theme["bg"])
    except Exception:
        pass
