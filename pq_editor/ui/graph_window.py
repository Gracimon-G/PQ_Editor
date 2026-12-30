"""
Interactive dependency graph visualizations:
1. In-app Tkinter Canvas (pan, zoom, Fit-to-View, Reset 100%, click-to-highlight upstream/downstream, double-click jump)
2. Browser Mermaid.js Web Graph (dark/light theme aware, local offline assets/mermaid.min.js support,
   graceful offline fallback message, and automatic temp HTML cleanup on exit)
"""

from __future__ import annotations

import atexit
import html
import sys
import tempfile
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from ..m_parser import compute_layers, dependencies_to_mermaid
from .themes import THEMES, style_toplevel

_TEMP_GRAPH_FILES: list[Path] = []


def _cleanup_temp_graphs() -> None:
    for p in _TEMP_GRAPH_FILES:
        try:
            if p.exists():
                p.unlink()
        except OSError:
            pass
    _TEMP_GRAPH_FILES.clear()


atexit.register(_cleanup_temp_graphs)


def _find_local_mermaid_js() -> str | None:
    """Return local mermaid.min.js content if bundled under assets/ (supports PyInstaller _MEIPASS)."""
    candidates: list[Path] = []
    if getattr(sys, "_MEIPASS", None):
        candidates.append(Path(sys._MEIPASS) / "assets" / "mermaid.min.js")
    base = Path(__file__).resolve().parent.parent.parent
    candidates.append(base / "assets" / "mermaid.min.js")
    for p in candidates:
        if p.exists():
            try:
                return p.read_text(encoding="utf-8")
            except OSError:
                continue
    return None


def open_browser_graph(
    names: list[str],
    deps: dict[str, set[str]],
    join_details: dict,
    field_details: dict,
    *,
    theme_name: str = "light",
    title_suffix: str = "",
) -> str:
    """Render Mermaid diagram into a temporary HTML file and open it in the default browser."""
    mmd = dependencies_to_mermaid(names, deps, join_details, field_details)
    is_dark = theme_name == "dark"
    bg = "#1E1E1E" if is_dark else "#FAF9F8"
    fg = "#E0E0E0" if is_dark else "#201F1E"
    card_bg = "#252526" if is_dark else "#FFFFFF"
    muted = "#9A9A9A" if is_dark else "#605E5C"
    mmd_theme = "dark" if is_dark else "default"

    local_js = _find_local_mermaid_js()
    if local_js:
        mermaid_script = f"<script>{local_js}</script>"
    else:
        mermaid_script = '<script src="https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"></script>'

    heading = f"PQ Editor — Dataflow & Table Joins{f' ({title_suffix})' if title_suffix else ''}"

    html_code = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <title>{html.escape(heading)}</title>
    {mermaid_script}
    <style>
        body {{
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
            margin: 0; padding: 24px; background: {bg}; color: {fg};
        }}
        .header {{
            display: flex; align-items: center; justify-content: space-between;
            border-bottom: 2px solid #0E703C; padding-bottom: 12px; margin-bottom: 20px;
        }}
        h2 {{ margin: 0; color: {'#6FCF97' if is_dark else '#0E703C'}; font-weight: 600; }}
        .badge {{
            background: #0E703C; color: white; padding: 5px 12px; border-radius: 14px;
            font-size: 13px; font-weight: bold;
        }}
        .card {{
            background: {card_bg}; padding: 20px; border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.18); overflow: auto; min-height: 480px;
        }}
        .offline-warn {{
            display: none; margin-bottom: 14px; padding: 12px 16px; border-radius: 6px;
            background: #FFF4CE; color: #5C4700; border-left: 4px solid #D83B01; font-size: 13px;
        }}
        .legend {{
            margin-top: 15px; font-size: 12px; color: {muted}; display: flex; gap: 20px; flex-wrap: wrap;
        }}
        .legend span {{ display: inline-flex; align-items: center; gap: 6px; }}
        .box-src {{ width: 14px; height: 14px; background: #E2EFDA; border: 1.5px solid #375623; border-radius: 3px; }}
        .box-mid {{ width: 14px; height: 14px; background: #F8F9FA; border: 1.5px solid #0E703C; border-radius: 3px; }}
    </style>
</head>
<body>
    <div class="header">
        <h2>{html.escape(heading)}</h2>
        <span class="badge">{len(names)} Queries &bull; {sum(len(v) for v in deps.values())} Connections</span>
    </div>
    <div id="offlineWarn" class="offline-warn">
        <strong>Offline Mode Detected:</strong> Could not load Mermaid.js from CDN. Showing raw Mermaid diagram code below (you can place <code>mermaid.min.js</code> in <code>assets/</code> for full offline rendering, or use the built-in Canvas View).
    </div>
    <div class="card">
        <pre class="mermaid">
{html.escape(mmd)}
        </pre>
    </div>
    <div class="legend">
        <span><div class="box-src"></div> Source Queries (No upstream)</span>
        <span><div class="box-mid"></div> Derived / Transformed Queries</span>
        <span>Edges annotated with Join Kind, Append &amp; Key Fields</span>
    </div>
    <script>
        if (typeof mermaid !== 'undefined') {{
            mermaid.initialize({{ startOnLoad: true, theme: '{mmd_theme}', flowchart: {{ curve: 'basis', useMaxWidth: false }} }});
        }} else {{
            document.getElementById('offlineWarn').style.display = 'block';
        }}
    </script>
</body>
</html>"""

    tmp = tempfile.NamedTemporaryFile("w", delete=False, suffix=".html", prefix="pq_graph_", encoding="utf-8")
    tmp.write(html_code)
    tmp.close()
    tmp_path = Path(tmp.name).resolve()
    _TEMP_GRAPH_FILES.append(tmp_path)
    webbrowser.open(tmp_path.as_uri())
    return str(tmp_path)


def show_dependencies_canvas(
    root: tk.Tk,
    names: list[str],
    deps: dict[str, set[str]],
    join_details: dict,
    field_details: dict,
    *,
    theme_name: str,
    on_jump_to_query: Callable[[str], None],
    on_status: Callable[[str], None],
    focus_query: str | None = None,
) -> None:
    """Open the interactive Tkinter dependency canvas window."""
    t = THEMES.get(theme_name, THEMES["light"])
    win = tk.Toplevel(root)
    title = f"PQ Editor — Lineage: {focus_query}" if focus_query else "PQ Editor — Query Dependencies"
    win.title(title)
    win.geometry("1000x660")
    win.minsize(640, 440)
    style_toplevel(win, t)
    win.columnconfigure(0, weight=1)
    win.rowconfigure(1, weight=1)

    top = ttk.Frame(win, padding=(10, 8, 10, 6))
    top.grid(row=0, column=0, sticky="ew")
    top.columnconfigure(0, weight=1)

    edges_count = sum(len(v) for v in deps.values())
    ttk.Label(
        top,
        text=f"{len(names)} queries · {edges_count} connections  (Click node: highlight lineage · Drag: pan · Wheel: zoom · Double-click: jump)",
        font=("Segoe UI", 9),
    ).grid(row=0, column=0, sticky="w")

    mermaid = dependencies_to_mermaid(names, deps, join_details, field_details)

    def _copy_mermaid():
        win.clipboard_clear()
        win.clipboard_append(mermaid)
        on_status("Mermaid copied to clipboard.")

    def _save_mermaid():
        fp = filedialog.asksaveasfilename(
            parent=win,
            title="Save Mermaid diagram",
            defaultextension=".mmd",
            initialfile="query_dependencies.mmd",
            filetypes=[("Mermaid", "*.mmd *.md"), ("Text", "*.txt")],
        )
        if fp:
            Path(fp).write_text(mermaid, encoding="utf-8")
            on_status(f"Mermaid saved → {fp}")

    def _open_web():
        try:
            open_browser_graph(
                names, deps, join_details, field_details,
                theme_name=theme_name, title_suffix=focus_query or "",
            )
            on_status("Opened interactive graph in web browser.")
        except Exception as exc:
            messagebox.showerror("Cannot open browser", str(exc), parent=win)

    cwrap = ttk.Frame(win, padding=(10, 0, 10, 10))
    cwrap.grid(row=1, column=0, sticky="nsew")
    cwrap.columnconfigure(0, weight=1)
    cwrap.rowconfigure(0, weight=1)

    canvas = tk.Canvas(cwrap, bg=t["canvas_bg"], highlightthickness=0)
    canvas.grid(row=0, column=0, sticky="nsew")
    cv = ttk.Scrollbar(cwrap, orient="vertical", command=canvas.yview)
    cv.grid(row=0, column=1, sticky="ns")
    ch = ttk.Scrollbar(cwrap, orient="horizontal", command=canvas.xview)
    ch.grid(row=1, column=0, sticky="ew")
    canvas.configure(yscrollcommand=cv.set, xscrollcommand=ch.set)

    # Layered layout calculation
    layers = compute_layers(names, deps)
    by_layer: dict[int, list[str]] = {}
    for n in names:
        by_layer.setdefault(layers[n], []).append(n)

    COLW, ROWH, PADX, PADY, H = 260, 70, 50, 40, 36
    base_pos: dict[str, tuple[float, float, float, float]] = {}
    for lvl in sorted(by_layer):
        for row, n in enumerate(by_layer[lvl]):
            w = max(115, len(n) * 9 + 30)
            base_pos[n] = (PADX + lvl * COLW, PADY + row * ROWH, w, H)

    # Track items for interactive highlighting & clean reset/fit
    edge_items: list[tuple[int, str, str]] = []  # (line_id, src_name, dst_name)
    node_tag: dict[str, str] = {}
    node_rects: dict[str, int] = {}
    zoom_state = {"scale": 1.0, "selected": None}

    def _draw_all() -> None:
        canvas.delete("all")
        edge_items.clear()
        node_tag.clear()
        node_rects.clear()
        zoom_state["scale"] = 1.0

        # Draw edges
        for n in names:
            for d in sorted(deps.get(n, ())):
                if d not in base_pos or n not in base_pos:
                    continue
                x1, y1, w1, h1 = base_pos[d]
                x2, y2, w2, h2 = base_pos[n]
                sx, sy = x1 + w1, y1 + h1 / 2
                ex, ey = x2, y2 + h2 / 2
                mx = (sx + ex) / 2 if ex > sx else sx + 25
                lid = canvas.create_line(
                    sx, sy, mx, sy, mx, ey, ex, ey,
                    arrow="last", fill=t["line_color"], width=1.6,
                    joinstyle="miter", capstyle="projecting", tags=("edge",),
                )
                edge_items.append((lid, d, n))

        # Draw nodes
        for i, n in enumerate(names):
            x, y, w, h = base_pos[n]
            is_src = not deps.get(n)
            fill = t["node_src_fill"] if is_src else t["node_dest_fill"]
            outline = t["node_focus_outline"] if n == focus_query else (
                t["node_src_outline"] if is_src else t["node_dest_outline"]
            )
            tag = f"node{i}"
            node_tag[tag] = n
            rid = canvas.create_rectangle(
                x, y, x + w, y + h,
                fill=fill, outline=outline, width=2.4 if n == focus_query else 1.8,
                tags=(tag, "node"),
            )
            node_rects[n] = rid
            canvas.create_text(
                x + w / 2, y + h / 2,
                text=n, font=("Segoe UI", 9, "bold"), fill=t["node_text"],
                tags=(tag, "node"),
            )
            canvas.tag_bind(tag, "<Enter>", lambda e: canvas.configure(cursor="hand2"))
            canvas.tag_bind(tag, "<Leave>", lambda e: canvas.configure(cursor=""))

        _update_scrollregion()
        if focus_query:
            _highlight_node(focus_query)

    def _update_scrollregion() -> None:
        bbox = canvas.bbox("all")
        if bbox:
            canvas.configure(scrollregion=(bbox[0] - 40, bbox[1] - 40, bbox[2] + 40, bbox[3] + 40))

    def _highlight_node(selected_name: str | None) -> None:
        zoom_state["selected"] = selected_name
        if not selected_name:
            for lid, _d, _n in edge_items:
                canvas.itemconfigure(lid, fill=t["line_color"], width=1.6)
            for n, rid in node_rects.items():
                is_src = not deps.get(n)
                outline = t["node_src_outline"] if is_src else t["node_dest_outline"]
                canvas.itemconfigure(rid, outline=outline, width=1.8)
            return

        # Highlight direct & transitive connections cleanly
        for lid, src, dst in edge_items:
            if dst == selected_name:
                canvas.itemconfigure(lid, fill=t["line_up"], width=2.6)
                canvas.tag_raise(lid)
            elif src == selected_name:
                canvas.itemconfigure(lid, fill=t["line_down"], width=2.6)
                canvas.tag_raise(lid)
            else:
                canvas.itemconfigure(lid, fill=t["line_dim"], width=1.0)

        for n, rid in node_rects.items():
            if n == selected_name:
                canvas.itemconfigure(rid, outline=t["node_focus_outline"], width=2.8)
            else:
                is_src = not deps.get(n)
                outline = t["node_src_outline"] if is_src else t["node_dest_outline"]
                canvas.itemconfigure(rid, outline=outline, width=1.5)
        canvas.tag_raise("node")

    def _fit_to_view() -> None:
        _draw_all()
        canvas.update_idletasks()
        bbox = canvas.bbox("all")
        if not bbox:
            return
        bw = max(1, bbox[2] - bbox[0] + 60)
        bh = max(1, bbox[3] - bbox[1] + 60)
        cw = max(1, canvas.winfo_width())
        ch_px = max(1, canvas.winfo_height())
        factor = min(1.0, cw / bw, ch_px / bh)
        if factor < 0.98:
            canvas.scale("all", bbox[0], bbox[1], factor, factor)
            zoom_state["scale"] = factor
            _update_scrollregion()
        canvas.xview_moveto(0)
        canvas.yview_moveto(0)

    def _reset_zoom() -> None:
        _draw_all()
        canvas.xview_moveto(0)
        canvas.yview_moveto(0)

    # Toolbar buttons on graph window
    ttk.Button(top, text="Fit", width=5, command=_fit_to_view).grid(row=0, column=1, padx=2)
    ttk.Button(top, text="100%", width=6, command=_reset_zoom).grid(row=0, column=2, padx=2)
    ttk.Button(top, text="🌐 Web Graph", command=_open_web).grid(row=0, column=3, padx=3)
    ttk.Button(top, text="📋 Copy Mermaid", command=_copy_mermaid).grid(row=0, column=4, padx=3)
    ttk.Button(top, text="💾 Save .mmd", command=_save_mermaid).grid(row=0, column=5, padx=2)

    # Pan / click / double-click / zoom bindings
    def _on_press(e):
        canvas.scan_mark(e.x, e.y)
        item = canvas.find_withtag("current")
        if item:
            for tg in canvas.gettags(item[0]):
                if tg in node_tag:
                    _highlight_node(node_tag[tg])
                    return
        _highlight_node(None)

    def _on_zoom(e):
        factor = 1.1 if (e.delta > 0 or getattr(e, "num", 0) == 4) else 0.9
        new_scale = zoom_state["scale"] * factor
        if not (0.25 <= new_scale <= 3.5):
            return
        cx = canvas.canvasx(e.x)
        cy = canvas.canvasy(e.y)
        canvas.scale("all", cx, cy, factor, factor)
        zoom_state["scale"] = new_scale
        _update_scrollregion()

    def _on_dblclick(e):
        item = canvas.find_withtag("current")
        if not item:
            return
        for tg in canvas.gettags(item[0]):
            if tg in node_tag:
                on_jump_to_query(node_tag[tg])
                root.deiconify()
                root.lift()
                root.focus_force()
                return

    canvas.bind("<ButtonPress-1>", _on_press)
    canvas.bind("<B1-Motion>", lambda e: canvas.scan_dragto(e.x, e.y, gain=1))
    canvas.bind("<MouseWheel>", _on_zoom)
    canvas.bind("<Button-4>", _on_zoom)
    canvas.bind("<Button-5>", _on_zoom)
    canvas.bind("<Double-Button-1>", _on_dblclick)

    _draw_all()
