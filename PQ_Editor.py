"""
PQ_Editor.py — Entry point for PQ Editor (Unchained M Engine · Zero Locks, Zero Freezes).

Supports launching directly or passing a workbook path via command line / Windows "Open With":
    python PQ_Editor.py
    python PQ_Editor.py path/to/workbook.xlsx

Core modules live under the modular `pq_editor` package:
    pq_editor/engine.py      — DataMashup, BIFF12 (.xlsb), OpenXML, backups, atomic save
    pq_editor/m_parser.py    — Single-pass M lexer, validator, join/lineage analyzer
    pq_editor/settings.py    — Persistent user preferences & recent files
    pq_editor/ui/            — Modular Tkinter GUI (themes, editor, graph, main window)
"""

from __future__ import annotations

import sys

from pq_editor import (
    ExcelPowerQuery,
    PowerQueryError,
    __version__,
    build_dependencies,
    compute_layers,
    dependencies_to_mermaid,
    export_single_query_markdown,
    export_workbook_markdown,
    parse_queries,
    parse_query_spans,
    query_bodies,
    replace_query_body,
    tokenize_m,
    validate_m_syntax,
)
from pq_editor.ui import PQEditorApp, launch_gui

__all__ = [
    "__version__",
    "ExcelPowerQuery",
    "PowerQueryError",
    "PQEditorApp",
    "build_dependencies",
    "compute_layers",
    "dependencies_to_mermaid",
    "export_single_query_markdown",
    "export_workbook_markdown",
    "launch_gui",
    "parse_queries",
    "parse_query_spans",
    "query_bodies",
    "replace_query_body",
    "tokenize_m",
    "validate_m_syntax",
]


def main() -> None:
    initial_file = sys.argv[1] if len(sys.argv) > 1 else None
    launch_gui(initial_file=initial_file)


if __name__ == "__main__":
    main()
