"""
PQ Editor — Unchained M Engine · Zero Locks, Zero Freezes.

Lightweight modular Power Query (M) editor and lineage visualizer
for Excel workbooks (.xlsx, .xlsm, .xlsb).
"""

from .engine import ExcelPowerQuery, PowerQueryError
from .exporter import export_single_query_markdown, export_workbook_markdown
from .m_parser import (
    M_KEYWORDS,
    build_dependencies,
    compute_layers,
    dependencies_to_mermaid,
    parse_queries,
    parse_query_spans,
    query_bodies,
    replace_query_body,
    tokenize_m,
    validate_m_syntax,
)

__version__ = "2.0.0"

__all__ = [
    "__version__",
    "ExcelPowerQuery",
    "PowerQueryError",
    "export_single_query_markdown",
    "export_workbook_markdown",
    "M_KEYWORDS",
    "build_dependencies",
    "compute_layers",
    "dependencies_to_mermaid",
    "parse_queries",
    "parse_query_spans",
    "query_bodies",
    "replace_query_body",
    "tokenize_m",
    "validate_m_syntax",
]
