"""
Markdown (.md) documentation exporters for Power Query workbooks and individual queries.
Generates clean GitHub / Notion / Obsidian / VS Code compatible Markdown with
summary tables, Mermaid dependency diagrams, and fenced `powerquery` code blocks.
"""

from __future__ import annotations

from datetime import datetime

from .m_parser import build_dependencies, dependencies_to_mermaid, query_bodies


def _md_escape_cell(text: str) -> str:
    """Escape pipe characters and newlines for Markdown table cells."""
    return text.replace("|", r"\|").replace("\r", " ").replace("\n", " ").strip()


def _safe_fence(code: str) -> str:
    """Return a backtick fence longer than any consecutive backticks inside code."""
    fence = "```"
    while fence in code:
        fence += "`"
    return fence


def export_single_query_markdown(
    query_name: str,
    rhs_code: str,
    *,
    group: str = "Other Queries",
    destination: str = "Connection Only",
    upstream: list[str] | set[str] | None = None,
) -> str:
    """Format a single Power Query definition as a standalone Markdown (.md) document."""
    up_sorted = sorted(upstream) if upstream else []
    up_str = ", ".join(f"`{u}`" for u in up_sorted) if up_sorted else "_None (Source Query)_"
    body = rhs_code.strip()
    fence = _safe_fence(body)

    lines = [
        f"# Power Query: {query_name}",
        "",
        f"- **Query Group**: `{group}`",
        f"- **Excel Destination**: `{destination}`",
        f"- **Upstream Dependencies**: {up_str}",
        "",
        "## M Formula",
        "",
        f"{fence}powerquery",
        body,
        fence,
        "",
    ]
    return "\n".join(lines)


def export_workbook_markdown(
    workbook_name: str,
    m_text: str,
    *,
    query_groups: dict[str, str] | None = None,
    query_destinations: dict[str, str] | None = None,
) -> str:
    """
    Generate a complete Markdown (.md) report for an Excel workbook's Power Queries:
    - Overview metadata & summary table (Group, Excel Destination, Dependencies)
    - Embedded Mermaid dependency & join diagram
    - Full M code sections grouped by Query Group
    """
    groups = query_groups or {}
    destinations = query_destinations or {}
    names, deps, join_details, field_details = build_dependencies(m_text)
    bodies = dict(query_bodies(m_text))
    total_edges = sum(len(v) for v in deps.values())
    exported_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    lines = [
        f"# Power Query Documentation — {workbook_name}",
        "",
        f"> Exported by **PQ Editor** on `{exported_at}`  ",
        f"> **Queries**: {len(names)} · **Dependencies**: {total_edges}",
        "",
        "---",
        "",
        "## 1. Queries Overview",
        "",
        "| Query | Group | Excel Destination | Upstream Dependencies |",
        "| :--- | :--- | :--- | :--- |",
    ]

    for name in names:
        grp = groups.get(name, "Other Queries")
        dest = destinations.get(name, "Connection Only")
        ups = sorted(deps.get(name, ()))
        up_str = ", ".join(f"`{u}`" for u in ups) if ups else "—"
        lines.append(
            f"| `{_md_escape_cell(name)}` "
            f"| {_md_escape_cell(grp)} "
            f"| {_md_escape_cell(dest)} "
            f"| {up_str} |"
        )

    lines.extend([
        "",
        "---",
        "",
        "## 2. Dependency Lineage (Mermaid)",
        "",
    ])

    if names:
        mmd = dependencies_to_mermaid(names, deps, join_details, field_details)
        lines.extend([
            "```mermaid",
            mmd,
            "```",
        ])
    else:
        lines.append("_No queries detected._")

    lines.extend([
        "",
        "---",
        "",
        "## 3. Query Definitions (M Code)",
        "",
    ])

    # Organize queries by group (Other Queries last)
    by_group: dict[str, list[str]] = {}
    for name in names:
        grp = groups.get(name, "Other Queries")
        by_group.setdefault(grp, []).append(name)

    for grp in sorted(by_group, key=lambda g: (g == "Other Queries", g.lower())):
        lines.append(f"### 📁 {grp}")
        lines.append("")
        for name in by_group[grp]:
            dest = destinations.get(name, "Connection Only")
            ups = sorted(deps.get(name, ()))
            up_str = ", ".join(f"`{u}`" for u in ups) if ups else "_None (Source)_"
            body = bodies.get(name, "").strip()
            fence = _safe_fence(body)
            lines.extend([
                f"#### {name}",
                "",
                f"- **Excel Destination**: `{dest}`",
                f"- **Upstream**: {up_str}",
                "",
                f"{fence}powerquery",
                body,
                fence,
                "",
            ])

    return "\n".join(lines)
