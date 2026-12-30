"""
Power Query (M) lexical tokenizer, balanced syntax validator,
query span parser, dependency & join analyzer, and Mermaid generator.

Key improvements over v1:
- Single-pass master lexer: URLs like "https://..." never trigger comment highlighting.
- Bracket-aware validation for BOTH 'let' and 'in' (e.g., [let] or [Value in Obj. Crcy]).
- Comment-stripped join/append/field dependency detection (no ghost edges from commented code).
- Local let-step alias resolution (e.g. Source = QueryA -> Table.NestedJoin(Source, ...)).
- Support for spaces inside bracketed field references like QueryA[Order ID].
- Subgraph filtering & clean isolated query editing helper (replace_query_body).
"""

from __future__ import annotations

import re
from typing import Iterator

M_KEYWORDS = frozenset({
    "and", "as", "each", "else", "error", "false", "if", "in", "is", "let",
    "meta", "not", "otherwise", "or", "section", "shared", "then", "true",
    "try", "type", "nullable", "optional",
})

# Single-pass lexical regex (ordered by priority: comment -> quoted ident -> string -> keyword -> number)
_MASTER_TOKEN_RE = re.compile(
    r"(?P<comment>//[^\n]*|/\*[\s\S]*?\*/)"
    r'|(?P<atname>#"(?:[^"]|"")*")'
    r'|(?P<string>"(?:[^"]|"")*")'
    r"|(?P<keyword>(?<![\w.])(?:" + "|".join(sorted(M_KEYWORDS, key=len, reverse=True)) + r")(?![\w.]))"
    r"|(?P<number>\b\d+(?:\.\d+)?\b)"
)

_DECL_RE = re.compile(r'(?:shared\s+)?(#"(?P<q>(?:[^"]|"")+)"|(?P<n>[A-Za-z_][\w.]*))\s*=(?!=)')
_SKIP_NAMES = {"section"}

_STEP_ALIAS_RE = re.compile(
    r'(?:^|[,;\n])\s*(?P<lhs>#"(?:[^"]|"")+"|[A-Za-z_][\w.]*)\s*=\s*(?P<rhs>#"(?:[^"]|"")+"|[A-Za-z_][\w.]*)\s*(?=[,\n]|$)'
)

_JOIN_PATTERN = re.compile(
    r"Table\.(NestedJoin|Join)\s*\(\s*"
    r'(?P<t1>#"(?:[^"]|"")+"|[A-Za-z_][\w.]*)\s*,\s*'
    r'(?P<k1>\{[^}]*\}|"(?:[^"]|"")+")\s*,\s*'
    r'(?P<t2>#"(?:[^"]|"")+"|[A-Za-z_][\w.]*)\s*,\s*'
    r'(?P<k2>\{[^}]*\}|"(?:[^"]|"")+")'
    r"(?:[^;)]*?(?:JoinKind\.(?P<kind>[A-Za-z]+)))?",
    re.DOTALL,
)

_COMBINE_PATTERN = re.compile(
    r"Table\.Combine\s*\(\s*\{(?P<items>[^}]*)\}",
    re.DOTALL,
)

_FIELD_ACCESS_PATTERN = re.compile(
    r'(?P<tbl>#"(?:[^"]|"")+"|[A-Za-z_][\w.]*)'
    r"\["
    r'(?P<col>#"(?:[^"]|"")+"|[^\]\[\r\n=]+)'
    r"\]"
)


def _unquote_ident(raw: str) -> str:
    '''Safely unquote an M identifier (#"Foo ""Bar""" -> Foo "Bar") without stripping real characters.'''
    s = raw.strip()
    if s.startswith('#"') and s.endswith('"') and len(s) >= 3:
        return s[2:-1].replace('""', '"')
    return s


def tokenize_m(text: str) -> Iterator[tuple[int, int, str]]:
    """
    Single-pass M tokenizer yielding (start_offset, end_offset, token_type).
    Token types: 'comment', 'atname', 'string', 'keyword', 'number'.
    """
    for m in _MASTER_TOKEN_RE.finditer(text):
        kind = m.lastgroup
        if kind:
            yield m.start(), m.end(), kind


def validate_m_syntax(text: str) -> list[str]:
    """
    Check balanced quotes, comments, brackets, and let...in blocks.
    Accurately ignores 'let' and 'in' when used inside [...] record/field expressions.
    """
    errors: list[str] = []
    stack: list[tuple[str, int]] = []       # (bracket_char, line_no)
    let_stack: list[tuple[int, int]] = []   # (line_no, bracket_depth)
    i = 0
    n = len(text)
    line_no = 1

    while i < n:
        c = text[i]
        if c == "\n":
            line_no += 1
            i += 1
            continue

        # Quoted identifier #"..."
        if c == "#" and i + 1 < n and text[i + 1] == '"':
            start_line = line_no
            j = i + 2
            closed = False
            while j < n:
                if text[j] == "\n":
                    line_no += 1
                elif text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    closed = True
                    j += 1
                    break
                j += 1
            if not closed:
                errors.append(f'Line {start_line}: Unclosed quoted identifier #"...')
            i = j
            continue

        # String literal "..."
        if c == '"':
            start_line = line_no
            j = i + 1
            closed = False
            while j < n:
                if text[j] == "\n":
                    line_no += 1
                elif text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    closed = True
                    j += 1
                    break
                j += 1
            if not closed:
                errors.append(f"Line {start_line}: Unclosed string literal '\"...'")
            i = j
            continue

        # Single-line comment //
        if c == "/" and i + 1 < n and text[i + 1] == "/":
            j = text.find("\n", i)
            if j == -1:
                break
            line_no += 1
            i = j + 1
            continue

        # Block comment /* ... */
        if c == "/" and i + 1 < n and text[i + 1] == "*":
            start_line = line_no
            j = text.find("*/", i + 2)
            if j == -1:
                errors.append(f"Line {start_line}: Unclosed block comment '/*...'")
                break
            line_no += text.count("\n", i, j + 2)
            i = j + 2
            continue

        # Brackets
        if c in "([{":
            stack.append((c, line_no))
            i += 1
            continue
        if c in ")]}":
            matching = {")": "(", "]": "[", "}": "{"}[c]
            if not stack:
                errors.append(f"Line {line_no}: Unexpected closing bracket '{c}'")
            else:
                top, top_line = stack.pop()
                if top != matching:
                    errors.append(
                        f"Line {line_no}: Mismatched bracket '{c}', "
                        f"expected closing for '{top}' from line {top_line}"
                    )
            i += 1
            continue

        # Keywords let / in
        if c.isalpha() or c == "_":
            j = i
            while j < n and (text[j].isalnum() or text[j] in "._"):
                j += 1
            word = text[i:j]
            prev_ok = i == 0 or not (text[i - 1].isalnum() or text[i - 1] in "._")
            next_ok = j == n or not (text[j].isalnum() or text[j] in "._")
            if prev_ok and next_ok:
                current_depth = len(stack)
                inside_bracket = bool(stack and stack[-1][0] == "[")
                if word == "let" and not inside_bracket:
                    let_stack.append((line_no, current_depth))
                elif word == "in" and not inside_bracket:
                    if let_stack and let_stack[-1][1] == current_depth:
                        let_stack.pop()
                    else:
                        errors.append(f"Line {line_no}: Unexpected 'in' without preceding 'let'")
            i = j
            continue

        i += 1

    for char, l_no in stack:
        errors.append(f"Line {l_no}: Unclosed bracket '{char}'")
    for l_no, _depth in let_stack:
        errors.append(f"Line {l_no}: Unclosed 'let' missing matching 'in'")

    return errors


def _skip_trivia(s: str, i: int = 0) -> int:
    n = len(s)
    while i < n:
        if s[i] in " \t\r\n":
            i += 1
            continue
        if s.startswith("//", i):
            j = s.find("\n", i)
            i = n if j == -1 else j + 1
            continue
        if s.startswith("/*", i):
            j = s.find("*/", i + 2)
            i = n if j == -1 else j + 2
            continue
        break
    return i


def _top_level_statements(text: str):
    depth = 0
    i = 0
    n = len(text)
    start = 0
    in_str = False
    while i < n:
        c = text[i]
        if in_str:
            if c == '"':
                if i + 1 < n and text[i + 1] == '"':
                    i += 2
                    continue
                in_str = False
            i += 1
            continue
        if c == "/" and i + 1 < n and text[i + 1] == "/":
            j = text.find("\n", i)
            i = n if j == -1 else j
            continue
        if c == "/" and i + 1 < n and text[i + 1] == "*":
            j = text.find("*/", i + 2)
            i = n if j == -1 else j + 2
            continue
        if c == "#" and i + 1 < n and text[i + 1] == '"':
            j = i + 2
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            i = j + 1
            continue
        if c == '"':
            in_str = True
            i += 1
            continue
        if c in "([{":
            depth += 1
        elif c in ")]}":
            depth = max(0, depth - 1)
        elif c == ";" and depth == 0:
            yield start, i
            start = i + 1
        i += 1
    if text[start:n].strip():
        yield start, n


def parse_query_spans(m_text: str) -> list[tuple[str, int, int, int]]:
    """Return list of (query_name, name_offset, stmt_start, stmt_end)."""
    out: list[tuple[str, int, int, int]] = []
    for s, e in _top_level_statements(m_text):
        stmt = m_text[s:e]
        k = _skip_trivia(stmt)
        mt = _DECL_RE.match(stmt, k)
        if not mt or mt.start() != k:
            continue
        raw_q = mt.group("q")
        name = raw_q.replace('""', '"') if raw_q is not None else mt.group("n")
        if name.lower() in _SKIP_NAMES:
            continue
        out.append((name, s + mt.start(1), s, e))
    return out


def parse_queries(m_text: str) -> list[tuple[str, int]]:
    """Return list of (query_name, char_offset)."""
    return [(n, off) for (n, off, _s, _e) in parse_query_spans(m_text)]


def query_bodies(m_text: str) -> list[tuple[str, str]]:
    """Return list of (query_name, rhs_expression)."""
    out: list[tuple[str, str]] = []
    for (name, _o, s, e) in parse_query_spans(m_text):
        stmt = m_text[s:e]
        mt = _DECL_RE.match(stmt, _skip_trivia(stmt))
        rhs = stmt[mt.end() :].strip() if mt else ""
        out.append((name, rhs))
    return out


def replace_query_body(m_text: str, query_name: str, new_rhs: str) -> str:
    """
    Replace the RHS expression of a specific shared query inside Section1.m,
    preserving surrounding trivia, declaration formatting, and semicolons.
    """
    for (name, _o, s, e) in parse_query_spans(m_text):
        if name != query_name:
            continue
        stmt = m_text[s:e]
        k = _skip_trivia(stmt)
        mt = _DECL_RE.match(stmt, k)
        if not mt:
            continue
        rhs_start = s + mt.end()
        cleaned = new_rhs.strip()
        prefix = " " if not cleaned.startswith("\n") else ""
        return m_text[:rhs_start] + prefix + cleaned + m_text[e:]
    return m_text


def _strip_comments_only(text: str) -> str:
    """Replace // and /* ... */ comments with spaces while keeping strings & quoted identifiers intact."""
    out = list(text)
    i = 0
    n = len(text)
    while i < n:
        c = text[i]
        if c == "#" and i + 1 < n and text[i + 1] == '"':
            j = i + 2
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            i = j + 1
            continue
        if c == '"':
            j = i + 1
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            i = j
            continue
        if c == "/" and i + 1 < n and text[i + 1] == "/":
            j = text.find("\n", i)
            j = n if j == -1 else j
            for k in range(i, j):
                out[k] = " "
            i = j
            continue
        if c == "/" and i + 1 < n and text[i + 1] == "*":
            j = text.find("*/", i + 2)
            j = n if j == -1 else j + 2
            for k in range(i, min(j, n)):
                if out[k] != "\n":
                    out[k] = " "
            i = j
            continue
        i += 1
    return "".join(out)


def _strip_noncode(text: str) -> str:
    """Replace comments and string literals with spaces, preserving #"quoted" identifiers."""
    out = list(text)
    i = 0
    n = len(text)
    while i < n:
        c = text[i]
        if c == "#" and i + 1 < n and text[i + 1] == '"':
            j = i + 2
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            i = j + 1
            continue
        if c == '"':
            out[i] = " "
            j = i + 1
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        out[j] = out[j + 1] = " "
                        j += 2
                        continue
                    out[j] = " "
                    j += 1
                    break
                if out[j] != "\n":
                    out[j] = " "
                j += 1
            i = j
            continue
        if c == "/" and i + 1 < n and text[i + 1] == "/":
            j = text.find("\n", i)
            j = n if j == -1 else j
            for k in range(i, j):
                out[k] = " "
            i = j
            continue
        if c == "/" and i + 1 < n and text[i + 1] == "*":
            j = text.find("*/", i + 2)
            j = n if j == -1 else j + 2
            for k in range(i, min(j, n)):
                if out[k] != "\n":
                    out[k] = " "
            i = j
            continue
        i += 1
    return "".join(out)


def _references(area: str, other: str) -> bool:
    if re.fullmatch(r"[A-Za-z_][\w.]*", other):
        return re.search(r'(?<![\w.#"])' + re.escape(other) + r"(?![\w.])", area) is not None
    escaped = other.replace('"', '""')
    return ('#"' + escaped + '"') in area


def _resolve_alias(ident: str, aliases: dict[str, str], names_set: set[str]) -> str:
    """Trace simple step aliases (e.g. Source = QueryA) back to an upstream query name."""
    seen: set[str] = set()
    curr = ident
    while curr not in names_set and curr in aliases and curr not in seen:
        seen.add(curr)
        curr = aliases[curr]
    return curr


def build_dependencies(m_text: str):
    """
    Analyze query references, Table.Join / Table.NestedJoin metadata,
    Table.Combine appends, and Table[Field] accesses (strictly ignoring commented code).
    """
    spans = parse_query_spans(m_text)
    names = [n for (n, _o, _s, _e) in spans]
    names_set = set(names)
    deps: dict[str, set[str]] = {n: set() for n in names}
    join_details: dict[tuple[str, str], list[dict]] = {}
    field_details: dict[tuple[str, str], set[str]] = {}

    for (name, _o, s, e) in spans:
        stmt = m_text[s:e]
        mt = _DECL_RE.match(stmt, _skip_trivia(stmt))
        rhs_raw = stmt[mt.end() :] if mt else ""
        rhs_no_comments = _strip_comments_only(rhs_raw)
        rhs_clean = _strip_noncode(rhs_raw)

        # Build local step alias map (e.g. Source = QueryA)
        aliases: dict[str, str] = {}
        for am in _STEP_ALIAS_RE.finditer(rhs_clean):
            lhs = _unquote_ident(am.group("lhs"))
            rhs = _unquote_ident(am.group("rhs"))
            if lhs != rhs:
                aliases[lhs] = rhs

        # 1. Standard query references
        for other in names:
            if other != name and _references(rhs_clean, other):
                deps[name].add(other)

        # 2. Join detection (comment-stripped, strings preserved for key column names)
        for jm in _JOIN_PATTERN.finditer(rhs_no_comments):
            t1_raw = _unquote_ident(jm.group("t1"))
            t2_raw = _unquote_ident(jm.group("t2"))
            t1 = _resolve_alias(t1_raw, aliases, names_set)
            t2 = _resolve_alias(t2_raw, aliases, names_set)
            k1 = [x.strip(' "\t\r\n') for x in re.findall(r'"((?:[^"]|"")+)"', jm.group("k1"))]
            k2 = [x.strip(' "\t\r\n') for x in re.findall(r'"((?:[^"]|"")+)"', jm.group("k2"))]
            kind = jm.group("kind") or ("LeftOuter" if jm.group(1) == "NestedJoin" else "Inner")

            if t2 in names_set and t2 != name:
                deps[name].add(t2)
                join_details.setdefault((t2, name), []).append({
                    "kind": kind, "source_keys": k2, "target_keys": k1,
                })
            if t1 in names_set and t1 != name and t1 != t2:
                deps[name].add(t1)
                join_details.setdefault((t1, name), []).append({
                    "kind": kind, "source_keys": k1, "target_keys": k2,
                })

        # 3. Table.Combine append detection
        for cm in _COMBINE_PATTERN.finditer(rhs_clean):
            for tok in re.findall(r'#"(?:[^"]|"")+"|[A-Za-z_][\w.]*', cm.group("items")):
                src = _resolve_alias(_unquote_ident(tok), aliases, names_set)
                if src in names_set and src != name:
                    deps[name].add(src)
                    join_details.setdefault((src, name), []).append({
                        "kind": "Append (Combine)", "source_keys": [], "target_keys": [],
                    })

        # 4. Field access detection (comment- & string-stripped, supports spaces inside [...])
        for fm in _FIELD_ACCESS_PATTERN.finditer(rhs_clean):
            tbl = _resolve_alias(_unquote_ident(fm.group("tbl")), aliases, names_set)
            col = _unquote_ident(fm.group("col")).strip()
            if tbl in names_set and tbl != name and col:
                deps[name].add(tbl)
                field_details.setdefault((tbl, name), set()).add(col)

    return names, deps, join_details, field_details


def filter_subgraph(target: str, names: list[str], deps: dict[str, set[str]]):
    """Return (sub_names, sub_deps) containing target plus all its transitive ancestors and descendants."""
    if target not in deps:
        return names, deps

    rev: dict[str, set[str]] = {n: set() for n in names}
    for n, ds in deps.items():
        for d in ds:
            if d in rev:
                rev[d].add(n)

    keep: set[str] = {target}
    # Ancestors
    stack = [target]
    while stack:
        curr = stack.pop()
        for up in deps.get(curr, ()):
            if up not in keep:
                keep.add(up)
                stack.append(up)
    # Descendants
    stack = [target]
    while stack:
        curr = stack.pop()
        for down in rev.get(curr, ()):
            if down not in keep:
                keep.add(down)
                stack.append(down)

    sub_names = [n for n in names if n in keep]
    sub_deps = {n: {d for d in deps.get(n, ()) if d in keep} for n in sub_names}
    return sub_names, sub_deps


def dependencies_to_mermaid(names, deps, join_details=None, field_details=None) -> str:
    ids = {n: f"q{i}" for i, n in enumerate(names)}
    lines = [
        "graph LR",
        "    classDef default fill:#F8F9FA,stroke:#0E703C,stroke-width:1.5px,color:#201F1E;",
        "    classDef source fill:#E2EFDA,stroke:#375623,stroke-width:2px,color:#201F1E;",
    ]
    for n in names:
        safe_name = n.replace('"', "&quot;")
        lines.append(f'    {ids[n]}["{safe_name}"]')
        if not deps.get(n):
            lines.append(f"    class {ids[n]} source;")

    for n in names:
        for d in sorted(deps.get(n, ())):
            if d not in ids:
                continue
            label_parts: list[str] = []
            if join_details and (d, n) in join_details:
                seen_labels: set[str] = set()
                for j in join_details[(d, n)]:
                    if j["source_keys"]:
                        k_str = f"[{', '.join(j['source_keys'])}] = [{', '.join(j['target_keys'])}]"
                        lbl = f"Join: {j['kind']}<br>{k_str}"
                    else:
                        lbl = j["kind"]
                    if lbl not in seen_labels:
                        seen_labels.add(lbl)
                        label_parts.append(lbl)
            elif field_details and (d, n) in field_details:
                cols = field_details[(d, n)]
                label_parts.append(f"Fields: [{', '.join(sorted(cols))}]")

            edge_label = f'|"{ "<br>".join(label_parts) }"|' if label_parts else ""
            lines.append(f"    {ids[d]} -->{edge_label} {ids[n]}")

    return "\n".join(lines)


def compute_layers(names, deps) -> dict[str, int]:
    memo: dict[str, int] = {}
    visiting: set[str] = set()
    known = set(names)

    def layer(n: str) -> int:
        if n in memo:
            return memo[n]
        if n in visiting:
            return 0
        visiting.add(n)
        lvl = 0
        for d in deps.get(n, ()):
            if d in known:
                lvl = max(lvl, layer(d) + 1)
        visiting.discard(n)
        memo[n] = lvl
        return lvl

    return {n: layer(n) for n in names}
