# PQ Editor — Unchained M Engine (v2.0)

> **Slogan**: *Unchained M Engine · Zero Locks, Zero Freezes*  
> **Supported Workbooks**: `.xlsx`, `.xlsm`, `.xlsb`  
> **Lightweight Modular Architecture**: Zero mandatory third-party dependencies (optional `tkinterdnd2` for Drag & Drop).

---

## Overview / 项目概述

**PQ Editor** is a standalone, lightweight desktop application designed to inspect, edit, validate, and visualize Power Query (M) formulas directly inside Excel workbooks—**without opening Microsoft Excel**.

When editing M code in Excel's native Power Query editor, Excel locks the interface, blocks other workbooks, and frequently hangs or freezes during heavy query refreshes. PQ Editor bypasses Excel entirely by editing the underlying `customXml` OpenXML parts and `DataMashup` binary envelopes safely and atomically.

---

## ✨ Key Features / 核心功能

- **⚡ Zero Locks, Zero Freezes**: Direct binary/package-level editing for `.xlsx`, `.xlsm`, and `.xlsb` without launching Excel or COM.
- **🌲 Nested Query Groups & Accurate Destinations**:
  - Decodes `.NET BinaryWriter` 7-bit LEB128 strings and nested parent/child Query Groups.
  - Parses BIFF12 (`BrtBundleSh` / `BrtBeginList`) records for full Unicode `.xlsb` sheet & table names, and resolves OpenXML connections & PivotTable sheet targets.
- **🎨 Modern Modular M Code Editor**:
  - **Single-Pass Lexer**: URLs (`"https://..."`) inside strings never corrupt syntax highlighting.
  - **Dual View Mode**: Toggle between **📚 Full `Section1.m`** and **📄 Single Query (Isolated)** editing.
  - **🔒 Read-Only Audit Mode**: Inspect workbooks safely with edits locked.
  - Synchronized line numbers, current-line highlight, matching bracket highlight (`()`, `[]`, `{}`), font zoom (`Ctrl+Wheel` / `Ctrl+±`), and persistent user preferences (`~/.pq_editor_config.json`) with **Recent Files**.
  - Enhanced Find & Replace (`Aa` Match Case, `Word`, `.*` Regex) with atomic Undo.
- **🛡️ Pre-Save Validation & Non-Destructive Backups**:
  - Bracket-aware `validate_m_syntax` checks balanced brackets, quotes, and `let ... in` blocks (accurately ignoring `[let]` / `[Value in Obj. Crcy]` field names).
  - Dual backup protection: preserves original snapshot (`.orig.bak`, never overwritten on subsequent saves) alongside rolling latest backup (`.bak`), both restorable in one click.
  - Atomic ZIP rewrite (`tempfile` + ZIP verification + `os.replace`) with UTF-8 BOM preservation.
- **📊 Interactive Lineage & Join Graph**:
  - Comment-stripped dependency, `Table.Join`/`Table.NestedJoin`, `Table.Combine` (Append), step-alias, and `Table[Field]` detection.
  - In-App Canvas with click-to-highlight upstream/downstream edges, Fit-to-View, 100% reset, pan/zoom, and right-click **Focus Lineage Subgraph**.
  - Browser Mermaid.js Web Graph (dark/light aware, optional offline `assets/mermaid.min.js`, automatic temp file cleanup).
- **📤 Multi-Extension & Markdown Export**: Export a complete **Markdown Report (`.md`)** (Queries Overview table + Mermaid diagram + grouped `powerquery` code blocks), or export single/split query files as `.pq`, `.m`, `.md`, or `.txt`.

---

## 🏗️ Modular Project Structure / 项目结构

```text
PQ_Editor/
├── PQ_Editor.py              # Entry point (supports CLI arg: PQ_Editor.py <workbook>)
├── pq_editor/
│   ├── __init__.py           # Public API exports & version
│   ├── engine.py             # DataMashup I/O, BIFF12/OpenXML metadata, dual backups, atomic save
│   ├── exporter.py           # Markdown (.md) workbook & single-query documentation exporters
│   ├── m_parser.py           # Single-pass M lexer, validator, join/append/alias dependency analyzer
│   ├── settings.py           # Persistent JSON settings & recent files
│   └── ui/
│       ├── themes.py         # Unified Light & Dark theme engine
│       ├── editor_widget.py  # Reusable MCodeEditorFrame (gutter, highlights, Find/Replace, zoom)
│       ├── graph_window.py   # Interactive Canvas & Browser Mermaid Web Graph
│       └── main_window.py    # Main application window, sidebar tree, view-mode & save controller
├── tests/
│   └── test_pq_editor.py     # Automated unittest suite
└── user_guide.html           # Bilingual (EN/CN) User Guide
```

---

## ⌨️ Keyboard Shortcuts / 快捷键

| Shortcut | Description (English) | 说明 (中文) |
| :--- | :--- | :--- |
| <kbd>Ctrl</kbd> + <kbd>S</kbd> | Save workbook in place (with `.orig.bak` & `.bak`) | 保存工作簿（保留初始快照与最新备份） |
| <kbd>Ctrl</kbd> + <kbd>F</kbd> | Open Find & Replace bar (pre-fills selection) | 打开查找替换栏（自动带入选中文本） |
| <kbd>Ctrl</kbd> + <kbd>H</kbd> | Open Find & Replace bar (focuses Replace field) | 打开查找替换栏（聚焦替换框） |
| <kbd>Ctrl</kbd> + <kbd>/</kbd> | Toggle comment (`//`) on active line or selection | 快速注释 / 取消注释当前行或选中行 |
| <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>/</kbd> | Uncomment selected lines (strips leading `//`) | 批量取消注释所选行 |
| <kbd>Ctrl</kbd> + <kbd>Wheel</kbd> / <kbd>+</kbd> / <kbd>-</kbd> / <kbd>0</kbd> | Zoom editor font size / reset to 10pt | 缩放编辑器字体大小 / 重置为 10pt |
| <kbd>Enter</kbd> / <kbd>Shift+Enter</kbd> | Jump to next / previous match in Find mode | 查找模式下跳至下一个 / 上一个匹配项 |
| <kbd>Esc</kbd> | Close Find & Replace bar | 关闭查找替换栏 |
| <kbd>Ctrl</kbd> + <kbd>Z</kbd> / <kbd>Ctrl</kbd> + <kbd>Y</kbd> | Undo / Redo edits | 撤销 / 重做代码编辑 |

---

## 🚀 Getting Started / 快速启动

### Running from Source
Requires Python 3.10+:
```bash
python PQ_Editor.py
# Or open a workbook directly:
python PQ_Editor.py "path/to/workbook.xlsb"
```

### Running Unit Tests
```bash
python -m unittest discover -s tests -v
```

### Packaging Standalone Executable (`dist/PQ_Editor.exe`)
```bash
python -m PyInstaller --onefile --noconsole --name "PQ_Editor" --clean PQ_Editor.py
```

---

## 📚 Documentation / 详细文档

- [📖 User Guide (English & 中文双语用户指南)](user_guide.html)

---

## License
MIT License.
