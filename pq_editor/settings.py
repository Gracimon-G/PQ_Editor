"""
Lightweight persistent user preferences for PQ Editor.
Stored as JSON in the user's home directory (~/.pq_editor_config.json).
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

CONFIG_PATH = Path.home() / ".pq_editor_config.json"

DEFAULT_SETTINGS: dict[str, Any] = {
    "theme": "light",
    "geometry": "1160x780",
    "font_size": 10,
    "wrap_text": False,
    "show_line_numbers": True,
    "view_mode": "full",  # "full" | "isolated"
    "read_only": False,
    "recent_files": [],
}

MAX_RECENT_FILES = 10


def load_settings(path: Path = CONFIG_PATH) -> dict[str, Any]:
    """Load persisted settings, falling back safely to defaults on any error."""
    settings = dict(DEFAULT_SETTINGS)
    try:
        if path.exists():
            raw = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                for key, default_val in DEFAULT_SETTINGS.items():
                    if key in raw and isinstance(raw[key], type(default_val)):
                        settings[key] = raw[key]
    except Exception:
        pass
    # Sanitize recent_files
    recent = settings.get("recent_files", [])
    settings["recent_files"] = [str(p) for p in recent if isinstance(p, str)][:MAX_RECENT_FILES]
    settings["font_size"] = max(7, min(28, int(settings.get("font_size", 10))))
    if settings.get("theme") not in ("light", "dark"):
        settings["theme"] = "light"
    if settings.get("view_mode") not in ("full", "isolated"):
        settings["view_mode"] = "full"
    return settings


def save_settings(settings: dict[str, Any], path: Path = CONFIG_PATH) -> None:
    """Persist settings to disk without raising on permission/IO errors."""
    try:
        payload = {k: settings.get(k, DEFAULT_SETTINGS[k]) for k in DEFAULT_SETTINGS}
        path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def push_recent_file(settings: dict[str, Any], file_path: str | Path) -> list[str]:
    """Move file_path to the front of recent_files and return the updated list."""
    fp = str(Path(file_path).resolve())
    recent = [p for p in settings.get("recent_files", []) if p.lower() != fp.lower()]
    recent.insert(0, fp)
    recent = recent[:MAX_RECENT_FILES]
    settings["recent_files"] = recent
    return recent
