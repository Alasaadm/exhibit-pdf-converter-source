"""Choices the converter remembers between sessions, kept in a small file on this computer."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field, fields
import json
import os
from pathlib import Path


def settings_path() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home() / "AppData" / "Local"
    return root / "Exhibit PDF Converter" / "settings.json"


@dataclass
class Settings:
    """What the window remembers. A Settings without a path is not saved (used by tests)."""

    annex: bool = True
    excel: dict = field(default_factory=lambda: {
        "include_hidden_sheets": True, "include_hidden_rows": True, "include_hidden_columns": True,
    })
    numbering_first: str = "Annex 001"
    numbering_headers: bool = False
    path: Path | None = field(default=None, repr=False, compare=False)

    @classmethod
    def load(cls, path: Path | None = None) -> "Settings":
        path = path or settings_path()
        settings = cls(path=path)
        try:
            stored = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return settings
        if not isinstance(stored, dict):
            return settings
        for item in fields(cls):
            value = stored.get(item.name)
            if item.name == "path" or value is None:
                continue
            default = getattr(settings, item.name)
            if isinstance(default, dict) and isinstance(value, dict):
                default.update({k: bool(v) for k, v in value.items() if k in default})
            elif isinstance(default, bool) and isinstance(value, bool):
                setattr(settings, item.name, value)
            elif isinstance(default, str) and isinstance(value, str) and value.strip():
                setattr(settings, item.name, value[:80])
        return settings

    def save(self) -> None:
        if self.path is None:
            return
        data = {key: value for key, value in asdict(self).items() if key != "path"}
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            temporary = self.path.with_suffix(".tmp")
            temporary.write_text(json.dumps(data, indent=2), encoding="utf-8")
            temporary.replace(self.path)
        except OSError:
            pass
