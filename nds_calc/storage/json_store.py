"""Постоянное хранилище настроек, истории расчётов и шаблонов в JSON."""

from __future__ import annotations

from dataclasses import asdict
from datetime import datetime
import json
import os
from pathlib import Path
import sys
import tempfile
import time
from typing import Any

from ..core.models import AppSettings, HistoryEntry, TemplateItem

MAX_HISTORY_ENTRIES = 100
APP_FOLDER_NAME = "NDSCalculatorPro"

_ALLOWED_THEMES = frozenset({"light", "dark", "system"})
_ALLOWED_ROUNDING_MODES = frozenset({"per_line", "per_rate_group"})
_ALLOWED_PRECISIONS = frozenset({2, 4})
_ALLOWED_DECIMAL_SEPS = frozenset({".", ","})


def resolve_data_dir(app_dir: Path | None = None) -> Path:
    """Определяет каталог данных: portable (`portable.json` или `data/` в frozen) или `%APPDATA%\\NDSCalculatorPro`."""
    is_frozen = getattr(sys, "frozen", False)
    if app_dir is None:
        if is_frozen:
            app_dir = Path(sys.executable).resolve().parent
        else:
            app_dir = Path(__file__).resolve().parent.parent.parent

    portable_dir = app_dir / "data"
    if (app_dir / "portable.json").is_file() or (is_frozen and portable_dir.is_dir()):
        return portable_dir

    appdata = os.environ.get("APPDATA")
    base_dir = Path(appdata) if appdata else Path.home()
    return base_dir / APP_FOLDER_NAME


def _atomic_write_json(path: Path, payload: Any) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{path.stem}_", suffix=".tmp", dir=str(path.parent)
    )
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
            fh.flush()
            os.fsync(fh.fileno())
        for attempt in range(3):
            try:
                os.replace(tmp_path, path)
                break
            except PermissionError:
                if attempt == 2:
                    raise
                time.sleep(0.05)
    except (OSError, TypeError, ValueError):
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise
    return path


def _backup_corrupt_file(path: Path) -> None:
    if not path.exists():
        return
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup = path.with_name(f"{path.stem}.corrupt.{stamp}.json")
    try:
        os.replace(path, backup)
    except OSError:
        pass


def _safe_read_json(path: Path, default: Any, expected_type: type) -> Any:
    if not path.exists():
        return default
    try:
        raw = path.read_text(encoding="utf-8")
        data = json.loads(raw)
    except (OSError, UnicodeDecodeError, json.JSONDecodeError):
        _backup_corrupt_file(path)
        return default

    if not isinstance(data, expected_type):
        _backup_corrupt_file(path)
        return default
    return data


def _safe_int(
    value: Any,
    default: int,
    *,
    allowed: frozenset[int] | None = None,
    min_val: int | None = None,
) -> int:
    if isinstance(value, bool) or value is None:
        return default
    try:
        parsed = int(value)
    except (TypeError, ValueError):
        return default
    if min_val is not None and parsed < min_val:
        return default
    if allowed is not None and parsed not in allowed:
        return default
    return parsed


def _safe_bool(value: Any, default: bool) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        if value in (0, 1):
            return bool(value)
        return default
    if isinstance(value, str):
        low = value.strip().lower()
        if low in ("true", "1", "yes", "да"):
            return True
        if low in ("false", "0", "no", "нет"):
            return False
    return default


def _safe_str(
    value: Any,
    default: str,
    *,
    allowed: frozenset[str] | None = None,
) -> str:
    if not isinstance(value, (str, int, float)) or isinstance(value, bool):
        return default
    text = str(value)
    if allowed is not None and text not in allowed:
        return default
    return text


class JsonStore:
    """Менеджер JSON-файлов настроек, истории (до 100 записей) и шаблонов."""

    def __init__(
        self,
        data_dir: Path | str | None = None,
        *,
        app_dir: Path | None = None,
        max_history: int = MAX_HISTORY_ENTRIES,
    ):
        self.data_dir = Path(data_dir) if data_dir is not None else resolve_data_dir(app_dir)
        self.max_history = max(1, max_history)
        self.settings_path = self.data_dir / "settings.json"
        self.history_path = self.data_dir / "history.json"
        self.templates_path = self.data_dir / "templates.json"

    def load_settings(self) -> AppSettings:
        """Загружает настройки из settings.json с безопасной валидацией типов."""
        defaults = AppSettings()
        raw = _safe_read_json(self.settings_path, {}, dict)
        if not raw:
            return defaults

        raw_schema = raw.get("schema_version", defaults.schema_version)
        schema_version = _safe_int(raw_schema, -1, min_val=1)
        if schema_version < 1:
            _backup_corrupt_file(self.settings_path)
            return defaults

        return AppSettings(
            schema_version=schema_version,
            theme=_safe_str(raw.get("theme"), defaults.theme, allowed=_ALLOWED_THEMES),
            last_rate_code=_safe_str(raw.get("last_rate_code"), defaults.last_rate_code),
            custom_rate_percent=_safe_str(
                raw.get("custom_rate_percent"), defaults.custom_rate_percent
            ),
            last_tab=_safe_str(raw.get("last_tab"), defaults.last_tab),
            window_geometry=_safe_str(
                raw.get("window_geometry"), defaults.window_geometry
            ),
            last_export_dir=_safe_str(
                raw.get("last_export_dir"), defaults.last_export_dir
            ),
            clipboard_use_comma=_safe_bool(
                raw.get("clipboard_use_comma"), defaults.clipboard_use_comma
            ),
            estimate_rounding_mode=_safe_str(
                raw.get("estimate_rounding_mode"),
                defaults.estimate_rounding_mode,
                allowed=_ALLOWED_ROUNDING_MODES,
            ),
            estimate_price_precision=_safe_int(
                raw.get("estimate_price_precision"),
                defaults.estimate_price_precision,
                allowed=_ALLOWED_PRECISIONS,
            ),
            decimal_sep=_safe_str(
                raw.get("decimal_sep"),
                defaults.decimal_sep,
                allowed=_ALLOWED_DECIMAL_SEPS,
            ),
        )

    def save_settings(self, settings: AppSettings) -> Path:
        """Атомарно сохраняет пользовательские настройки."""
        return _atomic_write_json(self.settings_path, asdict(settings))

    def load_history(self) -> list[HistoryEntry]:
        """Загружает историю расчётов (не более max_history записей)."""
        raw_list = _safe_read_json(self.history_path, [], list)
        entries: list[HistoryEntry] = []
        for item in raw_list:
            if not isinstance(item, dict):
                continue
            try:
                raw_payload = item.get("payload")
                payload = dict(raw_payload) if isinstance(raw_payload, dict) else {}
                entries.append(
                    HistoryEntry(
                        id=str(item["id"]),
                        timestamp=str(item["timestamp"]),
                        mode=str(item["mode"]),
                        title=str(item["title"]),
                        rate_label=str(item["rate_label"]),
                        summary_text=str(item["summary_text"]),
                        payload=payload,
                    )
                )
            except (KeyError, TypeError, ValueError):
                continue
        return entries[: self.max_history]

    def add_history_entry(self, entry: HistoryEntry) -> list[HistoryEntry]:
        """Добавляет запись в начало истории и обрезает список до max_history."""
        entries = [e for e in self.load_history() if e.id != entry.id]
        entries.insert(0, entry)
        trimmed = entries[: self.max_history]
        _atomic_write_json(self.history_path, [asdict(e) for e in trimmed])
        return trimmed

    def delete_history_entry(self, entry_id: str) -> list[HistoryEntry]:
        """Удаляет одну запись из истории расчётов по её id."""
        entries = [e for e in self.load_history() if e.id != entry_id]
        _atomic_write_json(self.history_path, [asdict(e) for e in entries])
        return entries

    def clear_history(self) -> None:
        """Очищает журнал истории расчётов."""
        _atomic_write_json(self.history_path, [])

    def load_templates(self) -> list[TemplateItem]:
        """Загружает сохранённые шаблоны расчётов и смет."""
        raw_list = _safe_read_json(self.templates_path, [], list)
        templates: list[TemplateItem] = []
        for item in raw_list:
            if not isinstance(item, dict):
                continue
            try:
                raw_payload = item.get("payload")
                payload = dict(raw_payload) if isinstance(raw_payload, dict) else {}
                templates.append(
                    TemplateItem(
                        id=str(item["id"]),
                        name=str(item["name"]),
                        mode=str(item["mode"]),
                        created_at=str(item["created_at"]),
                        payload=payload,
                    )
                )
            except (KeyError, TypeError, ValueError):
                continue
        return templates

    def save_template(self, template: TemplateItem) -> list[TemplateItem]:
        """Создаёт или обновляет шаблон по его id."""
        templates = [t for t in self.load_templates() if t.id != template.id]
        templates.insert(0, template)
        _atomic_write_json(self.templates_path, [asdict(t) for t in templates])
        return templates

    def delete_template(self, template_id: str) -> list[TemplateItem]:
        """Удаляет шаблон по его id."""
        templates = [t for t in self.load_templates() if t.id != template_id]
        _atomic_write_json(self.templates_path, [asdict(t) for t in templates])
        return templates
