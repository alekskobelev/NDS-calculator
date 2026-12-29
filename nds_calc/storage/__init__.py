"""Хранилище настроек, истории и шаблонов приложения."""

from .json_store import JsonStore, MAX_HISTORY_ENTRIES, resolve_data_dir

__all__ = [
    "JsonStore",
    "MAX_HISTORY_ENTRIES",
    "resolve_data_dir",
]
