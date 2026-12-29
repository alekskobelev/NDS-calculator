# -*- coding: utf-8 -*-
"""UI-кит Калькулятора НДС PRO: окно приложения, темы, шрифты и виджеты."""

from .app import NDSProApp, resource_path
from .theme import (
    THEMES,
    apply_ttk_styles,
    detect_windows_theme,
    enable_windows_dpi_awareness,
    get_theme,
    resolve_fonts,
)
from .widgets import (
    ActionButton,
    Card,
    RateSelector,
    ResultRow,
    ScrollableFrame,
    SidebarNav,
    StyledEntry,
    ToastNotification,
    bind_clipboard_shortcuts,
)

__all__ = [
    "THEMES",
    "ActionButton",
    "Card",
    "NDSProApp",
    "RateSelector",
    "ResultRow",
    "ScrollableFrame",
    "SidebarNav",
    "StyledEntry",
    "ToastNotification",
    "apply_ttk_styles",
    "bind_clipboard_shortcuts",
    "detect_windows_theme",
    "enable_windows_dpi_awareness",
    "get_theme",
    "resolve_fonts",
    "resource_path",
]
