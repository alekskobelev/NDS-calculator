# -*- coding: utf-8 -*-
"""Темы оформления, системные цвета Windows, шрифты и стили ttk для Калькулятора НДС PRO."""

from __future__ import annotations

import ctypes
import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk
from typing import Any

try:
    import winreg
except ImportError:  # pragma: no cover - не Windows
    winreg = None


THEMES: dict[str, dict[str, str]] = {
    "light": {
        "name": "light",
        "bg": "#F5F7FA",
        "surface": "#FFFFFF",
        "surface_alt": "#F8FAFC",
        "header_bg": "#FFFFFF",
        "header_fg": "#0F172A",
        "header_sub": "#64748B",
        "header_badge_bg": "#EFF6FF",
        "header_badge_fg": "#1D4ED8",
        "header_border": "#E5E7EB",
        "sidebar_bg": "#F8FAFC",
        "sidebar_hover": "#F1F5F9",
        "sidebar_border": "#E6EAF0",
        "border": "#E6EAF0",
        "divider": "#E6EAF0",
        "input_border": "#D1D5DB",
        "input_border_hover": "#9CA3AF",
        "primary": "#2563EB",
        "primary_hover": "#1D4ED8",
        "primary_soft": "#EFF6FF",
        "text": "#0F172A",
        "muted": "#64748B",
        "vat": "#0F766E",
        "advance": "#2563EB",
        "summary": "#0F172A",
        "summary_bg": "#F8FAFC",
        "danger": "#DC2626",
        "error_bg": "#FEF2F2",
        "pill_bg": "#F1F5F9",
        "pill_hover": "#E2E8F0",
        "toast_bg": "#1E293B",
        "toast_fg": "#F8FAFC",
        "row_flash_bg": "#EFF6FF",
        "tab_bg": "#F1F5F9",
        "tab_hover_bg": "#E2E8F0",
        "on_primary": "#FFFFFF",
    },
    "dark": {
        "name": "dark",
        "bg": "#0F172A",
        "surface": "#1E293B",
        "surface_alt": "#162032",
        "header_bg": "#111827",
        "header_fg": "#F8FAFC",
        "header_sub": "#94A3B8",
        "header_badge_bg": "#172554",
        "header_badge_fg": "#93C5FD",
        "header_border": "#334155",
        "sidebar_bg": "#111827",
        "sidebar_hover": "#1E293B",
        "sidebar_border": "#2D3B50",
        "border": "#2D3B50",
        "divider": "#2D3B50",
        "input_border": "#475569",
        "input_border_hover": "#64748B",
        "primary": "#3B82F6",
        "primary_hover": "#2563EB",
        "primary_soft": "#172554",
        "text": "#F8FAFC",
        "muted": "#94A3B8",
        "vat": "#34D399",
        "advance": "#60A5FA",
        "summary": "#F8FAFC",
        "summary_bg": "#162032",
        "danger": "#F87171",
        "error_bg": "#3B1219",
        "pill_bg": "#1E293B",
        "pill_hover": "#334155",
        "toast_bg": "#1E293B",
        "toast_fg": "#F8FAFC",
        "row_flash_bg": "#1E3A5F",
        "tab_bg": "#1E293B",
        "tab_hover_bg": "#334155",
        "on_primary": "#FFFFFF",
    },
}


def detect_windows_theme() -> str:
    """Определяет светлую или тёмную тему приложений Windows из реестра."""
    if winreg is None:
        return "light"
    reg_path = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path) as key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return "light" if int(value) == 1 else "dark"
    except OSError:
        return "light"


def get_theme(theme_name: str = "light") -> dict[str, str]:
    """Возвращает словарь токенов темы; при 'system' читает тему Windows."""
    resolved = detect_windows_theme() if theme_name == "system" else theme_name
    return dict(THEMES.get(resolved, THEMES["light"]))


def enable_windows_dpi_awareness() -> None:
    """Включает Per-Monitor DPI v2 (с откатом на v1) для чёткого рендеринга на Windows."""
    try:
        user32 = getattr(ctypes, "windll", None)
        if user32 is None:
            return
        try:
            if ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4)):
                return
        except (OSError, AttributeError):
            pass
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
            return
        except (OSError, AttributeError):
            pass
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (OSError, AttributeError):
        pass


def resolve_fonts(root: tk.Misc) -> dict[str, Any]:
    """Подбирает единую чистую типографику Segoe UI / Segoe UI Semibold без конфликта шрифтов."""
    try:
        available = set(tkfont.families(root))
    except tk.TclError:
        available = set()

    ui_family = "Segoe UI" if "Segoe UI" in available else "TkDefaultFont"
    semibold_family = "Segoe UI Semibold" if "Segoe UI Semibold" in available else ui_family

    semibold_11 = (semibold_family, 11) if semibold_family != ui_family else (ui_family, 11, "bold")
    semibold_12 = (semibold_family, 12) if semibold_family != ui_family else (ui_family, 12, "bold")
    semibold_13 = (semibold_family, 13) if semibold_family != ui_family else (ui_family, 13, "bold")

    return {
        "ui_family": ui_family,
        "mono_family": semibold_family,
        "ui": (ui_family, 10),
        "ui_bold": (ui_family, 10, "bold"),
        "ui_sm": (ui_family, 9),
        "ui_sm_bold": (ui_family, 9, "bold"),
        "title": (ui_family, 14, "bold"),
        "card_title": (ui_family, 10, "bold"),
        "input": (ui_family, 11),
        "mono": semibold_11,
        "mono_bold": semibold_13,
        "mono_num": semibold_12,
        "mono_kopecks": (ui_family, 9),
        "mono_kopecks_bold": (ui_family, 10, "bold"),
        "button": (ui_family, 9),
        "button_bold": (ui_family, 9, "bold"),
    }


def apply_ttk_styles(
    style: ttk.Style,
    theme: dict[str, str],
    fonts: dict[str, Any] | None = None,
) -> None:
    """Применяет токены темы к стилям ttk.Notebook и ttk.Scrollbar."""
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    tab_font = fonts["ui_bold"] if fonts and "ui_bold" in fonts else ("Segoe UI", 10, "bold")

    style.configure(
        "Modern.TNotebook",
        background=theme["bg"],
        borderwidth=0,
        tabmargins=[0, 0, 0, 0],
    )
    style.configure(
        "Modern.TNotebook.Tab",
        background=theme["tab_bg"],
        foreground=theme["muted"],
        padding=[16, 10],
        borderwidth=0,
        font=tab_font,
        focuscolor=theme["bg"],
    )
    style.map(
        "Modern.TNotebook.Tab",
        background=[
            ("selected", theme["surface"]),
            ("active", theme["tab_hover_bg"]),
        ],
        foreground=[
            ("selected", theme["primary"]),
            ("active", theme["text"]),
        ],
    )

    try:
        style.layout(
            "Modern.Vertical.TScrollbar",
            [
                (
                    "Vertical.Scrollbar.trough",
                    {
                        "sticky": "ns",
                        "children": [
                            (
                                "Vertical.Scrollbar.thumb",
                                {"expand": "1", "sticky": "nswe"},
                            )
                        ],
                    },
                )
            ],
        )
    except tk.TclError:
        pass

    style.configure(
        "Modern.Vertical.TScrollbar",
        background=theme["input_border"],
        troughcolor=theme["bg"],
        bordercolor=theme["bg"],
        darkcolor=theme["input_border"],
        lightcolor=theme["input_border"],
        relief="flat",
        borderwidth=0,
        gripcount=0,
        width=8,
    )
    style.map(
        "Modern.Vertical.TScrollbar",
        background=[
            ("active", theme["muted"]),
            ("pressed", theme["primary"]),
        ],
    )
