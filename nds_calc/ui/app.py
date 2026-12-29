# -*- coding: utf-8 -*-
"""Главное окно приложения Калькулятор НДС PRO."""

from __future__ import annotations

from decimal import Decimal
import inspect
from pathlib import Path
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable

from openpyxl import Workbook

from ..core.formatters import format_clipboard_number, format_rate_with_suffix
from ..core.math import make_custom_vat_rate
from ..core.models import (
    AppSettings,
    HistoryEntry,
    TemplateItem,
    VAT_PRESETS,
    VAT_PRESETS_BY_CODE,
    VatRate,
)
from ..export.excel import save_workbook
from ..storage.json_store import JsonStore
from .tabs import (
    AddTab,
    AdvanceTab,
    BaseTab,
    CompareTab,
    EstimateTab,
    ExtractTab,
    HistoryTab,
    PrepaymentTab,
)
from .tabs.base import open_path_in_os, reveal_path_in_os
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
    RateSelector,
    SidebarNav,
    ToastNotification,
    bind_clipboard_shortcuts,
)

try:
    from PIL import Image, ImageDraw, ImageTk
except ImportError:  # pragma: no cover - иконка опциональна
    Image = ImageDraw = ImageTk = None


_THEME_CYCLE: tuple[str, ...] = ("light", "dark", "system")


def resource_path(relative_path: str) -> Path:
    """Возвращает абсолютный путь к ресурсу с учётом PyInstaller (_MEIPASS)."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base_dir = Path(sys._MEIPASS)  # type: ignore[attr-defined]
    else:
        base_dir = Path(__file__).resolve().parent.parent.parent
    return base_dir / relative_path


def _create_fallback_icon():
    """Резервная программная иконка окна, если app.ico недоступен."""
    if Image is None:
        return None
    size = 64
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((2, 2, size - 2, size - 2), radius=14, fill="#2563EB")
    draw.rounded_rectangle((8, 8, size - 8, size - 8), radius=10, outline="#93C5FD", width=2)
    draw.ellipse((17, 17, 29, 29), outline="#FFFFFF", width=4)
    draw.ellipse((35, 35, 47, 47), outline="#FFFFFF", width=4)
    draw.line((45, 19, 19, 45), fill="#FFFFFF", width=4)
    return ImageTk.PhotoImage(img)


def _build_rate_selector_items() -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = [
        {
            "code": r.code,
            "label": r.label,
            "rate": r.rate,
            "is_exempt": r.is_exempt,
        }
        for r in VAT_PRESETS
    ]
    items.append({"code": "custom", "label": "Другая...", "rate": None, "is_exempt": False})
    return items


def _normalize_rate_code(code: str) -> str:
    legacy_map = {"7": "usn_7", "5": "usn_5"}
    mapped = legacy_map.get(code, code)
    if mapped in VAT_PRESETS_BY_CODE or mapped == "custom":
        return mapped
    if mapped.startswith("custom_"):
        return "custom"
    return "22"


class NDSProApp(tk.Tk):
    """Главное окно Калькулятора НДС PRO с сайдбаром, темами и хранением настроек."""

    def __init__(self, *, store: JsonStore | None = None) -> None:
        enable_windows_dpi_awareness()
        super().__init__()

        self.store = store or JsonStore()
        self.settings: AppSettings = self.store.load_settings()

        self._theme_mode = (
            self.settings.theme
            if self.settings.theme in _THEME_CYCLE
            else "system"
        )
        self._resolved_theme_name = (
            detect_windows_theme() if self._theme_mode == "system" else self._theme_mode
        )
        self._theme = get_theme(self._resolved_theme_name)
        self._fonts = resolve_fonts(self)

        use_comma = bool(self.settings.clipboard_use_comma) and self.settings.decimal_sep != "."
        self._clipboard_use_comma: bool = use_comma
        self._decimal_sep: str = "," if use_comma else "."
        self._last_export_dir: str = self.settings.last_export_dir or ""
        self._status_after_id: str | None = None
        self._status_is_error: bool = False
        self._icon_ref = None
        self._active_tab_id: str = "add"
        self._last_calc_tab: BaseTab | None = None
        self.tabs_by_id: dict[str, BaseTab] = {}
        self.tabs: list[BaseTab] = []

        self.title("Калькулятор НДС PRO")
        self.minsize(780, 600)
        self.resizable(True, True)
        self._apply_initial_geometry()
        self.configure(bg=self._theme["bg"])

        self._setup_window_icon()

        self.style = ttk.Style(self)
        apply_ttk_styles(self.style, self._theme, self._fonts)

        bind_clipboard_shortcuts(self)
        self._bind_global_shortcuts()

        self._build_header()

        # Основная область: слева SidebarNav, справа рабочая область
        self._shell_frame = tk.Frame(self, bg=self._theme["bg"])
        self._shell_frame.pack(fill="both", expand=True)

        self.sidebar = SidebarNav(
            self._shell_frame,
            on_select=self._on_sidebar_select,
            width=195,
            theme=self._theme,
            fonts=self._fonts,
        )
        self.sidebar.pack(side="left", fill="y")

        self.main_container = tk.Frame(self._shell_frame, bg=self._theme["bg"], padx=18, pady=12)
        self.main_container.pack(side="left", fill="both", expand=True)

        initial_rate_code = _normalize_rate_code(self.settings.last_rate_code)
        self.rate_selector = RateSelector(
            self.main_container,
            rates=_build_rate_selector_items(),
            initial_code=initial_rate_code,
            on_change=self._on_rate_changed,
            theme=self._theme,
            fonts=self._fonts,
        )
        self.rate_selector.pack(fill="x", pady=(0, 8))

        saved_custom = (self.settings.custom_rate_percent or "").strip()
        if not saved_custom and self.settings.last_rate_code.startswith("custom_"):
            saved_custom = self.settings.last_rate_code[len("custom_"):]
        if saved_custom:
            self.rate_selector.custom_rate_var.set(saved_custom)
        if initial_rate_code == "custom":
            self.rate_selector.select_rate("custom", notify=False)

        self.content_host = tk.Frame(self.main_container, bg=self._theme["bg"])
        self.content_host.pack(fill="both", expand=True)

        tab_kwargs: dict[str, Any] = {
            "get_vat_rate": self.get_current_vat_rate,
            "copy_number": self.copy_number_to_clipboard,
            "copy_text": self.copy_text_to_clipboard,
            "show_toast": self.show_toast,
            "show_status": self.show_status,
            "save_workbook_dialog": self.save_workbook_dialog,
            "save_csv_dialog": self.save_csv_dialog,
            "on_transfer": self.transfer_to_tab,
            "on_record_history": self.record_history_entry,
            "get_clipboard_use_comma": lambda: self._clipboard_use_comma,
            "get_decimal_sep": self.get_decimal_sep,
            "on_select_global_rate": self.select_global_rate,
            "store": self.store,
            "theme": self._theme,
            "fonts": self._fonts,
        }

        self.add_tab = AddTab(self.content_host, **tab_kwargs)
        self.extract_tab = ExtractTab(self.content_host, **tab_kwargs)
        self.advance_tab = AdvanceTab(self.content_host, **tab_kwargs)
        self.prepayment_tab = PrepaymentTab(self.content_host, **tab_kwargs)
        self.estimate_tab = EstimateTab(self.content_host, **tab_kwargs)
        self.compare_tab = CompareTab(self.content_host, **tab_kwargs)
        self.history_tab = HistoryTab(
            self.content_host,
            on_open_payload=self.open_history_or_template,
            get_active_snapshot=self.get_active_template_snapshot,
            **tab_kwargs,
        )

        if self.settings.estimate_rounding_mode in ("per_line", "per_rate_group"):
            self.estimate_tab.toggle_rounding.set(
                self.settings.estimate_rounding_mode, notify=False
            )
        if self.settings.estimate_price_precision in (2, 4):
            if hasattr(self.estimate_tab, "set_price_precision"):
                self.estimate_tab.set_price_precision(self.settings.estimate_price_precision)
            elif hasattr(self.estimate_tab, "toggle_precision"):
                self.estimate_tab.toggle_precision.set(
                    self.settings.estimate_price_precision, notify=False
                )
        self.estimate_tab.recalculate()

        self.tabs = [
            self.add_tab,
            self.extract_tab,
            self.advance_tab,
            self.prepayment_tab,
            self.estimate_tab,
            self.compare_tab,
            self.history_tab,
        ]
        self.tabs_by_id = {tab.tab_id: tab for tab in self.tabs}

        if self._decimal_sep != ",":
            for tab in self.tabs:
                if hasattr(tab, "apply_decimal_sep"):
                    tab.apply_decimal_sep(self._decimal_sep)
        if hasattr(self.compare_tab, "sync_baseline_from_global"):
            self.compare_tab.sync_baseline_from_global(initial_rate_code)

        nav_entries = (
            ("add", "Начислить НДС", "Расчёты"),
            ("extract", "Выделить НДС", "Расчёты"),
            ("advance", "Авансы и отгрузка", "Расчёты"),
            ("prepayment", "Предоплата", "Расчёты"),
            ("estimate", "Смета / Список", "Инструменты"),
            ("compare", "Сравнение ставок", "Инструменты"),
            ("history", "История и шаблоны", "Архив"),
        )
        for tab_id, nav_title, group in nav_entries:
            self.sidebar.add_item(tab_id, nav_title, group=group)

        self._last_calc_tab = self.add_tab
        initial_tab_id = (
            self.settings.last_tab if self.settings.last_tab in self.tabs_by_id else "add"
        )
        self._build_footer(self.main_container)
        self.toast = ToastNotification(self, theme=self._theme, fonts=self._fonts)

        self.select_tab(initial_tab_id, focus=False)
        self._update_header_rate_badge()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

        self.after_idle(lambda: self._focus_tab_if_alive(self._active_tab_id))

    # ---------- Инициализация окна, иконки и геометрии ----------
    def _focus_tab_if_alive(self, tab_id: str) -> None:
        if not self.winfo_exists():
            return
        tab = self.tabs_by_id.get(tab_id)
        if tab is not None and tab.winfo_exists():
            tab.focus_primary()

    def _apply_initial_geometry(self) -> None:
        try:
            sw = max(800, self.winfo_screenwidth())
            sh = max(620, self.winfo_screenheight())
        except tk.TclError:
            sw, sh = 1280, 800

        max_w = max(780, int(sw * 0.85))
        max_h = max(600, int(sh * 0.85))
        default_w = min(1040, max_w)
        default_h = min(740, max_h)

        saved = (self.settings.window_geometry or "").strip()
        match = re.match(r"^(\d+)x(\d+)([+-]\d+)([+-]\d+)$", saved)
        if match:
            gw, gh, gx, gy = (
                int(match.group(1)),
                int(match.group(2)),
                int(match.group(3)),
                int(match.group(4)),
            )
            gw = max(780, min(gw, max_w))
            gh = max(600, min(gh, max_h))
            if 0 <= gx < sw - 120 and 0 <= gy < sh - 120:
                self.geometry(f"{gw}x{gh}+{gx}+{gy}")
                return
            self.geometry(f"{gw}x{gh}")
            return

        pos_x = max(20, (sw - default_w) // 2)
        pos_y = max(20, (sh - default_h) // 2)
        self.geometry(f"{default_w}x{default_h}+{pos_x}+{pos_y}")

    def _setup_window_icon(self) -> None:
        ico_path = resource_path("assets/app.ico")
        if ico_path.is_file():
            try:
                self.iconbitmap(str(ico_path))
                return
            except tk.TclError:
                pass
        self._icon_ref = _create_fallback_icon()
        if self._icon_ref is not None:
            try:
                self.iconphoto(True, self._icon_ref)
            except tk.TclError:
                pass

    # ---------- Построение хедера и футера ----------
    def _build_header(self) -> None:
        t = self._theme
        self.header_frame = tk.Frame(self, bg=t["header_bg"], padx=20, pady=11)
        self.header_frame.pack(fill="x")

        self._header_left = tk.Frame(self.header_frame, bg=t["header_bg"])
        self._header_left.pack(side="left", fill="x", expand=True)

        self._header_title_lbl = tk.Label(
            self._header_left,
            text="Калькулятор НДС PRO",
            bg=t["header_bg"],
            fg=t["header_fg"],
            font=self._fonts["title"],
            anchor="w",
        )
        self._header_title_lbl.pack(anchor="w")

        self._header_sub_lbl = tk.Label(
            self._header_left,
            text="Точный расчёт до копеек • Экспорт в Excel и CSV",
            bg=t["header_bg"],
            fg=t["header_sub"],
            font=self._fonts["ui_sm"],
            anchor="w",
        )
        self._header_sub_lbl.pack(anchor="w", pady=(1, 0))

        self._header_right = tk.Frame(self.header_frame, bg=t["header_bg"])
        self._header_right.pack(side="right")

        self.btn_comma_toggle = ActionButton(
            self._header_right,
            text=self._comma_toggle_label(),
            command=self.toggle_clipboard_comma,
            variant="secondary",
            theme=t,
            fonts=self._fonts,
            takefocus=0,
            padx=10,
            pady=4,
        )
        self.btn_comma_toggle.pack(side="left", padx=(0, 6))

        self.btn_theme_toggle = ActionButton(
            self._header_right,
            text=self._theme_toggle_label(),
            command=self.toggle_theme,
            variant="secondary",
            theme=t,
            fonts=self._fonts,
            takefocus=0,
            padx=10,
            pady=4,
        )
        self.btn_theme_toggle.pack(side="left", padx=(0, 8))

        self.lbl_header_rate = tk.Label(
            self._header_right,
            text="Ставка: 22%",
            bg=t["header_badge_bg"],
            fg=t["header_badge_fg"],
            font=self._fonts["ui_bold"],
            padx=11,
            pady=5,
        )
        self.lbl_header_rate.pack(side="left")

        self._header_border = tk.Frame(self, bg=t["header_border"], height=1)
        self._header_border.pack(fill="x")

    def _build_footer(self, parent: tk.Misc) -> None:
        t = self._theme
        self.footer_frame = tk.Frame(parent, bg=t["bg"], pady=4)
        self.footer_frame.pack(fill="x", side="bottom")

        self.lbl_status = tk.Label(
            self.footer_frame,
            text="Готово к расчёту",
            bg=t["bg"],
            fg=t["muted"],
            font=self._fonts["ui_sm"],
            anchor="w",
        )
        self.lbl_status.pack(side="left", fill="x", expand=True)

        self.lbl_shortcuts_hint = tk.Label(
            self.footer_frame,
            text="Ctrl+1..7 разделы • Ctrl+S Excel • Enter копировать итог • Esc снять фокус",
            bg=t["bg"],
            fg=t["muted"],
            font=self._fonts["ui_sm"],
            anchor="e",
        )
        self.lbl_shortcuts_hint.pack(side="right")

    def _comma_toggle_label(self) -> str:
        return "Числа: 1 000,00" if self._clipboard_use_comma else "Числа: 1 000.00"

    def _theme_toggle_label(self) -> str:
        if self._theme_mode == "light":
            return "☀ Светлая"
        if self._theme_mode == "dark":
            return "☾ Тёмная"
        return "◐ Авто"

    # ---------- Навигация и управление ставкой ----------
    def select_tab(self, tab_id: str, *, focus: bool = True) -> None:
        tab = self.tabs_by_id.get(tab_id)
        if tab is None:
            return

        prev_tab = self.tabs_by_id.get(self._active_tab_id)
        if prev_tab is not None and prev_tab is not tab and prev_tab.winfo_manager():
            prev_tab.pack_forget()

        self._active_tab_id = tab_id
        self.sidebar.set_active(tab_id, notify=False)

        if tab_id == "compare":
            if self.rate_selector.winfo_manager():
                self.rate_selector.pack_forget()
        else:
            if not self.rate_selector.winfo_manager():
                self.rate_selector.pack(fill="x", pady=(0, 8), before=self.content_host)

        if not tab.winfo_manager():
            tab.pack(fill="both", expand=True)

        self._sync_header_rate_badge_visibility()
        if not self._status_is_error:
            self._reset_status_label()

        if isinstance(tab, HistoryTab):
            tab.refresh()
        else:
            self._last_calc_tab = tab
            tab.recalculate()

        if focus:
            self.after_idle(lambda tid=tab_id: self._focus_tab_if_alive(tid))

    def _on_sidebar_select(self, tab_id: str) -> None:
        self.select_tab(tab_id, focus=True)

    def get_decimal_sep(self) -> str:
        return self._decimal_sep

    def select_global_rate(self, rate_code: str) -> None:
        """Синхронизирует верхний RateSelector с кодом ставки (например, из CompareTab)."""
        if rate_code.startswith("custom_"):
            self.rate_selector.custom_rate_var.set(rate_code[len("custom_"):])
            self.rate_selector.select_rate("custom", notify=True)
        else:
            normalized = _normalize_rate_code(rate_code)
            self.rate_selector.select_rate(normalized, notify=True)

    def get_current_vat_rate(self) -> VatRate | None:
        rate_dec, _is_exempt, code = self.rate_selector.get_selection()
        if code == "custom":
            if rate_dec is None:
                return None
            raw_txt = self.rate_selector.custom_rate_var.get().strip()
            if not raw_txt:
                return None
            try:
                return make_custom_vat_rate(raw_txt)
            except ValueError:
                return None
        return VAT_PRESETS_BY_CODE.get(code, VAT_PRESETS_BY_CODE["22"])

    def _sync_header_rate_badge_visibility(self) -> None:
        if not hasattr(self, "lbl_header_rate"):
            return
        rate = self.get_current_vat_rate()
        _dec, _ex, code = self.rate_selector.get_selection()
        need_badge = (
            self._active_tab_id == "compare"
            or code == "custom"
            or rate is None
        )
        if need_badge:
            if not self.lbl_header_rate.winfo_manager():
                self.lbl_header_rate.pack(side="left")
        elif self.lbl_header_rate.winfo_manager():
            self.lbl_header_rate.pack_forget()

    def _update_header_rate_badge(self) -> None:
        rate = self.get_current_vat_rate()
        if rate is None:
            self.lbl_header_rate.configure(text="Ставка: ошибка")
        elif rate.is_exempt:
            self.lbl_header_rate.configure(text="Ставка: Без НДС")
        else:
            self.lbl_header_rate.configure(text=f"Ставка: {format_rate_with_suffix(rate)}")
        self._sync_header_rate_badge_visibility()

    def _on_rate_changed(self, _rate: Decimal | None, _is_exempt: bool, code: str) -> None:
        self._update_header_rate_badge()
        compare_tab = getattr(self, "compare_tab", None)
        if compare_tab is not None and hasattr(compare_tab, "sync_baseline_from_global"):
            compare_tab.sync_baseline_from_global(code)
        active = self.get_active_tab()
        if (
            active is not None
            and active is not compare_tab
            and not isinstance(active, HistoryTab)
        ):
            active.recalculate()

    def get_active_tab(self) -> BaseTab | None:
        tabs_map = getattr(self, "tabs_by_id", None)
        if not tabs_map:
            return None
        return tabs_map.get(self._active_tab_id)

    def _bind_global_shortcuts(self) -> None:
        def _on_ctrl(event: tk.Event) -> str | None:
            # Игнорируем AltGr (0x20000) и Shift (0x0001)
            if event.state & 0x20001:
                return None
            keycode = getattr(event, "keycode", 0)
            if 49 <= keycode <= 55:
                idx = keycode - 49
                if idx < len(self.tabs):
                    self.select_tab(self.tabs[idx].tab_id, focus=True)
                return "break"
            if keycode in (83, 69):  # Ctrl+S / Ctrl+E
                tab = self.get_active_tab()
                if tab is not None:
                    tab.export_excel()
                return "break"
            return None

        def _on_escape(event: tk.Event) -> None:
            # Esc не очищает всю вкладку; вне полей ввода просто снимает фокус
            if isinstance(event.widget, (tk.Entry, tk.Text)):
                return
            self.focus_set()

        self.bind_all("<Control-KeyPress>", _on_ctrl, add="+")
        self.bind_all("<Escape>", _on_escape, add="+")

    # ---------- Буфер обмена, статусы, тосты, экспорт ----------
    def show_status(self, message: str, is_error: bool = False) -> None:
        if not self.winfo_exists():
            return
        if self._status_after_id is not None:
            try:
                self.after_cancel(self._status_after_id)
            except tk.TclError:
                pass
            self._status_after_id = None
        self._status_is_error = bool(is_error)
        self.lbl_status.configure(
            text=message,
            fg=self._theme["danger"] if is_error else self._theme["vat"],
        )
        self._status_after_id = self.after(2500, self._reset_status_label)

    def _reset_status_label(self) -> None:
        if self._status_after_id is not None:
            try:
                self.after_cancel(self._status_after_id)
            except tk.TclError:
                pass
            self._status_after_id = None
        self._status_is_error = False
        if not self.winfo_exists() or not self.lbl_status.winfo_exists():
            return
        self.lbl_status.configure(text="Готово к расчёту", fg=self._theme["muted"])

    def show_toast(
        self,
        message: str,
        *,
        kind: str = "info",
        duration_ms: int = 3200,
        actions: list[tuple[str, Callable[[], Any]]] | tuple[tuple[str, Callable[[], Any]], ...] | None = None,
    ) -> None:
        self.toast.show(message, kind=kind, duration_ms=duration_ms, actions=actions)

    def copy_number_to_clipboard(
        self,
        value: Decimal | None,
        is_exempt: bool,
        _formatted_text: str,
    ) -> None:
        if value is None and not is_exempt:
            self.show_status("Нет данных для копирования", is_error=True)
            return
        text = (
            "Без НДС"
            if is_exempt and (value is None or value == Decimal("0"))
            else format_clipboard_number(value, use_comma=self._clipboard_use_comma)
        )
        if not text:
            self.show_status("Нет данных для копирования", is_error=True)
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update_idletasks()
        self.show_status(f"Скопировано в буфер: {text}", is_error=False)

    def copy_text_to_clipboard(self, text: str, status_msg: str = "Сводка скопирована") -> None:
        if not text.strip():
            self.show_status("Нет данных для копирования", is_error=True)
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update_idletasks()
        self.show_status(status_msg, is_error=False)
        self.show_toast(status_msg, kind="success", duration_ms=2200)

    def save_workbook_dialog(self, wb: Workbook, default_filename: str) -> bool:
        filepath = filedialog.asksaveasfilename(
            parent=self,
            defaultextension=".xlsx",
            filetypes=[("Excel-файл", "*.xlsx"), ("Все файлы", "*.*")],
            initialfile=default_filename,
            initialdir=self._last_export_dir or None,
            title="Сохранить отчёт в Excel",
        )
        if not filepath:
            return False
        try:
            saved_path = save_workbook(wb, filepath)
            self._last_export_dir = str(saved_path.parent)
            self.show_status(f"Сохранено: {saved_path.name}", is_error=False)
            self.show_toast(
                f"Файл сохранён:\n{saved_path.name}",
                kind="success",
                duration_ms=5000,
                actions=[
                    ("Открыть файл", lambda p=saved_path: open_path_in_os(p)),
                    ("Показать в папке", lambda p=saved_path: reveal_path_in_os(p)),
                ],
            )
            return True
        except Exception as exc:
            messagebox.showerror(
                "Ошибка экспорта",
                f"Не удалось сохранить файл.\nОшибка: {exc}",
                parent=self,
            )
            return False

    def save_csv_dialog(
        self,
        default_filename: str,
        writer_fn: Callable[..., Any],
    ) -> bool:
        filepath = filedialog.asksaveasfilename(
            parent=self,
            defaultextension=".csv",
            filetypes=[("CSV-файл (UTF-8)", "*.csv"), ("Все файлы", "*.*")],
            initialfile=default_filename,
            initialdir=self._last_export_dir or None,
            title="Сохранить отчёт в CSV",
        )
        if not filepath:
            return False
        try:
            saved_path = Path(filepath)
            try:
                sig = inspect.signature(writer_fn)
                accepts_two = len(sig.parameters) >= 2
            except (TypeError, ValueError):
                accepts_two = False
            result_path = (
                writer_fn(saved_path, self._clipboard_use_comma)
                if accepts_two
                else writer_fn(saved_path)
            )
            if isinstance(result_path, Path):
                saved_path = result_path
            self._last_export_dir = str(saved_path.parent)
            self.show_status(f"CSV сохранён: {saved_path.name}", is_error=False)
            self.show_toast(
                f"CSV сохранён:\n{saved_path.name}",
                kind="success",
                duration_ms=5000,
                actions=[
                    ("Открыть файл", lambda p=saved_path: open_path_in_os(p)),
                    ("Показать в папке", lambda p=saved_path: reveal_path_in_os(p)),
                ],
            )
            return True
        except Exception as exc:
            messagebox.showerror(
                "Ошибка экспорта CSV",
                f"Не удалось сохранить CSV.\nОшибка: {exc}",
                parent=self,
            )
            return False

    # ---------- Переносы, история и шаблоны ----------
    def transfer_to_tab(self, target_tab_id: str, payload: dict[str, Any]) -> None:
        tab = self.tabs_by_id.get(target_tab_id)
        if tab is None:
            return
        self._apply_rate_from_payload(payload)
        tab.load_payload(payload)
        self.select_tab(target_tab_id, focus=True)
        self.show_status(f"Данные перенесены в раздел «{tab.tab_title}»", is_error=False)

    def open_history_or_template(self, mode_tab_id: str, payload: dict[str, Any]) -> None:
        self.transfer_to_tab(mode_tab_id, payload)

    def _apply_rate_from_payload(self, payload: dict[str, Any]) -> None:
        rate_code = payload.get("rate_code")
        if not isinstance(rate_code, str) or not rate_code:
            return
        self.select_global_rate(rate_code)

    def record_history_entry(self, entry: HistoryEntry) -> None:
        try:
            self.store.add_history_entry(entry)
        except OSError:
            pass

    def get_active_template_snapshot(self) -> TemplateItem | None:
        tab = self.get_active_tab()
        if tab is not None and not isinstance(tab, HistoryTab):
            return tab.get_template_snapshot()
        if self._last_calc_tab is not None:
            return self._last_calc_tab.get_template_snapshot()
        return None

    # ---------- Переключение настроек и темы ----------
    def toggle_clipboard_comma(self) -> None:
        self._clipboard_use_comma = not self._clipboard_use_comma
        self._decimal_sep = "," if self._clipboard_use_comma else "."
        self.btn_comma_toggle.configure(text=self._comma_toggle_label())

        for tab in self.tabs:
            if hasattr(tab, "apply_decimal_sep"):
                tab.apply_decimal_sep(self._decimal_sep)
            elif not isinstance(tab, HistoryTab):
                tab.recalculate()

        fmt_hint = "запятая (1000,00)" if self._clipboard_use_comma else "точка (1000.00)"
        self.show_status(f"Формат чисел и буфера: {fmt_hint}", is_error=False)
        self.save_settings()

    def toggle_theme(self) -> None:
        try:
            idx = _THEME_CYCLE.index(self._theme_mode)
        except ValueError:
            idx = 0
        next_mode = _THEME_CYCLE[(idx + 1) % len(_THEME_CYCLE)]
        self.apply_theme(next_mode)
        self.save_settings()

    def apply_theme(self, theme_name: str) -> None:
        resolved = detect_windows_theme() if theme_name == "system" else theme_name
        if resolved not in THEMES:
            resolved = "light"
        self._theme_mode = theme_name if theme_name in _THEME_CYCLE else resolved
        self._resolved_theme_name = resolved
        self._theme = get_theme(resolved)
        t = self._theme

        self.configure(bg=t["bg"])
        apply_ttk_styles(self.style, t, self._fonts)

        self.header_frame.configure(bg=t["header_bg"])
        self._header_left.configure(bg=t["header_bg"])
        self._header_right.configure(bg=t["header_bg"])
        self._header_title_lbl.configure(bg=t["header_bg"], fg=t["header_fg"])
        self._header_sub_lbl.configure(bg=t["header_bg"], fg=t["header_sub"])
        self.lbl_header_rate.configure(bg=t["header_badge_bg"], fg=t["header_badge_fg"])
        self._header_border.configure(bg=t["header_border"])

        self.btn_comma_toggle.apply_theme(t, self._fonts)
        self.btn_theme_toggle.configure(text=self._theme_toggle_label())
        self.btn_theme_toggle.apply_theme(t, self._fonts)

        self._shell_frame.configure(bg=t["bg"])
        self.sidebar.apply_theme(t, self._fonts)
        self.main_container.configure(bg=t["bg"])
        self.rate_selector.apply_theme(t, self._fonts)
        self.content_host.configure(bg=t["bg"])

        for tab in self.tabs:
            tab.apply_theme(t, self._fonts)

        self.footer_frame.configure(bg=t["bg"])
        self.lbl_status.configure(bg=t["bg"], fg=t["muted"])
        self.lbl_shortcuts_hint.configure(bg=t["bg"], fg=t["muted"])
        self.toast.apply_theme(t, self._fonts)

    def save_settings(self) -> None:
        _rate_dec, _ex, rate_code = self.rate_selector.get_selection()
        active_tab_id = self._active_tab_id or (
            self._last_calc_tab.tab_id if self._last_calc_tab is not None else "add"
        )
        geom = self.settings.window_geometry
        try:
            if self.state() == "normal":
                geom = self.geometry()
        except tk.TclError:
            pass

        if hasattr(self.estimate_tab, "get_price_precision"):
            price_precision = int(self.estimate_tab.get_price_precision())
        elif hasattr(self.estimate_tab, "toggle_precision"):
            price_precision = int(self.estimate_tab.toggle_precision.get())
        else:
            price_precision = 2

        updated = AppSettings(
            schema_version=1,
            theme=self._theme_mode,
            last_rate_code=rate_code,
            custom_rate_percent=self.rate_selector.custom_rate_var.get().strip(),
            last_tab=active_tab_id,
            window_geometry=geom,
            last_export_dir=self._last_export_dir,
            clipboard_use_comma=self._clipboard_use_comma,
            estimate_rounding_mode=str(self.estimate_tab.toggle_rounding.get()),
            estimate_price_precision=price_precision if price_precision in (2, 4) else 2,
            decimal_sep=self._decimal_sep,
        )
        self.settings = updated
        try:
            self.store.save_settings(updated)
        except OSError:
            pass

    def on_close(self) -> None:
        self.save_settings()
        if self._status_after_id is not None:
            try:
                self.after_cancel(self._status_after_id)
            except tk.TclError:
                pass
            self._status_after_id = None
        self.destroy()
