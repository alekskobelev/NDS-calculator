# -*- coding: utf-8 -*-
"""Базовый класс вкладок и общие UX-компоненты для Калькулятора НДС PRO."""

from __future__ import annotations

from datetime import datetime
from decimal import Decimal
import os
from pathlib import Path
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, messagebox
from typing import Any, Callable, Sequence
import uuid

from openpyxl import Workbook

from ...core.formatters import format_clipboard_number
from ...core.models import HistoryEntry, TemplateItem, VAT_PRESETS_BY_CODE, VatRate
from ...export.excel import save_workbook
from ...storage.json_store import JsonStore
from ..theme import THEMES, resolve_fonts
from ..widgets import ActionButton, ResultRow, ScrollableFrame, StyledEntry


def open_path_in_os(path: Path) -> None:
    """Открывает файл или папку средствами ОС."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except OSError:
        pass


def reveal_path_in_os(path: Path) -> None:
    """Показывает файл в проводнике ОС."""
    try:
        if sys.platform.startswith("win"):
            subprocess.Popen(["explorer", "/select,", str(path)])
        else:
            open_path_in_os(path.parent)
    except OSError:
        open_path_in_os(path.parent)


class SegmentedToggle(tk.Frame):
    """Компактный плоский переключатель вариантов без лишних вложенных рамок."""

    def __init__(
        self,
        parent: tk.Misc,
        options: Sequence[tuple[Any, str]],
        *,
        initial: Any = None,
        on_change: Callable[[Any], Any] | None = None,
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        bg_key: str = "pill_bg",
        padx_btn: int = 9,
        pady_btn: int = 3,
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)
        self._bg_key = bg_key
        self._on_change = on_change
        self._toggle_options = list(options)
        self._value = (
            initial
            if any(k == initial for k, _ in self._toggle_options)
            else self._toggle_options[0][0]
        )
        self._buttons: dict[Any, tk.Label] = {}
        self._hovered_key: Any = None

        super().__init__(
            parent,
            bg=self._theme[self._bg_key],
            highlightthickness=0,
            borderwidth=0,
            padx=2,
            pady=2,
            **kwargs,
        )

        for idx, (key, label) in enumerate(self._toggle_options):
            lbl = tk.Label(
                self,
                text=label,
                cursor="hand2",
                padx=padx_btn,
                pady=pady_btn,
                borderwidth=0,
                highlightthickness=0,
            )
            lbl.pack(side="left", padx=(0, 2 if idx < len(self._toggle_options) - 1 else 0))
            lbl.bind("<Button-1>", lambda _e, k=key: self.set(k, notify=True), add="+")
            lbl.bind("<Enter>", lambda _e, k=key: self._on_hover(k, True), add="+")
            lbl.bind("<Leave>", lambda _e, k=key: self._on_hover(k, False), add="+")
            self._buttons[key] = lbl

        self._refresh_visuals()

    def _on_hover(self, key: Any, hovered: bool) -> None:
        self._hovered_key = key if hovered else (None if self._hovered_key == key else self._hovered_key)
        self._refresh_visuals()

    def _refresh_visuals(self) -> None:
        t = self._theme
        track_bg = t[self._bg_key]
        active_bg = t["surface"] if t["surface"] != track_bg else t["primary_soft"]
        self.configure(bg=track_bg)
        for key, lbl in self._buttons.items():
            if key == self._value:
                lbl.configure(
                    bg=active_bg,
                    fg=t["primary"],
                    font=self._fonts["button_bold"],
                )
            elif key == self._hovered_key:
                lbl.configure(
                    bg=t["pill_hover"],
                    fg=t["text"],
                    font=self._fonts["button"],
                )
            else:
                lbl.configure(
                    bg=track_bg,
                    fg=t["muted"],
                    font=self._fonts["button"],
                )

    def get(self) -> Any:
        return self._value

    def set(self, value: Any, *, notify: bool = False) -> None:
        if value not in self._buttons:
            return
        changed = value != self._value
        self._value = value
        self._refresh_visuals()
        if notify and changed and self._on_change is not None:
            self._on_change(value)

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts
        self._refresh_visuals()


class BaseTab(tk.Frame):
    """Базовая вкладка со скроллом, темой, валидацией, буфером обмена и экспортом."""

    tab_id: str = "base"
    tab_title: str = "Вкладка"
    supports_csv: bool = False
    show_action_bar: bool = True

    def __init__(
        self,
        parent: tk.Misc,
        *,
        get_vat_rate: Callable[[], VatRate | None] | None = None,
        copy_number: Callable[[Decimal | None, bool, str], Any] | None = None,
        copy_text: Callable[[str, str], Any] | None = None,
        show_toast: Callable[..., Any] | None = None,
        show_status: Callable[[str, bool], Any] | None = None,
        save_workbook_dialog: Callable[[Workbook, str], bool] | None = None,
        save_csv_dialog: Callable[[str, Callable[[Path, bool], Any]], bool] | None = None,
        on_transfer: Callable[[str, dict[str, Any]], Any] | None = None,
        on_record_history: Callable[[HistoryEntry], Any] | None = None,
        get_clipboard_use_comma: Callable[[], bool] | None = None,
        get_decimal_sep: Callable[[], str] | None = None,
        on_select_global_rate: Callable[[str], Any] | None = None,
        get_active_snapshot: Callable[[], TemplateItem | None] | None = None,
        store: JsonStore | None = None,
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)

        self._get_vat_rate = get_vat_rate
        self._copy_number_cb = copy_number
        self._copy_text_cb = copy_text
        self._show_toast_cb = show_toast
        self._show_status_cb = show_status
        self._save_workbook_cb = save_workbook_dialog
        self._save_csv_cb = save_csv_dialog
        self._on_transfer = on_transfer
        self._on_record_history = on_record_history
        self._get_clipboard_use_comma = get_clipboard_use_comma
        self._get_decimal_sep = get_decimal_sep
        self._on_select_global_rate = on_select_global_rate
        self._get_active_snapshot = get_active_snapshot
        self._store = store

        self._themed_widgets: list[Any] = []
        self._themed_labels: list[tuple[tk.Label, str, str, str]] = []
        self._themed_frames: list[tuple[tk.Frame, str]] = []
        self._entry_context_menu: tk.Menu | None = None
        self._menu_target_entry: StyledEntry | None = None
        self._last_export_dir: str = ""

        super().__init__(parent, bg=self._theme["bg"], **kwargs)

        if self.show_action_bar:
            self._action_wrap = tk.Frame(self, bg=self._theme["bg"])
            self._action_wrap.pack(fill="x", side="bottom")
            self.action_divider = tk.Frame(self._action_wrap, bg=self._theme["border"], height=1)
            self.action_divider.pack(fill="x", pady=(2, 0))
            self.action_bar = tk.Frame(self._action_wrap, bg=self._theme["bg"], padx=2, pady=6)
            self.action_bar.pack(fill="x")
            self._build_action_bar(self.action_bar)
        else:
            self._action_wrap = None
            self.action_divider = None
            self.action_bar = None

        self.scroll_frame = ScrollableFrame(self, theme=self._theme, bg_key="bg")
        self.scroll_frame.pack(fill="both", expand=True)

        self.body = tk.Frame(self.scroll_frame.content, bg=self._theme["bg"], padx=2, pady=4)
        self.body.pack(fill="both", expand=True)
        self._themed_frames.append((self.body, "bg"))

    def _build_action_bar(self, bar: tk.Frame) -> None:
        self.btn_clear = ActionButton(
            bar,
            text="Очистить",
            command=self._on_clear_clicked,
            variant="secondary",
            theme=self._theme,
            fonts=self._fonts,
        )
        self.btn_clear.pack(side="left")
        self._themed_widgets.append(self.btn_clear)

        self.btn_export_excel = ActionButton(
            bar,
            text="Экспорт в Excel (.xlsx)",
            command=self.export_excel,
            variant="primary",
            theme=self._theme,
            fonts=self._fonts,
        )
        self.btn_export_excel.pack(side="right")
        self._themed_widgets.append(self.btn_export_excel)

        if self.supports_csv:
            self.btn_export_csv = ActionButton(
                bar,
                text="Экспорт CSV",
                command=self.export_csv,
                variant="secondary",
                theme=self._theme,
                fonts=self._fonts,
            )
            self.btn_export_csv.pack(side="right", padx=(0, 8))
            self._themed_widgets.append(self.btn_export_csv)
        else:
            self.btn_export_csv = None

        self.btn_copy_summary = ActionButton(
            bar,
            text="Копировать сводку",
            command=self.copy_summary,
            variant="secondary",
            theme=self._theme,
            fonts=self._fonts,
        )
        self.btn_copy_summary.pack(side="right", padx=(0, 8))
        self._themed_widgets.append(self.btn_copy_summary)

    def _on_clear_clicked(self) -> None:
        self.clear()

    # ---------- Вспомогательные фабрики с автотемизацией ----------
    def _register_widget(self, widget: Any) -> Any:
        self._themed_widgets.append(widget)
        return widget

    def _make_label(
        self,
        parent: tk.Misc,
        text: str = "",
        *,
        fg_key: str = "muted",
        bg_key: str = "surface",
        font_key: str = "ui_sm",
        **kwargs: Any,
    ) -> tk.Label:
        lbl = tk.Label(
            parent,
            text=text,
            bg=self._theme[bg_key],
            fg=self._theme[fg_key],
            font=self._fonts[font_key],
            **kwargs,
        )
        self._themed_labels.append((lbl, fg_key, bg_key, font_key))
        return lbl

    def _make_frame(
        self,
        parent: tk.Misc,
        *,
        bg_key: str = "surface",
        **kwargs: Any,
    ) -> tk.Frame:
        frm = tk.Frame(parent, bg=self._theme[bg_key], **kwargs)
        self._themed_frames.append((frm, bg_key))
        return frm

    def _make_error_label(self, parent: tk.Misc, *, bg_key: str = "surface") -> tk.Label:
        return self._make_label(
            parent,
            text="",
            fg_key="danger",
            bg_key=bg_key,
            font_key="ui_sm",
            anchor="w",
            justify="left",
        )

    def _set_inline_error(self, label: tk.Label | None, message: str) -> None:
        if label is None:
            return
        if message:
            label.configure(text=message)
            if not label.winfo_ismapped():
                label.pack(anchor="w", pady=(6, 0), fill="x")
        else:
            label.configure(text="")
            if label.winfo_ismapped():
                label.pack_forget()

    def _ensure_entry_context_menu(self) -> tk.Menu:
        if self._entry_context_menu is not None and self._is_widget_alive(self._entry_context_menu):
            return self._entry_context_menu

        menu = tk.Menu(
            self,
            tearoff=0,
            bg=self._theme["surface"],
            fg=self._theme["text"],
            activebackground=self._theme["primary"],
            activeforeground=self._theme["on_primary"],
            font=self._fonts["ui_sm"],
        )

        def _send_virtual(event_name: str) -> None:
            target = self._menu_target_entry
            if target is not None and self._is_widget_alive(target.entry):
                target.entry.event_generate(event_name)

        def _select_all() -> None:
            target = self._menu_target_entry
            if target is not None and self._is_widget_alive(target.entry):
                target.select_all()

        def _clear_one() -> None:
            target = self._menu_target_entry
            if target is not None and self._is_widget_alive(target.entry):
                self._clear_single_entry(target)

        menu.add_command(label="Вырезать", command=lambda: _send_virtual("<<Cut>>"))
        menu.add_command(label="Копировать", command=lambda: _send_virtual("<<Copy>>"))
        menu.add_command(label="Вставить", command=lambda: _send_virtual("<<Paste>>"))
        menu.add_separator()
        menu.add_command(label="Выделить всё", command=_select_all)
        menu.add_command(label="Очистить", command=_clear_one)
        self._entry_context_menu = menu
        return menu

    def _safe_recalculate(self) -> None:
        if self._is_widget_alive(self):
            self.recalculate()

    def _bind_entry_interactions(self, styled_entry: StyledEntry) -> None:
        styled_entry.set_decimal_sep(self._decimal_sep())
        entry = styled_entry.entry
        entry.bind("<Return>", lambda _e: self.handle_enter(), add="+")
        entry.bind("<Escape>", lambda _e: self._on_escape_in_entry(styled_entry), add="+")
        entry.bind("<<Paste>>", lambda _e: self.after_idle(self._safe_recalculate), add="+")
        entry.bind("<<Cut>>", lambda _e: self.after_idle(self._safe_recalculate), add="+")

        def _popup(event: tk.Event) -> str:
            self._menu_target_entry = styled_entry
            entry.focus_set()
            menu = self._ensure_entry_context_menu()
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()
            return "break"

        entry.bind("<Button-3>", _popup, add="+")

    def _on_escape_in_entry(self, styled_entry: StyledEntry) -> str:
        if styled_entry.get():
            self._clear_single_entry(styled_entry)
        else:
            try:
                self.winfo_toplevel().focus_set()
            except tk.TclError:
                pass
        return "break"

    def _clear_single_entry(self, styled_entry: StyledEntry) -> None:
        styled_entry.clear()
        self.recalculate()

    # ---------- Доступ к контексту приложения ----------
    def _current_vat_rate(self) -> VatRate | None:
        if self._get_vat_rate is not None:
            return self._get_vat_rate()
        return VAT_PRESETS_BY_CODE["22"]

    def _use_comma(self) -> bool:
        if self._get_clipboard_use_comma is not None:
            return bool(self._get_clipboard_use_comma())
        if self._get_decimal_sep is not None:
            return self._get_decimal_sep() != "."
        return True

    def _decimal_sep(self) -> str:
        if self._get_decimal_sep is not None:
            return "," if self._get_decimal_sep() != "." else "."
        if self._get_clipboard_use_comma is not None:
            return "," if self._get_clipboard_use_comma() else "."
        return ","

    def apply_decimal_sep(self, sep: str) -> None:
        """Обновляет разделитель копеек на всех ResultRow вкладки и пересчитывает её."""
        normalized = "," if sep != "." else "."
        for widget in self._themed_widgets:
            if hasattr(widget, "set_decimal_sep") and (
                not isinstance(widget, tk.Misc) or self._is_widget_alive(widget)
            ):
                widget.set_decimal_sep(normalized)
        self._safe_recalculate()

    def _notify_status(self, message: str, is_error: bool = False) -> None:
        if self._show_status_cb is not None:
            self._show_status_cb(message, is_error)

    def _notify_toast(
        self,
        message: str,
        *,
        kind: str = "info",
        duration_ms: int = 3200,
        actions: Sequence[tuple[str, Callable[[], Any]]] | None = None,
    ) -> None:
        if self._show_toast_cb is not None:
            self._show_toast_cb(message, kind=kind, duration_ms=duration_ms, actions=actions)

    def _handle_copy_row(
        self,
        value: Decimal | None,
        is_exempt: bool,
        formatted_text: str,
    ) -> None:
        if value is None and not is_exempt:
            self._notify_status("Нет данных для копирования", is_error=True)
            return

        if self._copy_number_cb is not None:
            self._copy_number_cb(value, is_exempt, formatted_text)
            return

        text = (
            "Без НДС"
            if is_exempt and (value is None or value == Decimal("0"))
            else format_clipboard_number(value, use_comma=self._use_comma())
        )
        if not text:
            self._notify_status("Нет данных для копирования", is_error=True)
            return

        top = self.winfo_toplevel()
        top.clipboard_clear()
        top.clipboard_append(text)
        top.update_idletasks()
        self._notify_status(f"Скопировано в буфер: {text}", is_error=False)

    def _handle_copy_text(self, text: str, status_msg: str = "Сводка скопирована в буфер") -> None:
        if not text.strip():
            self._notify_status("Нет данных для копирования", is_error=True)
            return

        if self._copy_text_cb is not None:
            self._copy_text_cb(text, status_msg)
        else:
            top = self.winfo_toplevel()
            top.clipboard_clear()
            top.clipboard_append(text)
            top.update_idletasks()
            self._notify_status(status_msg, is_error=False)
            self._notify_toast(status_msg, kind="success", duration_ms=2200)

        self.record_history()

    def _save_workbook_via_dialog(self, wb: Workbook, default_filename: str) -> bool:
        if self._save_workbook_cb is not None:
            saved = bool(self._save_workbook_cb(wb, default_filename))
            if saved:
                self.record_history()
            return saved

        filepath = filedialog.asksaveasfilename(
            parent=self.winfo_toplevel(),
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
            self.record_history()
            self._notify_status(f"Сохранено: {saved_path.name}", is_error=False)
            if self._show_toast_cb is not None:
                self._notify_toast(
                    f"Файл сохранён:\n{saved_path.name}",
                    kind="success",
                    duration_ms=5000,
                    actions=[
                        ("Открыть файл", lambda p=saved_path: open_path_in_os(p)),
                        ("Показать в папке", lambda p=saved_path: reveal_path_in_os(p)),
                    ],
                )
            else:
                messagebox.showinfo(
                    "Экспорт завершён",
                    f"Данные сохранены в файл:\n{saved_path}",
                    parent=self.winfo_toplevel(),
                )
            return True
        except Exception as exc:
            messagebox.showerror(
                "Ошибка экспорта",
                f"Не удалось сохранить файл.\nОшибка: {exc}",
                parent=self.winfo_toplevel(),
            )
            return False

    def _save_csv_via_dialog(
        self,
        default_filename: str,
        writer_fn: Callable[[Path, bool], Any],
    ) -> bool:
        if self._save_csv_cb is not None:
            saved = bool(self._save_csv_cb(default_filename, writer_fn))
            if saved:
                self.record_history()
            return saved

        use_comma = self._use_comma()
        filepath = filedialog.asksaveasfilename(
            parent=self.winfo_toplevel(),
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
            res = writer_fn(saved_path, use_comma)
            if isinstance(res, Path):
                saved_path = res
            self._last_export_dir = str(saved_path.parent)
            self.record_history()
            self._notify_status(f"CSV сохранён: {saved_path.name}", is_error=False)
            if self._show_toast_cb is not None:
                self._notify_toast(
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
                parent=self.winfo_toplevel(),
            )
            return False

    def _transfer(self, target_tab_id: str, payload: dict[str, Any]) -> None:
        if self._on_transfer is not None:
            self._on_transfer(target_tab_id, payload)

    @staticmethod
    def _new_entry_id() -> str:
        return uuid.uuid4().hex[:12]

    @staticmethod
    def _now_timestamp() -> str:
        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def record_history(self) -> None:
        if self._on_record_history is None:
            return
        entry = self.get_history_entry()
        if entry is not None:
            self._on_record_history(entry)

    # ---------- Контракт вкладок ----------
    def recalculate(self) -> None:
        """Пересчитывает состояние вкладки."""

    def clear(self) -> None:
        """Очищает поля ввода и сбрасывает результаты."""

    def copy_summary(self) -> None:
        """Копирует полную текстовую сводку вкладки."""

    def export_excel(self) -> None:
        """Проверяет валидность данных и экспортирует расчёт в Excel."""

    def export_csv(self) -> None:
        """Экспортирует данные в CSV (для поддерживаемых вкладок)."""

    def handle_enter(self) -> None:
        """Обработка нажатия Enter в поле ввода (копирует главный итог)."""
        row = self.get_primary_result_row()
        if row is not None and (row.value is not None or row.is_exempt):
            row.trigger_copy()
        else:
            self._notify_status("Нет данных для копирования", is_error=True)

    def get_primary_result_row(self) -> ResultRow | None:
        return None

    def focus_primary(self) -> None:
        """Ставит фокус на основное поле ввода вкладки."""

    def get_history_entry(self) -> HistoryEntry | None:
        return None

    def get_template_snapshot(self) -> TemplateItem | None:
        return None

    def load_payload(self, payload: dict[str, Any]) -> None:
        """Восстанавливает состояние вкладки из словаря."""

    @staticmethod
    def _is_widget_alive(widget: Any) -> bool:
        try:
            return bool(widget.winfo_exists())
        except tk.TclError:
            return False

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts

        self.configure(bg=theme["bg"])
        if self._action_wrap is not None:
            self._action_wrap.configure(bg=theme["bg"])
        if self.action_divider is not None:
            self.action_divider.configure(bg=theme["border"])
        if self.action_bar is not None:
            self.action_bar.configure(bg=theme["bg"])
        self.scroll_frame.apply_theme(theme)

        self._themed_frames = [
            (frame, bg_key)
            for frame, bg_key in self._themed_frames
            if self._is_widget_alive(frame)
        ]
        for frame, bg_key in self._themed_frames:
            frame.configure(bg=theme[bg_key])

        self._themed_labels = [
            (label, fg_key, bg_key, font_key)
            for label, fg_key, bg_key, font_key in self._themed_labels
            if self._is_widget_alive(label)
        ]
        for label, fg_key, bg_key, font_key in self._themed_labels:
            label.configure(
                bg=theme[bg_key],
                fg=theme[fg_key],
                font=self._fonts[font_key],
            )

        self._themed_widgets = [
            widget
            for widget in self._themed_widgets
            if not isinstance(widget, tk.Misc) or self._is_widget_alive(widget)
        ]
        for widget in self._themed_widgets:
            if hasattr(widget, "apply_theme"):
                try:
                    widget.apply_theme(theme, self._fonts)
                except TypeError:
                    widget.apply_theme(theme)

        if self._entry_context_menu is not None and self._is_widget_alive(self._entry_context_menu):
            self._entry_context_menu.configure(
                bg=theme["surface"],
                fg=theme["text"],
                activebackground=theme["primary"],
                activeforeground=theme["on_primary"],
                font=self._fonts["ui_sm"],
            )
