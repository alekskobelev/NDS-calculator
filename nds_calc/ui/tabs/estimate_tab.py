# -*- coding: utf-8 -*-
"""Вкладка 5: Многострочная смета / счёт с копеечной сверкой и импортом из Excel (TSV)."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
import tkinter as tk
from tkinter import messagebox
from typing import Any

from ...core.formatters import format_rate_with_suffix, format_rub, format_summary_estimate
from ...core.math import calculate_estimate, make_custom_vat_rate, parse_decimal
from ...core.models import (
    EstimateResult,
    HistoryEntry,
    LineItem,
    TemplateItem,
    VAT_PRESETS,
    VAT_PRESETS_BY_CODE,
    VatRate,
)
from ...core.tsv import parse_estimate_tsv
from ..widgets import ActionButton, Card, ResultRow, ScrollableFrame, StyledEntry
from .base import BaseTab, SegmentedToggle


@dataclass
class _EstimateRowWidgets:
    frame: tk.Frame
    idx_label: tk.Label
    name_entry: StyledEntry
    qty_entry: StyledEntry
    unit_entry: StyledEntry
    price_entry: StyledEntry
    price_mode_btn: ActionButton
    rate_btn: ActionButton
    total_label: tk.Label
    del_btn: ActionButton
    price_is_with_vat: bool = False
    rate_code: str = "global"
    has_error: bool = False
    has_value: bool = False


class EstimateTab(BaseTab):
    """Вкладка расчёта сметы/счёта из нескольких позиций."""

    tab_id = "estimate"
    tab_title = "Смета"
    supports_csv = True

    def __init__(self, parent: tk.Misc, **kwargs: Any) -> None:
        super().__init__(parent, **kwargs)
        self._rows: list[_EstimateRowWidgets] = []
        self._selected_idx: int = 0
        self._last_result: EstimateResult | None = None
        self._rate_menu: tk.Menu | None = None
        self._rate_menu_target: _EstimateRowWidgets | None = None
        self._is_pristine_defaults: bool = True
        self._build_ui()
        self._add_default_rows()
        self.recalculate()

    def _build_ui(self) -> None:
        sep = self._decimal_sep()

        ctrl_card = self._register_widget(
            Card(
                self.body,
                title="Список позиций / Смета",
                subtitle="Копеечная сверка по строкам и по ставкам",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        ctrl_card.pack(fill="x", pady=(0, 6))

        # Панель действий над таблицей
        tools_row = self._make_frame(ctrl_card, bg_key="surface")
        tools_row.pack(fill="x", pady=(0, 5))

        self.btn_add_row = self._register_widget(
            ActionButton(
                tools_row,
                text="+ Позиция",
                command=self._on_add_row,
                variant="primary",
                theme=self._theme,
                fonts=self._fonts,
                padx=10,
                pady=4,
            )
        )
        self.btn_add_row.pack(side="left", padx=(0, 6))

        self.btn_dup_row = self._register_widget(
            ActionButton(
                tools_row,
                text="Дублировать",
                command=self._on_duplicate_row,
                variant="secondary",
                theme=self._theme,
                fonts=self._fonts,
                padx=10,
                pady=4,
            )
        )
        self.btn_dup_row.pack(side="left", padx=(0, 6))

        self.btn_del_row = self._register_widget(
            ActionButton(
                tools_row,
                text="Удалить",
                command=self._on_delete_selected,
                variant="secondary",
                theme=self._theme,
                fonts=self._fonts,
                padx=10,
                pady=4,
            )
        )
        self.btn_del_row.pack(side="left", padx=(0, 6))

        self.btn_paste_tsv = self._register_widget(
            ActionButton(
                tools_row,
                text="Вставить из Excel (TSV)",
                command=self._paste_tsv,
                variant="secondary",
                theme=self._theme,
                fonts=self._fonts,
                padx=10,
                pady=4,
            )
        )
        self.btn_paste_tsv.pack(side="right")

        # Параметры округления и точности
        opts_row = self._make_frame(ctrl_card, bg_key="surface")
        opts_row.pack(fill="x", pady=(0, 2))

        self._make_label(
            opts_row,
            text="Округление НДС:",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(side="left", padx=(0, 6))

        self.toggle_rounding = self._register_widget(
            SegmentedToggle(
                opts_row,
                [("per_line", "По строкам"), ("per_rate_group", "По группе ставки")],
                initial="per_line",
                on_change=lambda _v: self.recalculate(),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=8,
                pady_btn=2,
            )
        )
        self.toggle_rounding.pack(side="left", padx=(0, 14))

        self._make_label(
            opts_row,
            text="Цена:",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(side="left", padx=(0, 6))

        self.toggle_precision = self._register_widget(
            SegmentedToggle(
                opts_row,
                [(2, "2 знака"), (4, "4 знака")],
                initial=2,
                on_change=lambda _v: self.recalculate(),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=8,
                pady_btn=2,
            )
        )
        self.toggle_precision.pack(side="left")

        self._make_label(
            ctrl_card,
            text="По строкам — УПД / ПП № 1137; по группе — сверка итогового НДС.",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
            anchor="w",
        ).pack(fill="x", pady=(0, 4))

        # Заголовок таблицы
        hdr = self._make_frame(ctrl_card, bg_key="surface_alt")
        hdr.pack(fill="x", pady=(2, 0))
        self._configure_table_columns(hdr, include_scrollbar_gutter=True)

        hdr_divider = self._make_frame(ctrl_card, bg_key="divider", height=1)
        hdr_divider.pack(fill="x", pady=(0, 4))

        headers = [
            (0, "№", "center"),
            (1, "Наименование", "w"),
            (2, "Кол-во", "e"),
            (3, "Ед.", "center"),
            (4, "Цена", "e"),
            (5, "Режим", "center"),
            (6, "Ставка", "center"),
            (7, "Итого с НДС", "e"),
            (8, "", "center"),
        ]
        for col, text, anchor in headers:
            lbl = self._make_label(
                hdr,
                text=text,
                fg_key="muted",
                bg_key="surface_alt",
                font_key="ui_sm_bold",
                anchor=anchor,
            )
            lbl.grid(row=0, column=col, sticky="ew", padx=2, pady=4)

        # Прокручиваемый список строк позиций
        self.rows_scroll = self._register_widget(
            ScrollableFrame(ctrl_card, theme=self._theme, bg_key="surface")
        )
        self.rows_scroll.set_viewport_height(135)
        self.rows_scroll.pack(fill="x", expand=False)
        self.rows_container = self.rows_scroll.content

        self.error_label = self._make_error_label(ctrl_card, bg_key="surface")

        # Карточка итогов
        self.summary_card = self._register_widget(
            Card(
                self.body,
                title="Итоги по смете",
                bg_key="summary_bg",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        self.summary_card.pack(fill="x", pady=(0, 2))

        sum_grid = self._make_frame(self.summary_card, bg_key="summary_bg")
        sum_grid.pack(fill="x")
        sum_grid.columnconfigure(0, weight=1)

        self.row_total_base = self._register_widget(
            ResultRow(
                sum_grid,
                "Итого без НДС:",
                bg_key="summary_bg",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_total_base.grid(row=0, column=0, sticky="ew", pady=2)

        self.row_total_vat = self._register_widget(
            ResultRow(
                sum_grid,
                "Итого НДС:",
                bg_key="summary_bg",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_total_vat.grid(row=1, column=0, sticky="ew", pady=2)

        self.row_total_with_vat = self._register_widget(
            ResultRow(
                sum_grid,
                "Всего с НДС:",
                is_bold=True,
                bg_key="summary_bg",
                role="summary",
                show_divider=False,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_total_with_vat.grid(row=2, column=0, sticky="ew", pady=2)

        self.lbl_rounding_info = self._make_label(
            self.summary_card,
            text="",
            fg_key="muted",
            bg_key="summary_bg",
            font_key="ui_sm",
            anchor="w",
            justify="left",
        )
        self.lbl_rounding_info.pack(fill="x", pady=(4, 0))

    @staticmethod
    def _configure_table_columns(frame: tk.Frame, *, include_scrollbar_gutter: bool = False) -> None:
        col_specs = (
            (0, 0, 24),
            (1, 2, 176),
            (2, 0, 48),
            (3, 0, 38),
            (4, 0, 108),
            (5, 0, 64),
            (6, 0, 82),
            (7, 0, 96),
            (8, 0, 28),
        )
        for col, weight, minsize in col_specs:
            frame.columnconfigure(col, weight=weight, minsize=minsize)
        if include_scrollbar_gutter:
            frame.columnconfigure(9, weight=0, minsize=8)

    @staticmethod
    def _normalize_number_sep(raw: str, sep: str) -> str:
        text = raw.strip()
        if not text:
            return raw
        try:
            parse_decimal(text, default=None, allow_negative=False)
        except (ValueError, InvalidOperation):
            return raw
        return text.replace(".", ",") if sep == "," else text.replace(",", ".")

    def apply_decimal_sep(self, sep: str) -> None:
        normalized = "," if sep != "." else "."
        for r in self._rows:
            r.qty_entry.set(self._normalize_number_sep(r.qty_entry.get(), normalized))
            r.price_entry.set(self._normalize_number_sep(r.price_entry.get(), normalized))
        super().apply_decimal_sep(normalized)

    def _add_default_rows(self) -> None:
        self._append_row(name="Товар / Услуга 1", qty="1", unit="шт", price="10000")
        self._append_row(name="Товар / Услуга 2", qty="2", unit="шт", price="5000")
        self._is_pristine_defaults = True

    def get_price_precision(self) -> int:
        return int(self.toggle_precision.get())

    def set_price_precision(self, precision: int, *, notify: bool = False) -> None:
        if precision in (2, 4):
            self.toggle_precision.set(precision, notify=notify)
            if not notify:
                self.recalculate()

    def get_rounding_mode(self) -> str:
        return str(self.toggle_rounding.get())

    def set_rounding_mode(self, mode: str, *, notify: bool = False) -> None:
        if mode in ("per_line", "per_rate_group"):
            self.toggle_rounding.set(mode, notify=notify)
            if not notify:
                self.recalculate()

    def _rate_display(self, rate_code: str) -> str:
        if rate_code == "global":
            rate = self._current_vat_rate()
            return f"Общ. ({format_rate_with_suffix(rate)})" if rate else "Общая"
        if rate_code in VAT_PRESETS_BY_CODE:
            return VAT_PRESETS_BY_CODE[rate_code].label
        if rate_code.startswith("custom_"):
            return f"{rate_code[len('custom_'):]}%"
        return rate_code

    def _resolve_row_rate(self, rate_code: str) -> VatRate | None:
        if rate_code == "global":
            return self._current_vat_rate()
        if rate_code in VAT_PRESETS_BY_CODE:
            return VAT_PRESETS_BY_CODE[rate_code]
        if rate_code.startswith("custom_"):
            try:
                return make_custom_vat_rate(rate_code[len("custom_"):])
            except ValueError:
                return None
        return self._current_vat_rate()

    def _on_row_cell_edited(self) -> None:
        self._is_pristine_defaults = False
        self.recalculate()

    def _append_row(
        self,
        *,
        name: str = "",
        qty: str = "1",
        unit: str = "шт",
        price: str = "",
        price_is_with_vat: bool = False,
        rate_code: str = "global",
    ) -> _EstimateRowWidgets:
        row_frame = tk.Frame(self.rows_container, bg=self._theme["surface"], pady=2)
        row_frame.pack(fill="x")
        self._configure_table_columns(row_frame)

        idx_lbl = tk.Label(
            row_frame,
            text=str(len(self._rows) + 1),
            bg=self._theme["surface"],
            fg=self._theme["muted"],
            font=self._fonts["ui_sm_bold"],
            anchor="center",
        )
        idx_lbl.grid(row=0, column=0, sticky="ew", padx=2)

        name_entry = StyledEntry(
            row_frame,
            default_value=name,
            unit="",
            width=12,
            theme=self._theme,
            fonts=self._fonts,
            on_change=lambda _v: self._on_row_cell_edited(),
            select_on_focus=False,
            show_clear_button=False,
        )
        name_entry.configure(padx=4, pady=2)
        name_entry.grid(row=0, column=1, sticky="ew", padx=2)
        self._bind_entry_interactions(name_entry)

        qty_entry = StyledEntry(
            row_frame,
            default_value=qty,
            unit="",
            width=5,
            theme=self._theme,
            fonts=self._fonts,
            on_change=lambda _v: self._on_row_cell_edited(),
            select_on_focus=True,
            show_clear_button=False,
            justify="right",
        )
        qty_entry.configure(padx=4, pady=2)
        qty_entry.grid(row=0, column=2, sticky="ew", padx=2)
        self._bind_entry_interactions(qty_entry)

        unit_entry = StyledEntry(
            row_frame,
            default_value=unit,
            unit="",
            width=3,
            theme=self._theme,
            fonts=self._fonts,
            on_change=lambda _v: self._on_row_cell_edited(),
            select_on_focus=True,
            show_clear_button=False,
            justify="center",
        )
        unit_entry.configure(padx=4, pady=2)
        unit_entry.grid(row=0, column=3, sticky="ew", padx=2)
        self._bind_entry_interactions(unit_entry)

        price_entry = StyledEntry(
            row_frame,
            default_value=price,
            unit="",
            width=8,
            theme=self._theme,
            fonts=self._fonts,
            on_change=lambda _v: self._on_row_cell_edited(),
            select_on_focus=True,
            show_clear_button=False,
            format_thousands=True,
            pad_decimals=True,
            decimal_sep=self._decimal_sep(),
            justify="right",
        )
        price_entry.configure(padx=4, pady=2)
        price_entry.grid(row=0, column=4, sticky="ew", padx=2)
        self._bind_entry_interactions(price_entry)

        row_obj_holder: list[_EstimateRowWidgets] = []

        price_mode_btn = ActionButton(
            row_frame,
            text="с НДС" if price_is_with_vat else "без НДС",
            command=lambda: self._toggle_row_price_mode(row_obj_holder[0]),
            variant="chip",
            theme=self._theme,
            fonts=self._fonts,
            active=price_is_with_vat,
            takefocus=0,
            padx=4,
            pady=3,
        )
        price_mode_btn.grid(row=0, column=5, sticky="ew", padx=2)

        rate_btn = ActionButton(
            row_frame,
            text=self._rate_display(rate_code),
            command=lambda: self._open_rate_menu(row_obj_holder[0]),
            variant="chip",
            theme=self._theme,
            fonts=self._fonts,
            takefocus=0,
            padx=4,
            pady=3,
        )
        rate_btn.grid(row=0, column=6, sticky="ew", padx=2)

        total_label = tk.Label(
            row_frame,
            text="—",
            bg=self._theme["surface"],
            fg=self._theme["muted"],
            font=self._fonts["mono"],
            anchor="e",
        )
        total_label.grid(row=0, column=7, sticky="ew", padx=2)

        del_btn = ActionButton(
            row_frame,
            text="×",
            command=lambda: self._delete_row(row_obj_holder[0]),
            variant="secondary",
            theme=self._theme,
            fonts=self._fonts,
            takefocus=0,
            padx=4,
            pady=2,
        )
        del_btn.grid(row=0, column=8, sticky="ew", padx=2)

        row_obj = _EstimateRowWidgets(
            frame=row_frame,
            idx_label=idx_lbl,
            name_entry=name_entry,
            qty_entry=qty_entry,
            unit_entry=unit_entry,
            price_entry=price_entry,
            price_mode_btn=price_mode_btn,
            rate_btn=rate_btn,
            total_label=total_label,
            del_btn=del_btn,
            price_is_with_vat=price_is_with_vat,
            rate_code=rate_code,
        )
        row_obj_holder.append(row_obj)
        self._rows.append(row_obj)

        for w in (
            row_frame,
            idx_lbl,
            name_entry.entry,
            qty_entry.entry,
            unit_entry.entry,
            price_entry.entry,
            total_label,
        ):
            w.bind("<Button-1>", lambda _e, ro=row_obj: self._select_row_widget(ro), add="+")
            w.bind("<FocusIn>", lambda _e, ro=row_obj: self._select_row_widget(ro), add="+")

        self._reindex_rows()
        self.rows_scroll._sync_scroll_region()
        return row_obj

    def _select_row_widget(self, row_obj: _EstimateRowWidgets) -> None:
        if row_obj in self._rows:
            self._selected_idx = self._rows.index(row_obj)
            self._refresh_row_highlights()

    def _refresh_row_highlights(self) -> None:
        for idx, r in enumerate(self._rows):
            is_sel = idx == self._selected_idx
            bg = self._theme["surface_alt"] if is_sel else self._theme["surface"]
            r.frame.configure(bg=bg)
            r.idx_label.configure(
                bg=bg,
                fg=self._theme["primary"] if is_sel else self._theme["muted"],
            )
            if r.has_error:
                total_fg = self._theme["danger"]
            elif r.has_value:
                total_fg = self._theme["text"]
            else:
                total_fg = self._theme["muted"]
            r.total_label.configure(bg=bg, fg=total_fg)

    def _reindex_rows(self) -> None:
        for idx, r in enumerate(self._rows):
            r.idx_label.configure(text=str(idx + 1))
        if self._rows:
            self._selected_idx = max(0, min(self._selected_idx, len(self._rows) - 1))
        self._refresh_row_highlights()

    def _toggle_row_price_mode(self, row_obj: _EstimateRowWidgets) -> None:
        self._is_pristine_defaults = False
        row_obj.price_is_with_vat = not row_obj.price_is_with_vat
        row_obj.price_mode_btn.configure(
            text="с НДС" if row_obj.price_is_with_vat else "без НДС"
        )
        row_obj.price_mode_btn.set_active(row_obj.price_is_with_vat)
        self.recalculate()

    def _ensure_rate_menu(self) -> tk.Menu:
        if self._rate_menu is not None and self._is_widget_alive(self._rate_menu):
            return self._rate_menu

        menu = tk.Menu(
            self,
            tearoff=0,
            bg=self._theme["surface"],
            fg=self._theme["text"],
            activebackground=self._theme["primary"],
            activeforeground=self._theme["on_primary"],
            font=self._fonts["ui_sm"],
        )
        menu.add_command(
            label="Общая ставка",
            command=lambda: self._apply_menu_rate("global"),
        )
        menu.add_separator()
        for preset in VAT_PRESETS:
            menu.add_command(
                label=preset.label,
                command=lambda c=preset.code: self._apply_menu_rate(c),
            )
        self._rate_menu = menu
        return menu

    def _apply_menu_rate(self, rate_code: str) -> None:
        target = self._rate_menu_target
        if target is not None and target in self._rows:
            self._set_row_rate(target, rate_code)

    def _open_rate_menu(self, row_obj: _EstimateRowWidgets) -> None:
        self._rate_menu_target = row_obj
        menu = self._ensure_rate_menu()
        x = row_obj.rate_btn.winfo_rootx()
        y = row_obj.rate_btn.winfo_rooty() + row_obj.rate_btn.winfo_height()
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def _set_row_rate(self, row_obj: _EstimateRowWidgets, rate_code: str) -> None:
        self._is_pristine_defaults = False
        row_obj.rate_code = rate_code
        row_obj.rate_btn.configure(text=self._rate_display(rate_code))
        self.recalculate()

    def _on_add_row(self) -> None:
        self._is_pristine_defaults = False
        new_row = self._append_row(
            name=f"Позиция {len(self._rows) + 1}",
            qty="1",
            unit="шт",
            price="",
        )
        self._selected_idx = len(self._rows) - 1
        self._refresh_row_highlights()
        new_row.name_entry.entry.focus_set()
        self.recalculate()

    def _on_duplicate_row(self) -> None:
        self._is_pristine_defaults = False
        if not self._rows:
            self._on_add_row()
            return
        src = self._rows[self._selected_idx]
        new_row = self._append_row(
            name=src.name_entry.get(),
            qty=src.qty_entry.get(),
            unit=src.unit_entry.get(),
            price=src.price_entry.get(),
            price_is_with_vat=src.price_is_with_vat,
            rate_code=src.rate_code,
        )
        self._selected_idx = len(self._rows) - 1
        self._refresh_row_highlights()
        new_row.price_entry.entry.focus_set()
        self.recalculate()

    def _on_delete_selected(self) -> None:
        if not self._rows:
            return
        self._delete_row(self._rows[self._selected_idx])

    def _delete_row(self, row_obj: _EstimateRowWidgets) -> None:
        self._is_pristine_defaults = False
        if len(self._rows) <= 1:
            row_obj.name_entry.set("")
            row_obj.qty_entry.set("1")
            row_obj.unit_entry.set("шт")
            row_obj.price_entry.set("")
            row_obj.price_is_with_vat = False
            row_obj.price_mode_btn.configure(text="без НДС")
            row_obj.price_mode_btn.set_active(False)
            row_obj.rate_code = "global"
            row_obj.rate_btn.configure(text=self._rate_display("global"))
            self.recalculate()
            return

        self._rows.remove(row_obj)
        row_obj.frame.destroy()
        self._reindex_rows()
        self.rows_scroll._sync_scroll_region()
        self.recalculate()

    def _should_replace_existing_rows_on_paste(self) -> bool:
        if self._is_pristine_defaults:
            return True
        if len(self._rows) == 1:
            first_row = self._rows[0]
            if (
                first_row.price_entry.get().strip() in ("", "0")
                and first_row.name_entry.get().strip() in ("", "Позиция 1")
                and first_row.qty_entry.get().strip() in ("", "1")
            ):
                return True
        return False

    def _paste_tsv(self) -> None:
        try:
            raw_clip = self.winfo_toplevel().clipboard_get()
        except tk.TclError:
            self._notify_status("Буфер обмена пуст", is_error=True)
            return

        try:
            parsed_rows = parse_estimate_tsv(raw_clip)
        except ValueError as exc:
            self._notify_status(str(exc), is_error=True)
            self._notify_toast(str(exc), kind="error", duration_ms=4000)
            return

        if not parsed_rows:
            self._notify_status("В буфере обмена нет строк для вставки", is_error=True)
            return

        if self._should_replace_existing_rows_on_paste():
            for existing in self._rows:
                existing.frame.destroy()
            self._rows.clear()
            self._selected_idx = 0

        self._is_pristine_defaults = False
        err_count = 0
        sep = self._decimal_sep()
        for item in parsed_rows:
            if item.get("error"):
                err_count += 1
            qty_raw = str(item.get("qty", "1"))
            price_raw = str(item.get("price", ""))
            self._append_row(
                name=str(item.get("name", "Позиция")),
                qty=self._normalize_number_sep(qty_raw, sep),
                unit=str(item.get("unit", "шт")),
                price=self._normalize_number_sep(price_raw, sep),
                price_is_with_vat=bool(item.get("price_is_with_vat", False)),
                rate_code=str(item.get("rate_code", "global")),
            )

        self.recalculate()
        if err_count > 0:
            msg = f"Вставлено позиций: {len(parsed_rows)} (требуют проверки: {err_count})"
            self._notify_status(msg, is_error=True)
            self._notify_toast(msg, kind="error", duration_ms=4000)
        else:
            self._notify_status(f"Добавлено позиций из буфера: {len(parsed_rows)}", is_error=False)

    def _collect_items(self) -> tuple[list[LineItem], bool]:
        """Собирает валидные позиции. Возвращает (items, has_errors)."""
        items: list[LineItem] = []
        has_errors = False

        for row in self._rows:
            if row.rate_code == "global":
                row.rate_btn.configure(text=self._rate_display("global"))

            raw_qty = row.qty_entry.get().strip()
            raw_price = row.price_entry.get().strip()
            row_name = row.name_entry.get().strip() or "Позиция"
            row_unit = row.unit_entry.get().strip() or "шт"

            row_err = False
            qty_val = Decimal("0")
            price_val = Decimal("0")

            if not raw_qty:
                row.qty_entry.set_error(True, "Укажите количество")
                row_err = True
            else:
                try:
                    qty_val = parse_decimal(raw_qty, default=None, allow_negative=False)
                    row.qty_entry.set_error(False)
                except (ValueError, InvalidOperation):
                    row.qty_entry.set_error(True, "Некорректное количество")
                    row_err = True

            if not raw_price:
                row.price_entry.set_error(False)
                row.has_value = False
                if row_err:
                    has_errors = True
                    row.has_error = True
                    row.total_label.configure(text="Ошибка", fg=self._theme["danger"])
                else:
                    row.has_error = False
                    row.total_label.configure(text="—", fg=self._theme["muted"])
                continue

            try:
                price_val = parse_decimal(raw_price, default=None, allow_negative=False)
                row.price_entry.set_error(False)
            except (ValueError, InvalidOperation):
                row.price_entry.set_error(True, "Некорректная цена")
                row_err = True

            rate_obj = self._resolve_row_rate(row.rate_code)
            if rate_obj is None:
                row_err = True

            if row_err:
                has_errors = True
                row.has_error = True
                row.has_value = False
                row.total_label.configure(text="Ошибка", fg=self._theme["danger"])
                continue

            assert rate_obj is not None
            row.has_error = False
            items.append(
                LineItem(
                    name=row_name,
                    qty=qty_val,
                    unit=row_unit,
                    price=price_val,
                    vat_rate=rate_obj,
                    price_is_with_vat=row.price_is_with_vat,
                )
            )

        return items, has_errors

    def _reset_summary(self) -> None:
        self._last_result = None
        self.row_total_base.clear_value()
        self.row_total_vat.clear_value()
        self.row_total_with_vat.clear_value()
        self.lbl_rounding_info.configure(text="")

    def recalculate(self) -> None:
        items, has_errors = self._collect_items()

        global_rate = self._current_vat_rate()
        if global_rate is None and any(r.rate_code == "global" for r in self._rows):
            self._set_inline_error(self.error_label, "Проверьте пользовательскую ставку НДС.")
            self._reset_summary()
            return

        if has_errors:
            self._set_inline_error(self.error_label, "Проверьте количество и цены в подсвеченных строках.")
            self._reset_summary()
            return

        self._set_inline_error(self.error_label, "")
        if not items:
            self._reset_summary()
            return

        try:
            res = calculate_estimate(
                items,
                rounding_mode=self.toggle_rounding.get(),
                price_precision=int(self.toggle_precision.get()),
            )
        except (ValueError, InvalidOperation) as exc:
            self._set_inline_error(self.error_label, str(exc))
            self._reset_summary()
            return

        self._last_result = res
        sep = self._decimal_sep()

        filled_rows = [r for r in self._rows if r.price_entry.get().strip()]
        for row_widget, line_res in zip(filled_rows, res.items):
            row_widget.has_error = False
            row_widget.has_value = True
            row_widget.total_label.configure(
                text=format_rub(line_res.total, decimal_sep=sep),
                fg=self._theme["text"],
            )

        self.row_total_base.set_value(res.total_base, role="default")
        self.row_total_vat.set_value(res.total_vat, role="vat")
        self.row_total_with_vat.set_value(res.total_with_vat, role="summary")

        info_parts: list[str] = []
        if res.rounding_diff_vat != 0:
            sign = "+" if res.rounding_diff_vat > 0 else ""
            info_parts.append(
                f"Копеечная разница (группы − строки): {sign}{format_rub(res.rounding_diff_vat, decimal_sep=sep)}"
            )
        else:
            info_parts.append("Копеечных расхождений между строками и группами нет")

        if len(res.groups) > 1:
            grp_txt = " • ".join(
                f"{format_rate_with_suffix(g.vat_rate)}: НДС {format_rub(g.group_vat if res.rounding_mode == 'per_rate_group' else g.lines_vat_sum, decimal_sep=sep)}"
                for g in res.groups
            )
            info_parts.append(grp_txt)

        self.lbl_rounding_info.configure(text=" | ".join(info_parts))

    def _ensure_valid_result(self) -> EstimateResult | None:
        self.recalculate()
        if self._last_result is not None and self._last_result.items:
            return self._last_result

        if not self.error_label.cget("text"):
            msg = "Заполните цену хотя бы в одной позиции сметы"
            if self._rows:
                self._rows[0].price_entry.set_error(True, msg)
            self._set_inline_error(self.error_label, msg)
        self._notify_status("Исправьте ошибки в смете", is_error=True)
        return None

    def _on_clear_clicked(self) -> None:
        self.clear(confirm=True)

    def clear(self, *, confirm: bool = False) -> None:
        if confirm:
            filled_count = sum(1 for r in self._rows if r.price_entry.get().strip())
            if filled_count > 1:
                ok = messagebox.askyesno(
                    "Очистка сметы",
                    "Очистить все позиции сметы?",
                    parent=self.winfo_toplevel(),
                )
                if not ok:
                    return

        for row in self._rows:
            row.frame.destroy()
        self._rows.clear()
        self._selected_idx = 0
        self._append_row(name="Позиция 1", qty="1", unit="шт", price="")
        self._is_pristine_defaults = True
        self._set_inline_error(self.error_label, "")
        self._reset_summary()
        self._rows[0].price_entry.entry.focus_set()

    def copy_summary(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        self._handle_copy_text(
            format_summary_estimate(res, decimal_sep=self._decimal_sep()),
            "Сводка сметы скопирована",
        )

    def export_excel(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        from ...export.excel import export_estimate_workbook

        wb, filename = export_estimate_workbook(res)
        self._save_workbook_via_dialog(wb, filename)

    def export_csv(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        from ...export.csv_exporter import export_estimate_csv, make_csv_filename

        self._save_csv_via_dialog(
            make_csv_filename("Смета_НДС"),
            lambda path, use_comma: export_estimate_csv(res, path, use_comma=use_comma),
        )

    def get_primary_result_row(self) -> ResultRow | None:
        return self.row_total_with_vat

    def focus_primary(self) -> None:
        if self._rows:
            self._rows[0].name_entry.entry.focus_set()

    def get_payload(self) -> dict[str, Any]:
        global_rate = self._current_vat_rate()
        return {
            "rate_code": global_rate.code if global_rate is not None else "22",
            "rounding_mode": self.toggle_rounding.get(),
            "price_precision": int(self.toggle_precision.get()),
            "items": [
                {
                    "name": r.name_entry.get(),
                    "qty": r.qty_entry.get(),
                    "unit": r.unit_entry.get(),
                    "price": r.price_entry.get(),
                    "price_is_with_vat": r.price_is_with_vat,
                    "rate_code": r.rate_code,
                }
                for r in self._rows
            ],
        }

    def load_payload(self, payload: dict[str, Any]) -> None:
        rounding = payload.get("rounding_mode")
        if rounding in ("per_line", "per_rate_group"):
            self.toggle_rounding.set(rounding, notify=False)

        if "price_precision" in payload:
            try:
                prec = int(payload["price_precision"])
            except (TypeError, ValueError):
                prec = 2
            if prec in (2, 4):
                self.toggle_precision.set(prec, notify=False)

        items_data = payload.get("items")
        validated_items: list[dict[str, Any]] = []
        if isinstance(items_data, list):
            for item in items_data:
                if not isinstance(item, dict):
                    continue
                validated_items.append(
                    {
                        "name": str(item.get("name", "")),
                        "qty": str(item.get("qty", "1")),
                        "unit": str(item.get("unit", "шт")),
                        "price": str(item.get("price", "")),
                        "price_is_with_vat": bool(item.get("price_is_with_vat", False)),
                        "rate_code": str(item.get("rate_code", "global")),
                    }
                )

        if validated_items:
            for r in self._rows:
                r.frame.destroy()
            self._rows.clear()
            self._selected_idx = 0
            for item_kwargs in validated_items:
                self._append_row(**item_kwargs)
            self._is_pristine_defaults = False
        elif not self._rows:
            self._append_row(name="Позиция 1", qty="1", unit="шт", price="")
            self._is_pristine_defaults = True

        self.recalculate()

    def get_history_entry(self) -> HistoryEntry | None:
        if self._last_result is None:
            return None
        res = self._last_result
        sep = self._decimal_sep()
        if not res.groups:
            rate_label = "—"
        elif len(res.groups) > 1:
            rate_label = "Смешанная"
        else:
            rate_label = format_rate_with_suffix(res.groups[0].vat_rate)

        return HistoryEntry(
            id=self._new_entry_id(),
            timestamp=self._now_timestamp(),
            mode=self.tab_id,
            title=f"Смета ({len(res.items)} поз.): {format_rub(res.total_with_vat, decimal_sep=sep)}",
            rate_label=rate_label,
            summary_text=format_summary_estimate(res, decimal_sep=sep),
            payload=self.get_payload(),
        )

    def get_template_snapshot(self) -> TemplateItem | None:
        if self._last_result is None:
            return None
        return TemplateItem(
            id=self._new_entry_id(),
            name=f"Смета ({len(self._last_result.items)} поз.)",
            mode=self.tab_id,
            created_at=self._now_timestamp(),
            payload=self.get_payload(),
        )

    def apply_theme(self, theme: dict[str, str], fonts: dict[str, Any] | None = None) -> None:
        super().apply_theme(theme, fonts)
        for r in self._rows:
            r.name_entry.apply_theme(theme, self._fonts)
            r.qty_entry.apply_theme(theme, self._fonts)
            r.unit_entry.apply_theme(theme, self._fonts)
            r.price_entry.apply_theme(theme, self._fonts)
            r.price_mode_btn.apply_theme(theme, self._fonts)
            r.rate_btn.apply_theme(theme, self._fonts)
            r.del_btn.apply_theme(theme, self._fonts)
            r.idx_label.configure(font=self._fonts["ui_sm_bold"])
            r.total_label.configure(font=self._fonts["mono"])
        self._refresh_row_highlights()
        if self._rate_menu is not None and self._is_widget_alive(self._rate_menu):
            self._rate_menu.configure(
                bg=theme["surface"],
                fg=theme["text"],
                activebackground=theme["primary"],
                activeforeground=theme["on_primary"],
                font=self._fonts["ui_sm"],
            )
