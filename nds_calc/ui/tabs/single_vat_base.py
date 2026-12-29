# -*- coding: utf-8 -*-
"""Общая база для одиночных расчётов НДС (начисление сверху и выделение из суммы)."""

from __future__ import annotations

from decimal import Decimal, InvalidOperation
import tkinter as tk
from typing import Any, Literal

from ...core.formatters import format_rate_with_suffix, format_rub, format_summary_single
from ...core.math import (
    calculate_add_vat,
    calculate_extract_vat,
    format_calculated_rate,
    parse_decimal,
)
from ...core.models import HistoryEntry, SingleVatResult, TemplateItem, VatRate
from ..widgets import ActionButton, Card, ResultRow, StyledEntry
from .base import BaseTab


class _SingleVatTab(BaseTab):
    """Базовая вкладка для простого начисления или выделения НДС."""

    operation_mode: Literal["add", "extract"] = "add"
    card_title: str = ""
    card_subtitle: str = ""
    input_label_text: str = ""
    default_input_value: str = "100000"
    invalid_input_msg: str = "Введите корректную сумму"
    empty_input_msg: str = "Введите сумму перед выполнением операции"
    input_row_label: str = "Сумма:"
    output_row_label: str = "Итого:"
    output_exempt_label: str = "Итого (Без НДС):"
    hint_formula_text: str = ""
    history_prefix: str = ""
    template_prefix: str = ""

    def __init__(self, parent: tk.Misc, **kwargs: Any) -> None:
        super().__init__(parent, **kwargs)
        self._last_result: SingleVatResult | None = None
        self._build_ui()
        self.recalculate()

    def _transfer_specs(self) -> list[tuple[str, Any]]:
        return []

    def _build_ui(self) -> None:
        sep = self._decimal_sep()

        input_card = self._register_widget(
            Card(
                self.body,
                title=self.card_title,
                subtitle=self.card_subtitle,
                theme=self._theme,
                fonts=self._fonts,
            )
        )
        input_card.pack(fill="x", pady=(0, 8))

        self._make_label(
            input_card,
            text=self.input_label_text,
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(anchor="w", pady=(0, 4))

        self.entry_amount = self._register_widget(
            StyledEntry(
                input_card,
                default_value=self.default_input_value,
                unit="₽",
                theme=self._theme,
                fonts=self._fonts,
                on_change=lambda _v: self.recalculate(),
                on_clear=self.clear,
                select_on_focus=True,
                show_clear_button=True,
            )
        )
        self.entry_amount.pack(fill="x")
        self._bind_entry_interactions(self.entry_amount)

        self.error_label = self._make_error_label(input_card, bg_key="surface")
        self.usn_hint_label = self._make_label(
            input_card,
            text="Ставка УСН (5% / 7%): налог исчисляется без права на вычет входного НДС (ст. 164, 171 НК РФ).",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
            anchor="w",
            justify="left",
        )

        res_card = self._register_widget(
            Card(
                self.body,
                title="Результат расчёта",
                theme=self._theme,
                fonts=self._fonts,
            )
        )
        res_card.pack(fill="x", pady=(0, 8))

        grid = self._make_frame(res_card, bg_key="surface")
        grid.pack(fill="x")
        grid.columnconfigure(0, weight=1)

        self.row_input = self._register_widget(
            ResultRow(
                grid,
                self.input_row_label,
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_input.grid(row=0, column=0, sticky="ew", pady=2)

        self.row_vat = self._register_widget(
            ResultRow(
                grid,
                "НДС:",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_vat.grid(row=1, column=0, sticky="ew", pady=2)

        self.row_output = self._register_widget(
            ResultRow(
                grid,
                self.output_row_label,
                is_bold=True,
                role="summary",
                show_divider=False,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_output.grid(row=2, column=0, sticky="ew", pady=2)

        transfer_bar = self._make_frame(res_card, bg_key="surface")
        transfer_bar.pack(fill="x", pady=(12, 0))
        self._make_label(
            transfer_bar,
            text="Перенести:",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(side="left", padx=(0, 8))

        specs = self._transfer_specs()
        for idx, (btn_text, callback) in enumerate(specs):
            btn = self._register_widget(
                ActionButton(
                    transfer_bar,
                    text=btn_text,
                    command=callback,
                    variant="secondary",
                    theme=self._theme,
                    fonts=self._fonts,
                    takefocus=0,
                    padx=10,
                    pady=3,
                )
            )
            btn.pack(side="left", padx=(0, 6 if idx < len(specs) - 1 else 0))

        hint_card = self._register_widget(
            Card(
                self.body,
                bg_key="surface_alt",
                theme=self._theme,
                fonts=self._fonts,
                padx=14,
                pady=8,
            )
        )
        hint_card.pack(fill="x")
        hint_lbl = self._make_label(
            hint_card,
            text=self.hint_formula_text,
            fg_key="muted",
            bg_key="surface_alt",
            font_key="ui_sm",
            justify="left",
            anchor="w",
            wraplength=580,
        )
        hint_lbl.pack(fill="x")
        hint_card.bind(
            "<Configure>",
            lambda e, l=hint_lbl: l.configure(wraplength=max(260, e.width - 32)),
            add="+",
        )

    def _sync_usn_hint(self, rate: VatRate | None) -> None:
        is_usn = rate is not None and rate.code in ("usn_5", "usn_7")
        if is_usn and not self.usn_hint_label.winfo_ismapped():
            self.usn_hint_label.pack(anchor="w", pady=(6, 0), fill="x")
        elif not is_usn and self.usn_hint_label.winfo_ismapped():
            self.usn_hint_label.pack_forget()

    def _reset_results(self) -> None:
        self._last_result = None
        self.row_input.clear_value()
        self.row_vat.clear_value()
        self.row_output.clear_value()

    def recalculate(self) -> None:
        raw = self.entry_amount.get().strip()
        if not raw:
            self.entry_amount.set_error(False)
            self._set_inline_error(self.error_label, "")
            self._sync_usn_hint(self._current_vat_rate())
            self._reset_results()
            return

        try:
            amount_val = parse_decimal(raw, default=None, allow_negative=True)
        except (ValueError, InvalidOperation):
            self.entry_amount.set_error(True, self.invalid_input_msg)
            self._set_inline_error(self.error_label, self.invalid_input_msg)
            self._sync_usn_hint(self._current_vat_rate())
            self._reset_results()
            return

        rate = self._current_vat_rate()
        self._sync_usn_hint(rate)
        if rate is None:
            self.entry_amount.set_error(False)
            self._set_inline_error(self.error_label, "Проверьте пользовательскую ставку НДС.")
            self._reset_results()
            return

        self.entry_amount.set_error(False)
        self._set_inline_error(self.error_label, "")

        if self.operation_mode == "add":
            res = calculate_add_vat(amount_val, rate)
            in_val, out_val = res.base, res.total
            if rate.is_exempt:
                vat_label = "НДС:"
            else:
                vat_label = f"НДС ({format_rate_with_suffix(rate)}):"
        else:
            res = calculate_extract_vat(amount_val, rate)
            in_val, out_val = res.total, res.base
            if rate.is_exempt:
                vat_label = "НДС:"
            elif rate.percent > 0:
                vat_label = f"в т.ч. НДС ({format_rate_with_suffix(rate)}, расчётная {format_calculated_rate(rate)}):"
            else:
                vat_label = f"в т.ч. НДС ({format_rate_with_suffix(rate)}):"

        self._last_result = res
        self.row_input.set_value(in_val, role="default")
        self.row_vat.set_value(
            res.vat,
            is_exempt=rate.is_exempt,
            role="vat",
            label_text=vat_label,
        )
        self.row_output.set_value(
            out_val,
            role="summary",
            label_text=self.output_exempt_label if rate.is_exempt else self.output_row_label,
        )

    def _ensure_valid_result(self) -> SingleVatResult | None:
        self.recalculate()
        if self._last_result is not None:
            return self._last_result

        if not self.entry_amount.get().strip():
            self.entry_amount.set_error(True, self.empty_input_msg)
            self._set_inline_error(self.error_label, self.empty_input_msg)
            self._notify_status(self.empty_input_msg, is_error=True)
            self.entry_amount.entry.focus_set()
        else:
            self._notify_status("Исправьте ошибки ввода", is_error=True)
        return None

    def clear(self) -> None:
        self.entry_amount.set("")
        self.entry_amount.set_error(False)
        self._set_inline_error(self.error_label, "")
        self._reset_results()
        self.entry_amount.entry.focus_set()

    def copy_summary(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        self._handle_copy_text(
            format_summary_single(res, decimal_sep=self._decimal_sep()),
            "Сводка расчёта скопирована",
        )

    def export_excel(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        from ...export.excel import export_single_vat_workbook

        wb, filename = export_single_vat_workbook(res)
        self._save_workbook_via_dialog(wb, filename)

    def get_primary_result_row(self) -> ResultRow | None:
        return self.row_output

    def focus_primary(self) -> None:
        self.entry_amount.entry.focus_set()
        self.entry_amount.select_all()

    def get_payload(self) -> dict[str, Any]:
        rate = self._current_vat_rate()
        return {
            "amount": self.entry_amount.get().strip(),
            "rate_code": rate.code if rate is not None else "22",
        }

    def load_payload(self, payload: dict[str, Any]) -> None:
        if "amount" in payload:
            self.entry_amount.set(str(payload["amount"]))
        self.recalculate()

    def get_history_entry(self) -> HistoryEntry | None:
        if self._last_result is None:
            return None
        res = self._last_result
        sep = self._decimal_sep()
        first = res.base if self.operation_mode == "add" else res.total
        second = res.total if self.operation_mode == "add" else res.base
        return HistoryEntry(
            id=self._new_entry_id(),
            timestamp=self._now_timestamp(),
            mode=self.tab_id,
            title=f"{self.history_prefix}: {format_rub(first, decimal_sep=sep)} → {format_rub(second, decimal_sep=sep)}",
            rate_label=format_rate_with_suffix(res.vat_rate),
            summary_text=format_summary_single(res, decimal_sep=sep),
            payload=self.get_payload(),
        )

    def get_template_snapshot(self) -> TemplateItem | None:
        if self._last_result is None:
            return None
        res = self._last_result
        val = res.base if self.operation_mode == "add" else res.total
        return TemplateItem(
            id=self._new_entry_id(),
            name=f"{self.template_prefix} {format_rub(val, decimal_sep=self._decimal_sep())}",
            mode=self.tab_id,
            created_at=self._now_timestamp(),
            payload=self.get_payload(),
        )
