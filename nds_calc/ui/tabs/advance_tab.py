# -*- coding: utf-8 -*-
"""Вкладка 3: Авансы и отгрузка (с зачётом авансового НДС и двумя режимами ввода)."""

from __future__ import annotations

from decimal import InvalidOperation
import tkinter as tk
from typing import Any

from ...core.formatters import format_rate_with_suffix, format_rub, format_summary_advance
from ...core.math import calculate_advance_vat, format_calculated_rate, parse_decimal
from ...core.models import AdvanceResult, HistoryEntry, TemplateItem, VatRate
from ..widgets import Card, ResultRow, StyledEntry
from .base import BaseTab, SegmentedToggle


class AdvanceTab(BaseTab):
    """Вкладка расчёта НДС при получении аванса и последующей отгрузке."""

    tab_id = "advance"
    tab_title = "Авансы"

    def __init__(self, parent: tk.Misc, **kwargs: Any) -> None:
        super().__init__(parent, **kwargs)
        self._last_result: AdvanceResult | None = None
        self._layout_mode: tuple[bool, bool] | None = None
        self._last_layout_width = -1
        self._build_ui()
        self.recalculate()

    def _build_ui(self) -> None:
        input_card = self._register_widget(
            Card(
                self.body,
                title="Аванс и последующая отгрузка",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        input_card.pack(fill="x", pady=(0, 6))

        if input_card.header_frame is not None:
            self.toggle_second_mode = self._register_widget(
                SegmentedToggle(
                    input_card.header_frame,
                    [("rest", "Отгрузка"), ("contract_total", "Общая сумма договора")],
                    initial="rest",
                    on_change=lambda _v: self._on_mode_changed(),
                    theme=self._theme,
                    fonts=self._fonts,
                    padx_btn=8,
                    pady_btn=2,
                )
            )
            self.toggle_second_mode.pack(side="right")
            self._make_label(
                input_card.header_frame,
                text="Второе поле:",
                fg_key="muted",
                bg_key="surface",
                font_key="ui_sm",
            ).pack(side="right", padx=(0, 6))

        self.inputs_grid = self._make_frame(input_card, bg_key="surface")
        self.inputs_grid.pack(fill="x")

        # Левый блок ввода: Аванс
        self.adv_input_col = self._make_frame(self.inputs_grid, bg_key="surface")
        adv_hdr = self._make_frame(self.adv_input_col, bg_key="surface")
        adv_hdr.pack(fill="x", pady=(0, 4))
        self.lbl_adv_input = self._make_label(
            adv_hdr,
            text="Аванс (с НДС)",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        )
        self.lbl_adv_input.pack(side="left")

        self.toggle_adv_vat = self._register_widget(
            SegmentedToggle(
                adv_hdr,
                [(True, "с НДС"), (False, "без НДС")],
                initial=True,
                on_change=lambda _v: self._on_mode_changed(),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=7,
                pady_btn=2,
            )
        )
        self.toggle_adv_vat.pack(side="right")

        self.entry_adv = self._register_widget(
            StyledEntry(
                self.adv_input_col,
                default_value="122000",
                unit="₽",
                theme=self._theme,
                fonts=self._fonts,
                on_change=lambda _v: self.recalculate(),
                on_clear=self.recalculate,
                select_on_focus=True,
                show_clear_button=True,
            )
        )
        self.entry_adv.pack(fill="x")
        self._bind_entry_interactions(self.entry_adv)

        # Правый блок ввода: Отгрузка / Общая сумма договора
        self.second_input_col = self._make_frame(self.inputs_grid, bg_key="surface")
        sec_hdr = self._make_frame(self.second_input_col, bg_key="surface")
        sec_hdr.pack(fill="x", pady=(0, 4))
        self.lbl_second_input = self._make_label(
            sec_hdr,
            text="Отгрузка (без НДС)",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        )
        self.lbl_second_input.pack(side="left")

        self.toggle_second_vat = self._register_widget(
            SegmentedToggle(
                sec_hdr,
                [(False, "без НДС"), (True, "с НДС")],
                initial=False,
                on_change=lambda _v: self._on_mode_changed(),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=7,
                pady_btn=2,
            )
        )
        self.toggle_second_vat.pack(side="right")

        self.entry_second = self._register_widget(
            StyledEntry(
                self.second_input_col,
                default_value="100000",
                unit="₽",
                theme=self._theme,
                fonts=self._fonts,
                on_change=lambda _v: self.recalculate(),
                on_clear=self.recalculate,
                select_on_focus=True,
                show_clear_button=True,
            )
        )
        self.entry_second.pack(fill="x")
        self._bind_entry_interactions(self.entry_second)

        self.error_label = self._make_error_label(input_card, bg_key="surface")
        self.usn_hint_label = self._make_label(
            input_card,
            text="Ставка УСН (5% / 7%): налог начисляется без права на вычет входного НДС (ст. 164, 171 НК РФ).",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
            anchor="w",
            justify="left",
        )

        # Две карточки расчёта (адаптивный reflow < 720px)
        self.cards_container = self._make_frame(self.body, bg_key="bg")
        self.cards_container.pack(fill="x", pady=(0, 6))

        self.card_adv = self._register_widget(
            Card(
                self.cards_container,
                title="Расчёт по авансу",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        grid_adv = self._make_frame(self.card_adv, bg_key="surface")
        grid_adv.pack(fill="x")
        grid_adv.columnconfigure(0, weight=1)

        sep = self._decimal_sep()
        self.row_adv_base = self._register_widget(
            ResultRow(
                grid_adv,
                "База:",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_adv_base.grid(row=0, column=0, sticky="ew", pady=1)

        self.row_adv_vat = self._register_widget(
            ResultRow(
                grid_adv,
                "НДС:",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_adv_vat.grid(row=1, column=0, sticky="ew", pady=1)

        self.row_adv_total = self._register_widget(
            ResultRow(
                grid_adv,
                "Аванс с НДС:",
                is_bold=True,
                role="default",
                show_divider=False,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_adv_total.grid(row=2, column=0, sticky="ew", pady=1)

        self.card_rest = self._register_widget(
            Card(
                self.cards_container,
                title="Расчёт по отгрузке",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        grid_rest = self._make_frame(self.card_rest, bg_key="surface")
        grid_rest.pack(fill="x")
        grid_rest.columnconfigure(0, weight=1)

        self.row_rest_base = self._register_widget(
            ResultRow(
                grid_rest,
                "Без НДС:",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_rest_base.grid(row=0, column=0, sticky="ew", pady=1)

        self.row_rest_vat = self._register_widget(
            ResultRow(
                grid_rest,
                "НДС:",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_rest_vat.grid(row=1, column=0, sticky="ew", pady=1)

        self.row_rest_total = self._register_widget(
            ResultRow(
                grid_rest,
                "К отгрузке:",
                is_bold=True,
                role="default",
                show_divider=False,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_rest_total.grid(row=2, column=0, sticky="ew", pady=1)

        # Итоговая карточка договора
        self.card_summary = self._register_widget(
            Card(
                self.body,
                title="Итоги по договору и зачёт НДС",
                bg_key="summary_bg",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        self.card_summary.pack(fill="x", pady=(0, 2))

        self.lbl_overpaid_badge = self._make_label(
            self.card_summary,
            text="⚠ Переплата: аванс превышает сумму договора (сумма к возврату покупателю).",
            fg_key="danger",
            bg_key="summary_bg",
            font_key="ui_sm_bold",
            anchor="w",
            justify="left",
        )

        grid_sum = self._make_frame(self.card_summary, bg_key="summary_bg")
        grid_sum.pack(fill="x")
        grid_sum.columnconfigure(0, weight=1)

        self.row_contract_base = self._register_widget(
            ResultRow(
                grid_sum,
                "База по договору:",
                bg_key="summary_bg",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_contract_base.grid(row=0, column=0, sticky="ew", pady=2)

        self.row_contract_vat = self._register_widget(
            ResultRow(
                grid_sum,
                "Общий НДС по договору:",
                bg_key="summary_bg",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_contract_vat.grid(row=1, column=0, sticky="ew", pady=2)

        self.row_contract_total = self._register_widget(
            ResultRow(
                grid_sum,
                "Всего по договору с НДС:",
                bg_key="summary_bg",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_contract_total.grid(row=2, column=0, sticky="ew", pady=2)

        self.row_adv_deduction = self._register_widget(
            ResultRow(
                grid_sum,
                "Вычет авансового НДС:",
                bg_key="summary_bg",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_adv_deduction.grid(row=3, column=0, sticky="ew", pady=2)

        self.row_net_vat = self._register_widget(
            ResultRow(
                grid_sum,
                "НДС к доплате при отгрузке:",
                is_bold=True,
                bg_key="summary_bg",
                role="vat",
                show_divider=True,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_net_vat.grid(row=4, column=0, sticky="ew", pady=2)

        self.row_uncredited_vat = self._register_widget(
            ResultRow(
                grid_sum,
                "Незачтённый авансовый НДС:",
                bg_key="summary_bg",
                role="vat",
                show_divider=True,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_uncredited_vat.grid(row=5, column=0, sticky="ew", pady=2)
        self.row_uncredited_vat.grid_remove()

        self.row_total_vat = self._register_widget(
            ResultRow(
                grid_sum,
                "Всего НДС по сделке:",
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
        self.row_total_vat.grid(row=6, column=0, sticky="ew", pady=2)

        self.body.bind("<Configure>", self._on_body_configure, add="+")
        self._apply_responsive_layout(720)
        self._sync_input_labels()

    def _on_body_configure(self, event: tk.Event) -> None:
        if abs(event.width - self._last_layout_width) < 8:
            return
        self._last_layout_width = event.width
        self._apply_responsive_layout(event.width)

    def _apply_responsive_layout(self, width: int) -> None:
        narrow_inputs = width < 580
        narrow_cards = width < 720
        mode = (narrow_inputs, narrow_cards)
        if mode == self._layout_mode:
            return
        self._layout_mode = mode

        self.adv_input_col.grid_forget()
        self.second_input_col.grid_forget()
        self.card_adv.grid_forget()
        self.card_rest.grid_forget()

        if narrow_inputs:
            self.inputs_grid.columnconfigure(0, weight=1)
            self.inputs_grid.columnconfigure(1, weight=0)
            self.adv_input_col.grid(row=0, column=0, sticky="ew", pady=(0, 8))
            self.second_input_col.grid(row=1, column=0, sticky="ew")
        else:
            self.inputs_grid.columnconfigure(0, weight=1)
            self.inputs_grid.columnconfigure(1, weight=1)
            self.adv_input_col.grid(row=0, column=0, sticky="new", padx=(0, 8))
            self.second_input_col.grid(row=0, column=1, sticky="new", padx=(8, 0))

        if narrow_cards:
            self.cards_container.columnconfigure(0, weight=1)
            self.cards_container.columnconfigure(1, weight=0)
            self.card_adv.grid(row=0, column=0, sticky="ew", pady=(0, 10))
            self.card_rest.grid(row=1, column=0, sticky="ew")
        else:
            self.cards_container.columnconfigure(0, weight=1)
            self.cards_container.columnconfigure(1, weight=1)
            self.card_adv.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
            self.card_rest.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

    def _sync_input_labels(self) -> None:
        adv_is_with_vat = bool(self.toggle_adv_vat.get())
        sec_is_with_vat = bool(self.toggle_second_vat.get())
        sec_mode = self.toggle_second_mode.get()

        self.lbl_adv_input.configure(text="Аванс (с НДС)" if adv_is_with_vat else "Аванс (без НДС)")
        sec_title = "Сумма договора" if sec_mode == "contract_total" else "Отгрузка"
        self.lbl_second_input.configure(
            text=f"{sec_title} ({'с НДС' if sec_is_with_vat else 'без НДС'})"
        )

    def _on_mode_changed(self) -> None:
        self._sync_input_labels()
        self.recalculate()

    def _sync_usn_hint(self, rate: VatRate | None) -> None:
        is_usn = rate is not None and rate.code in ("usn_5", "usn_7")
        if is_usn and not self.usn_hint_label.winfo_ismapped():
            self.usn_hint_label.pack(anchor="w", pady=(6, 0), fill="x")
        elif not is_usn and self.usn_hint_label.winfo_ismapped():
            self.usn_hint_label.pack_forget()

    def _reset_results(self) -> None:
        self._last_result = None
        for row in (
            self.row_adv_base,
            self.row_adv_vat,
            self.row_adv_total,
            self.row_rest_base,
            self.row_rest_vat,
            self.row_rest_total,
            self.row_contract_base,
            self.row_contract_vat,
            self.row_contract_total,
            self.row_adv_deduction,
            self.row_net_vat,
            self.row_uncredited_vat,
            self.row_total_vat,
        ):
            row.clear_value()
        self.row_uncredited_vat.grid_remove()
        if self.lbl_overpaid_badge.winfo_ismapped():
            self.lbl_overpaid_badge.pack_forget()

    def recalculate(self) -> None:
        raw_adv = self.entry_adv.get().strip()
        raw_sec = self.entry_second.get().strip()

        if not raw_adv and not raw_sec:
            self.entry_adv.set_error(False)
            self.entry_second.set_error(False)
            self._set_inline_error(self.error_label, "")
            self._sync_usn_hint(self._current_vat_rate())
            self._reset_results()
            return

        errors: list[str] = []
        adv_val = None
        sec_val = None

        if not raw_adv:
            self.entry_adv.set_error(False)
            errors.append("Введите сумму аванса")
        else:
            try:
                adv_val = parse_decimal(raw_adv, default=None, allow_negative=False)
                self.entry_adv.set_error(False)
            except (ValueError, InvalidOperation):
                msg = "Некорректная или отрицательная сумма аванса"
                self.entry_adv.set_error(True, msg)
                errors.append(msg)

        if not raw_sec:
            self.entry_second.set_error(False)
            errors.append("Введите сумму отгрузки или договора")
        else:
            try:
                sec_val = parse_decimal(raw_sec, default=None, allow_negative=False)
                self.entry_second.set_error(False)
            except (ValueError, InvalidOperation):
                msg = "Некорректная или отрицательная сумма во втором поле"
                self.entry_second.set_error(True, msg)
                errors.append(msg)

        rate = self._current_vat_rate()
        self._sync_usn_hint(rate)

        if errors or adv_val is None or sec_val is None:
            self._set_inline_error(self.error_label, "; ".join(errors))
            self._reset_results()
            return

        if rate is None:
            self._set_inline_error(self.error_label, "Проверьте пользовательскую ставку НДС.")
            self._reset_results()
            return

        res = calculate_advance_vat(
            adv_val,
            sec_val,
            rate,
            adv_is_with_vat=bool(self.toggle_adv_vat.get()),
            second_is_with_vat=bool(self.toggle_second_vat.get()),
            second_mode=self.toggle_second_mode.get(),
        )
        self._last_result = res

        if res.is_overpaid:
            self._set_inline_error(
                self.error_label,
                "Переплата / к возврату покупателю: сумма аванса превышает общую сумму договора.",
            )
            if not self.lbl_overpaid_badge.winfo_ismapped():
                self.lbl_overpaid_badge.pack(anchor="w", pady=(0, 6), fill="x")
        else:
            self._set_inline_error(self.error_label, "")
            if self.lbl_overpaid_badge.winfo_ismapped():
                self.lbl_overpaid_badge.pack_forget()

        rate_txt = format_rate_with_suffix(rate)
        if rate.is_exempt:
            adv_vat_lbl = "НДС:"
            rest_vat_lbl = "НДС:"
        else:
            calc_txt = (
                format_calculated_rate(rate)
                if rate.percent > 0
                else rate_txt
            )
            adv_vat_lbl = (
                f"НДС ({calc_txt}):"
                if res.adv_is_with_vat
                else f"НДС ({rate_txt}):"
            )
            rest_vat_lbl = (
                f"НДС ({calc_txt}):"
                if res.second_is_with_vat
                else f"НДС ({rate_txt}):"
            )

        self.row_adv_base.set_value(res.adv_base, role="default")
        self.row_adv_vat.set_value(res.adv_vat, is_exempt=rate.is_exempt, role="vat", label_text=adv_vat_lbl)
        self.row_adv_total.set_value(res.adv_total, role="default")

        self.row_rest_base.set_value(res.rest_base, role="default")
        self.row_rest_vat.set_value(res.rest_vat, is_exempt=rate.is_exempt, role="vat", label_text=rest_vat_lbl)
        self.row_rest_total.set_value(res.rest_total, role="default")

        self.row_contract_base.set_value(res.contract_base, role="default")
        self.row_contract_vat.set_value(res.contract_vat, is_exempt=rate.is_exempt, role="vat")
        self.row_contract_total.set_value(res.contract_total, role="default")
        self.row_adv_deduction.set_value(res.adv_vat_deduction, is_exempt=rate.is_exempt, role="default")
        self.row_net_vat.set_value(res.net_vat_payable, is_exempt=rate.is_exempt, role="vat")

        if res.uncredited_adv_vat > 0:
            self.row_uncredited_vat.grid()
            self.row_uncredited_vat.set_value(res.uncredited_adv_vat, is_exempt=rate.is_exempt, role="vat")
        else:
            self.row_uncredited_vat.clear_value()
            self.row_uncredited_vat.grid_remove()

        self.row_total_vat.set_value(res.total_vat, is_exempt=rate.is_exempt, role="summary")

    def _ensure_valid_result(self) -> AdvanceResult | None:
        self.recalculate()
        if self._last_result is not None:
            return self._last_result

        if not self.entry_adv.get().strip():
            self.entry_adv.set_error(True, "Введите сумму аванса")
        if not self.entry_second.get().strip():
            self.entry_second.set_error(True, "Введите вторую сумму")
        self._set_inline_error(self.error_label, "Заполните корректно оба поля перед выполнением операции.")
        self._notify_status("Исправьте ошибки ввода", is_error=True)
        return None

    def clear(self) -> None:
        self.entry_adv.set("")
        self.entry_second.set("")
        self.entry_adv.set_error(False)
        self.entry_second.set_error(False)
        self._set_inline_error(self.error_label, "")
        self._reset_results()
        self.entry_adv.entry.focus_set()

    def copy_summary(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        self._handle_copy_text(
            format_summary_advance(res, decimal_sep=self._decimal_sep()),
            "Сводка по авансам скопирована",
        )

    def export_excel(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        from ...export.excel import export_advance_workbook

        wb, filename = export_advance_workbook(res)
        self._save_workbook_via_dialog(wb, filename)

    def get_primary_result_row(self) -> ResultRow | None:
        return self.row_total_vat

    def focus_primary(self) -> None:
        self.entry_adv.entry.focus_set()
        self.entry_adv.select_all()

    def get_payload(self) -> dict[str, Any]:
        rate = self._current_vat_rate()
        return {
            "adv_amount": self.entry_adv.get().strip(),
            "second_amount": self.entry_second.get().strip(),
            "adv_is_with_vat": bool(self.toggle_adv_vat.get()),
            "second_is_with_vat": bool(self.toggle_second_vat.get()),
            "second_mode": self.toggle_second_mode.get(),
            "rate_code": rate.code if rate is not None else "22",
        }

    def load_payload(self, payload: dict[str, Any]) -> None:
        if "adv_is_with_vat" in payload:
            self.toggle_adv_vat.set(bool(payload["adv_is_with_vat"]), notify=False)
        if "second_is_with_vat" in payload:
            self.toggle_second_vat.set(bool(payload["second_is_with_vat"]), notify=False)
        if "second_mode" in payload:
            self.toggle_second_mode.set(payload["second_mode"], notify=False)
        if "adv_amount" in payload:
            self.entry_adv.set(str(payload["adv_amount"]))
        if "second_amount" in payload:
            self.entry_second.set(str(payload["second_amount"]))
        self._sync_input_labels()
        self.recalculate()

    def get_history_entry(self) -> HistoryEntry | None:
        if self._last_result is None:
            return None
        res = self._last_result
        sep = self._decimal_sep()
        return HistoryEntry(
            id=self._new_entry_id(),
            timestamp=self._now_timestamp(),
            mode=self.tab_id,
            title=f"Аванс {format_rub(res.adv_total, decimal_sep=sep)} / Договор {format_rub(res.contract_total, decimal_sep=sep)}",
            rate_label=format_rate_with_suffix(res.vat_rate),
            summary_text=format_summary_advance(res, decimal_sep=sep),
            payload=self.get_payload(),
        )

    def get_template_snapshot(self) -> TemplateItem | None:
        if self._last_result is None:
            return None
        return TemplateItem(
            id=self._new_entry_id(),
            name=f"Авансы ({format_rub(self._last_result.contract_total, decimal_sep=self._decimal_sep())})",
            mode=self.tab_id,
            created_at=self._now_timestamp(),
            payload=self.get_payload(),
        )
