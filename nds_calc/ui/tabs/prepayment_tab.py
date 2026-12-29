# -*- coding: utf-8 -*-
"""Вкладка 4: Предоплата / Постоплата по договору (обратный и прямой расчёт)."""

from __future__ import annotations

from decimal import InvalidOperation
import tkinter as tk
from typing import Any

from ...core.formatters import format_rate_with_suffix, format_rub, format_summary_prepayment
from ...core.math import calculate_prepayment_vat, format_decimal_plain, parse_decimal
from ...core.models import HistoryEntry, PrepaymentResult, TemplateItem, VatRate
from ..widgets import Card, ResultRow, StyledEntry
from .base import BaseTab, SegmentedToggle


class PrepaymentTab(BaseTab):
    """Вкладка разбиения договора на предоплату и постоплату."""

    tab_id = "prepayment"
    tab_title = "Предоплата"

    def __init__(self, parent: tk.Misc, **kwargs: Any) -> None:
        super().__init__(parent, **kwargs)
        self._last_result: PrepaymentResult | None = None
        self._layout_mode: tuple[bool, bool] | None = None
        self._last_layout_width = -1
        self._build_ui()
        self.recalculate()

    def _build_ui(self) -> None:
        input_card = self._register_widget(
            Card(
                self.body,
                title="Предоплата и постоплата",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        input_card.pack(fill="x", pady=(0, 6))

        if input_card.header_frame is not None:
            self.toggle_prep_mode = self._register_widget(
                SegmentedToggle(
                    input_card.header_frame,
                    [
                        ("percent", "%"),
                        ("fixed_without_vat", "фикс. без НДС"),
                        ("fixed_with_vat", "фикс. с НДС"),
                    ],
                    initial="percent",
                    on_change=lambda _v: self._on_prep_mode_changed(),
                    theme=self._theme,
                    fonts=self._fonts,
                    padx_btn=7,
                    pady_btn=2,
                )
            )
            self.toggle_prep_mode.pack(side="right")

        self.inputs_grid = self._make_frame(input_card, bg_key="surface")
        self.inputs_grid.pack(fill="x")

        # Левый блок: общая стоимость договора
        self.cost_col = self._make_frame(self.inputs_grid, bg_key="surface")
        cost_hdr = self._make_frame(self.cost_col, bg_key="surface")
        cost_hdr.pack(fill="x", pady=(0, 4))
        self.lbl_cost = self._make_label(
            cost_hdr,
            text="Общая стоимость договора (без НДС)",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        )
        self.lbl_cost.pack(side="left")

        self.toggle_contract_vat = self._register_widget(
            SegmentedToggle(
                cost_hdr,
                [(False, "без НДС"), (True, "с НДС")],
                initial=False,
                on_change=lambda _v: self._on_mode_changed(),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=7,
                pady_btn=2,
            )
        )
        self.toggle_contract_vat.pack(side="right")

        self.entry_cost = self._register_widget(
            StyledEntry(
                self.cost_col,
                default_value="500000",
                unit="₽",
                theme=self._theme,
                fonts=self._fonts,
                on_change=lambda _v: self.recalculate(),
                on_clear=self.recalculate,
                select_on_focus=True,
                show_clear_button=True,
            )
        )
        self.entry_cost.pack(fill="x")
        self._bind_entry_interactions(self.entry_cost)

        # Правый блок: величина предоплаты
        self.prep_col = self._make_frame(self.inputs_grid, bg_key="surface")
        prep_hdr = self._make_frame(self.prep_col, bg_key="surface")
        prep_hdr.pack(fill="x", pady=(0, 4))
        self.lbl_prep_input = self._make_label(
            prep_hdr,
            text="Размер предоплаты",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        )
        self.lbl_prep_input.pack(side="left")

        self.entry_prep_val = self._register_widget(
            StyledEntry(
                self.prep_col,
                default_value="30",
                unit="%",
                theme=self._theme,
                fonts=self._fonts,
                on_change=lambda _v: self.recalculate(),
                on_clear=self.recalculate,
                select_on_focus=True,
                show_clear_button=True,
            )
        )
        self.entry_prep_val.pack(fill="x")
        self._bind_entry_interactions(self.entry_prep_val)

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

        # Две карточки: Предоплата и Постоплата (reflow < 720px)
        self.cards_container = self._make_frame(self.body, bg_key="bg")
        self.cards_container.pack(fill="x", pady=(0, 6))

        sep = self._decimal_sep()

        self.card_prep = self._register_widget(
            Card(
                self.cards_container,
                title="Предоплата",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        grid_prep = self._make_frame(self.card_prep, bg_key="surface")
        grid_prep.pack(fill="x")
        grid_prep.columnconfigure(0, weight=1)

        self.row_prep_base = self._register_widget(
            ResultRow(
                grid_prep,
                "Без НДС:",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_prep_base.grid(row=0, column=0, sticky="ew", pady=2)

        self.row_prep_vat = self._register_widget(
            ResultRow(
                grid_prep,
                "НДС:",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_prep_vat.grid(row=1, column=0, sticky="ew", pady=2)

        self.row_prep_total = self._register_widget(
            ResultRow(
                grid_prep,
                "С НДС:",
                is_bold=True,
                role="default",
                show_divider=False,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_prep_total.grid(row=2, column=0, sticky="ew", pady=2)

        self.card_post = self._register_widget(
            Card(
                self.cards_container,
                title="Постоплата",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        grid_post = self._make_frame(self.card_post, bg_key="surface")
        grid_post.pack(fill="x")
        grid_post.columnconfigure(0, weight=1)

        self.row_post_base = self._register_widget(
            ResultRow(
                grid_post,
                "Без НДС:",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_post_base.grid(row=0, column=0, sticky="ew", pady=2)

        self.row_post_vat = self._register_widget(
            ResultRow(
                grid_post,
                "НДС:",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_post_vat.grid(row=1, column=0, sticky="ew", pady=2)

        self.row_post_total = self._register_widget(
            ResultRow(
                grid_post,
                "С НДС:",
                is_bold=True,
                role="default",
                show_divider=False,
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_post_total.grid(row=2, column=0, sticky="ew", pady=2)

        # Итоги по проекту
        self.card_final = self._register_widget(
            Card(
                self.body,
                title="Итоги по проекту",
                subtitle="Доля предоплаты: 30%",
                bg_key="summary_bg",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        self.card_final.pack(fill="x", pady=(0, 2))

        grid_final = self._make_frame(self.card_final, bg_key="summary_bg")
        grid_final.pack(fill="x")
        grid_final.columnconfigure(0, weight=1)

        self.row_final_base = self._register_widget(
            ResultRow(
                grid_final,
                "Общая стоимость (без НДС):",
                bg_key="summary_bg",
                role="default",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_final_base.grid(row=0, column=0, sticky="ew", pady=2)

        self.row_final_vat = self._register_widget(
            ResultRow(
                grid_final,
                "Общий НДС по проекту:",
                bg_key="summary_bg",
                role="vat",
                decimal_sep=sep,
                theme=self._theme,
                fonts=self._fonts,
                on_copy=self._handle_copy_row,
            )
        )
        self.row_final_vat.grid(row=1, column=0, sticky="ew", pady=2)

        self.row_final_total = self._register_widget(
            ResultRow(
                grid_final,
                "Общая стоимость (с НДС):",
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
        self.row_final_total.grid(row=2, column=0, sticky="ew", pady=2)

        self.body.bind("<Configure>", self._on_body_configure, add="+")
        self._apply_responsive_layout(720)
        self._sync_labels()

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

        self.cost_col.grid_forget()
        self.prep_col.grid_forget()
        self.card_prep.grid_forget()
        self.card_post.grid_forget()

        if narrow_inputs:
            self.inputs_grid.columnconfigure(0, weight=1)
            self.inputs_grid.columnconfigure(1, weight=0)
            self.cost_col.grid(row=0, column=0, sticky="ew", pady=(0, 8))
            self.prep_col.grid(row=1, column=0, sticky="ew")
        else:
            self.inputs_grid.columnconfigure(0, weight=3)
            self.inputs_grid.columnconfigure(1, weight=2)
            self.cost_col.grid(row=0, column=0, sticky="new", padx=(0, 8))
            self.prep_col.grid(row=0, column=1, sticky="new", padx=(8, 0))

        if narrow_cards:
            self.cards_container.columnconfigure(0, weight=1)
            self.cards_container.columnconfigure(1, weight=0)
            self.card_prep.grid(row=0, column=0, sticky="ew", pady=(0, 10))
            self.card_post.grid(row=1, column=0, sticky="ew")
        else:
            self.cards_container.columnconfigure(0, weight=1)
            self.cards_container.columnconfigure(1, weight=1)
            self.card_prep.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
            self.card_post.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

    def _sync_labels(self) -> None:
        contract_with_vat = bool(self.toggle_contract_vat.get())
        self.lbl_cost.configure(
            text="Общая стоимость договора (с НДС)"
            if contract_with_vat
            else "Общая стоимость договора (без НДС)"
        )
        mode = self.toggle_prep_mode.get()
        if mode == "percent":
            self.lbl_prep_input.configure(text="Процент предоплаты")
            self.entry_prep_val.set_unit("%")
        elif mode == "fixed_without_vat":
            self.lbl_prep_input.configure(text="Аванс (без НДС)")
            self.entry_prep_val.set_unit("₽")
        else:
            self.lbl_prep_input.configure(text="Аванс (с НДС)")
            self.entry_prep_val.set_unit("₽")

    def _on_mode_changed(self) -> None:
        self._sync_labels()
        self.recalculate()

    def _on_prep_mode_changed(self) -> None:
        self._sync_labels()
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
            self.row_prep_base,
            self.row_prep_vat,
            self.row_prep_total,
            self.row_post_base,
            self.row_post_vat,
            self.row_post_total,
            self.row_final_base,
            self.row_final_vat,
            self.row_final_total,
        ):
            row.clear_value()
        if self.card_final.subtitle_label is not None:
            self.card_final.subtitle_label.configure(text="")

    def recalculate(self) -> None:
        raw_cost = self.entry_cost.get().strip()
        raw_prep = self.entry_prep_val.get().strip()

        if not raw_cost and not raw_prep:
            self.entry_cost.set_error(False)
            self.entry_prep_val.set_error(False)
            self._set_inline_error(self.error_label, "")
            self._sync_usn_hint(self._current_vat_rate())
            self._reset_results()
            return

        errors: list[str] = []
        cost_val = None
        prep_val = None

        if not raw_cost:
            self.entry_cost.set_error(False)
            errors.append("Введите стоимость договора")
        else:
            try:
                cost_val = parse_decimal(raw_cost, default=None, allow_negative=False)
                self.entry_cost.set_error(False)
            except (ValueError, InvalidOperation):
                msg = "Некорректная или отрицательная стоимость договора"
                self.entry_cost.set_error(True, msg)
                errors.append(msg)

        if not raw_prep:
            self.entry_prep_val.set_error(False)
            errors.append("Введите размер предоплаты")
        else:
            try:
                prep_val = parse_decimal(raw_prep, default=None, allow_negative=False)
                self.entry_prep_val.set_error(False)
            except (ValueError, InvalidOperation):
                msg = "Некорректное или отрицательное значение предоплаты"
                self.entry_prep_val.set_error(True, msg)
                errors.append(msg)

        rate = self._current_vat_rate()
        self._sync_usn_hint(rate)

        if errors or cost_val is None or prep_val is None:
            self._set_inline_error(self.error_label, "; ".join(errors))
            self._reset_results()
            return

        if rate is None:
            self._set_inline_error(self.error_label, "Проверьте пользовательскую ставку НДС.")
            self._reset_results()
            return

        try:
            res = calculate_prepayment_vat(
                cost_val,
                prep_val,
                rate,
                contract_is_with_vat=bool(self.toggle_contract_vat.get()),
                prepayment_mode=self.toggle_prep_mode.get(),
            )
        except (ValueError, InvalidOperation) as exc:
            msg = str(exc)
            self.entry_prep_val.set_error(True, msg)
            self._set_inline_error(self.error_label, msg)
            self._reset_results()
            return

        self.entry_cost.set_error(False)
        self.entry_prep_val.set_error(False)
        self._set_inline_error(self.error_label, "")
        self._last_result = res

        rate_txt = format_rate_with_suffix(rate)
        vat_lbl = "НДС:" if rate.is_exempt else f"НДС ({rate_txt}):"

        self.row_prep_base.set_value(res.prep_base, role="default")
        self.row_prep_vat.set_value(res.prep_vat, is_exempt=rate.is_exempt, role="vat", label_text=vat_lbl)
        self.row_prep_total.set_value(res.prep_total, role="default")

        self.row_post_base.set_value(res.post_base, role="default")
        self.row_post_vat.set_value(res.post_vat, is_exempt=rate.is_exempt, role="vat", label_text=vat_lbl)
        self.row_post_total.set_value(res.post_total, role="default")

        self.row_final_base.set_value(res.total_base, role="default")
        self.row_final_vat.set_value(res.total_vat, is_exempt=rate.is_exempt, role="vat")
        self.row_final_total.set_value(res.total_with_vat, role="summary")

        pct_str = format_decimal_plain(res.effective_prepayment_percent)
        if self._decimal_sep() != ".":
            pct_str = pct_str.replace(".", self._decimal_sep())
        if self.card_final.subtitle_label is not None:
            self.card_final.subtitle_label.configure(text=f"Доля предоплаты: {pct_str}%")

    def _ensure_valid_result(self) -> PrepaymentResult | None:
        self.recalculate()
        if self._last_result is not None:
            return self._last_result

        if not self.entry_cost.get().strip():
            self.entry_cost.set_error(True, "Введите стоимость договора")
        if not self.entry_prep_val.get().strip():
            self.entry_prep_val.set_error(True, "Введите размер предоплаты")
        if not self.error_label.cget("text"):
            self._set_inline_error(self.error_label, "Заполните поля корректными значениями.")
        self._notify_status("Исправьте ошибки ввода", is_error=True)
        return None

    def clear(self) -> None:
        self.entry_cost.set("")
        if self.toggle_prep_mode.get() == "percent":
            self.entry_prep_val.set("30")
        else:
            self.entry_prep_val.set("")
        self.entry_cost.set_error(False)
        self.entry_prep_val.set_error(False)
        self._set_inline_error(self.error_label, "")
        self._reset_results()
        self.entry_cost.entry.focus_set()

    def copy_summary(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        self._handle_copy_text(
            format_summary_prepayment(res, decimal_sep=self._decimal_sep()),
            "Сводка по предоплате скопирована",
        )

    def export_excel(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        from ...export.excel import export_prepayment_workbook

        wb, filename = export_prepayment_workbook(res)
        self._save_workbook_via_dialog(wb, filename)

    def get_primary_result_row(self) -> ResultRow | None:
        return self.row_final_total

    def focus_primary(self) -> None:
        self.entry_cost.entry.focus_set()
        self.entry_cost.select_all()

    def get_payload(self) -> dict[str, Any]:
        rate = self._current_vat_rate()
        return {
            "contract_amount": self.entry_cost.get().strip(),
            "contract_is_with_vat": bool(self.toggle_contract_vat.get()),
            "prepayment_mode": self.toggle_prep_mode.get(),
            "prepayment_value": self.entry_prep_val.get().strip(),
            "rate_code": rate.code if rate is not None else "22",
        }

    def load_payload(self, payload: dict[str, Any]) -> None:
        if "contract_is_with_vat" in payload:
            self.toggle_contract_vat.set(bool(payload["contract_is_with_vat"]), notify=False)
        if "prepayment_mode" in payload:
            self.toggle_prep_mode.set(payload["prepayment_mode"], notify=False)
        if "contract_amount" in payload:
            self.entry_cost.set(str(payload["contract_amount"]))
        if "prepayment_value" in payload:
            self.entry_prep_val.set(str(payload["prepayment_value"]))
        self._sync_labels()
        self.recalculate()

    def get_history_entry(self) -> HistoryEntry | None:
        if self._last_result is None:
            return None
        res = self._last_result
        sep = self._decimal_sep()
        pct_str = format_decimal_plain(res.effective_prepayment_percent)
        if sep != ".":
            pct_str = pct_str.replace(".", sep)
        return HistoryEntry(
            id=self._new_entry_id(),
            timestamp=self._now_timestamp(),
            mode=self.tab_id,
            title=f"Предоплата {pct_str}% от {format_rub(res.total_with_vat, decimal_sep=sep)}",
            rate_label=format_rate_with_suffix(res.vat_rate),
            summary_text=format_summary_prepayment(res, decimal_sep=sep),
            payload=self.get_payload(),
        )

    def get_template_snapshot(self) -> TemplateItem | None:
        if self._last_result is None:
            return None
        sep = self._decimal_sep()
        pct_str = format_decimal_plain(self._last_result.effective_prepayment_percent)
        if sep != ".":
            pct_str = pct_str.replace(".", sep)
        return TemplateItem(
            id=self._new_entry_id(),
            name=f"Предоплата {pct_str}% ({format_rub(self._last_result.total_with_vat, decimal_sep=sep)})",
            mode=self.tab_id,
            created_at=self._now_timestamp(),
            payload=self.get_payload(),
        )
