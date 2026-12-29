# -*- coding: utf-8 -*-
"""Вкладка 2: Выделение НДС из суммы с НДС."""

from __future__ import annotations

import tkinter as tk
from typing import Any

from .single_vat_base import _SingleVatTab


class ExtractTab(_SingleVatTab):
    """Вкладка выделения НДС из суммы с НДС."""

    tab_id = "extract"
    tab_title = "Выделить"
    operation_mode = "extract"
    card_title = "Выделение НДС из суммы"
    card_subtitle = "НДС = Сумма × Ставка / (1 + Ставка)"
    input_label_text = "Сумма с НДС"
    default_input_value = "122000"
    invalid_input_msg = "Введите корректную сумму с НДС (например: 122 000,00)"
    empty_input_msg = "Введите сумму с НДС перед выполнением операции"
    input_row_label = "Сумма с НДС:"
    output_row_label = "Сумма без НДС:"
    output_exempt_label = "Сумма (Без НДС):"
    hint_formula_text = (
        "Формула: НДС = ROUND(Итого × Ставка / (1 + Ставка), 2) • Клавиши: Enter — копировать, "
        "Esc — снять фокус, Ctrl+S — Excel, Ctrl+1..7 — разделы."
    )
    history_prefix = "Выделить"
    template_prefix = "Выделить"

    def __init__(self, parent: tk.Misc, **kwargs: Any) -> None:
        super().__init__(parent, **kwargs)
        self.entry_total = self.entry_amount
        self.row_total = self.row_input
        self.row_base = self.row_output

    def _transfer_specs(self) -> list[tuple[str, Any]]:
        return [
            ("→ Начислить от базы", self._transfer_to_add),
            ("→ В предоплату (с НДС)", self._transfer_to_prepayment),
            ("→ Сравнить ставки", self._transfer_to_compare),
        ]

    def _transfer_to_add(self) -> None:
        res = self._ensure_valid_result()
        if res is not None:
            self._transfer("add", {"amount": str(res.base)})

    def _transfer_to_prepayment(self) -> None:
        res = self._ensure_valid_result()
        if res is not None:
            self._transfer(
                "prepayment",
                {"contract_amount": str(res.total), "contract_is_with_vat": True},
            )

    def _transfer_to_compare(self) -> None:
        res = self._ensure_valid_result()
        if res is not None:
            self._transfer("compare", {"amount": str(res.total), "is_with_vat": True})
