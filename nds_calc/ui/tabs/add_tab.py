# -*- coding: utf-8 -*-
"""Вкладка 1: Начисление НДС сверху (сумма без НДС -> с НДС)."""

from __future__ import annotations

import tkinter as tk
from typing import Any

from .single_vat_base import _SingleVatTab


class AddTab(_SingleVatTab):
    """Вкладка начисления НДС сверху на сумму без НДС."""

    tab_id = "add"
    tab_title = "Начислить"
    operation_mode = "add"
    card_title = "Начисление НДС сверху"
    card_subtitle = "НДС = Сумма × Ставка"
    input_label_text = "Сумма без НДС"
    default_input_value = "100000"
    invalid_input_msg = "Введите корректную сумму без НДС (например: 100 000,50)"
    empty_input_msg = "Введите сумму без НДС перед выполнением операции"
    input_row_label = "Сумма без НДС:"
    output_row_label = "Итого с НДС:"
    output_exempt_label = "Итого (Без НДС):"
    hint_formula_text = (
        "Формула: НДС = ROUND(База × Ставка, 2) • Клавиши: Enter — копировать, Esc — снять фокус, "
        "Ctrl+S — Excel, Ctrl+1..7 — разделы."
    )
    history_prefix = "Начислить"
    template_prefix = "Начислить"

    def __init__(self, parent: tk.Misc, **kwargs: Any) -> None:
        super().__init__(parent, **kwargs)
        self.entry_base = self.entry_amount
        self.row_base = self.row_input
        self.row_total = self.row_output

    def _transfer_specs(self) -> list[tuple[str, Any]]:
        return [
            ("→ Выделить из итога", self._transfer_to_extract),
            ("→ В предоплату", self._transfer_to_prepayment),
            ("→ Сравнить ставки", self._transfer_to_compare),
        ]

    def _transfer_to_extract(self) -> None:
        res = self._ensure_valid_result()
        if res is not None:
            self._transfer("extract", {"amount": str(res.total)})

    def _transfer_to_prepayment(self) -> None:
        res = self._ensure_valid_result()
        if res is not None:
            self._transfer(
                "prepayment",
                {"contract_amount": str(res.base), "contract_is_with_vat": False},
            )

    def _transfer_to_compare(self) -> None:
        res = self._ensure_valid_result()
        if res is not None:
            self._transfer("compare", {"amount": str(res.base), "is_with_vat": False})
