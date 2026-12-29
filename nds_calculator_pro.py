# -*- coding: utf-8 -*-
"""Точка входа Калькулятора НДС PRO 2.0 и реэкспорт публичного API."""

from __future__ import annotations

from decimal import Decimal

from openpyxl import Workbook

from nds_calc import __version__
from nds_calc.core import (
    HUNDRED,
    KOPECK,
    VAT_PRESETS,
    VAT_PRESETS_BY_CODE,
    AdvanceResult,
    AppSettings,
    EstimateResult,
    HistoryEntry,
    LineItem,
    LineItemResult,
    PrepaymentResult,
    RateComparisonResult,
    RateComparisonRow,
    RateGroupSummary,
    SingleVatResult,
    TemplateItem,
    VatRate,
    calculate_add_vat,
    calculate_advance_vat,
    calculate_estimate,
    calculate_extract_vat,
    calculate_prepayment_vat,
    compare_rates,
    format_clipboard_number,
    format_rate,
    format_rate_with_suffix,
    format_rub,
    format_summary_advance,
    format_summary_comparison,
    format_summary_estimate,
    format_summary_prepayment,
    format_summary_single,
    get_preset_rate,
    make_custom_vat_rate,
    parse_decimal,
    round_kopecks,
)
from nds_calc.export import (
    WorkbookBuilder,
    export_advance_workbook,
    export_comparison_csv,
    export_comparison_workbook,
    export_estimate_csv,
    export_estimate_workbook,
    export_prepayment_workbook,
    export_single_vat_workbook,
    save_workbook,
)
from nds_calc.storage import JsonStore, resolve_data_dir
from nds_calc.ui import NDSProApp, THEMES


def build_export_workbook(
    tab_index: int,
    rate: Decimal,
    inputs: dict[str, Decimal],
) -> tuple[Workbook, str]:
    """Устаревшая (deprecated) обёртка над WorkbookBuilder для старых индексов вкладок (0..3).

    .. deprecated:: 2.0
        Используйте `WorkbookBuilder` или `export_*_workbook` из `nds_calc.export.excel`.
    """
    if tab_index == 0:
        res = calculate_add_vat(inputs.get("base_amount", Decimal("0")), rate)
        return export_single_vat_workbook(res, include_timestamp=False)
    if tab_index == 1:
        res = calculate_extract_vat(inputs.get("total_amount", Decimal("0")), rate)
        return export_single_vat_workbook(res, include_timestamp=False)
    if tab_index == 2:
        res = calculate_advance_vat(
            inputs.get("advance_total", Decimal("0")),
            inputs.get("rest_base", Decimal("0")),
            rate,
        )
        return export_advance_workbook(res, include_timestamp=False)
    if tab_index == 3:
        pct = inputs.get("percentage", Decimal("0")) * HUNDRED
        res = calculate_prepayment_vat(
            inputs.get("total_cost", Decimal("0")),
            pct,
            rate,
        )
        return export_prepayment_workbook(res, include_timestamp=False)
    raise ValueError(f"Неизвестный индекс вкладки: {tab_index}")


def main() -> None:
    """Запускает графическое приложение Калькулятор НДС PRO."""
    app = NDSProApp()
    app.mainloop()


__all__ = [
    "HUNDRED",
    "KOPECK",
    "THEMES",
    "VAT_PRESETS",
    "VAT_PRESETS_BY_CODE",
    "AdvanceResult",
    "AppSettings",
    "EstimateResult",
    "HistoryEntry",
    "JsonStore",
    "LineItem",
    "LineItemResult",
    "NDSProApp",
    "PrepaymentResult",
    "RateComparisonResult",
    "RateComparisonRow",
    "RateGroupSummary",
    "SingleVatResult",
    "TemplateItem",
    "VatRate",
    "WorkbookBuilder",
    "__version__",
    "build_export_workbook",
    "calculate_add_vat",
    "calculate_advance_vat",
    "calculate_estimate",
    "calculate_extract_vat",
    "calculate_prepayment_vat",
    "compare_rates",
    "export_advance_workbook",
    "export_comparison_csv",
    "export_comparison_workbook",
    "export_estimate_csv",
    "export_estimate_workbook",
    "export_prepayment_workbook",
    "export_single_vat_workbook",
    "format_clipboard_number",
    "format_rate",
    "format_rate_with_suffix",
    "format_rub",
    "format_summary_advance",
    "format_summary_comparison",
    "format_summary_estimate",
    "format_summary_prepayment",
    "format_summary_single",
    "get_preset_rate",
    "main",
    "make_custom_vat_rate",
    "parse_decimal",
    "resolve_data_dir",
    "round_kopecks",
    "save_workbook",
]


if __name__ == "__main__":
    main()
