"""Экспорт расчётов НДС в Excel (.xlsx) с бухгалтерскими формулами."""

from __future__ import annotations

from datetime import datetime
from decimal import Decimal
import os
from pathlib import Path
import re
import tempfile
import time
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from ..core.formatters import (
    format_rate,
    format_rate_legal,
    format_rate_with_suffix,
    format_rub,
)
from ..core.math import format_calculated_rate
from ..core.models import (
    AdvanceResult,
    EstimateResult,
    PrepaymentResult,
    RateComparisonResult,
    SingleVatResult,
    VatRate,
)

MONEY_FORMAT = '#,##0.00 "₽"'
PERCENT_FORMAT = "0.00%"
_INVALID_FILENAME_RE = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def sanitize_filename(name: str) -> str:
    """Заменяет запрещённые в Windows символы имени файла на '_'."""
    cleaned = _INVALID_FILENAME_RE.sub("_", name).strip(" .")
    return cleaned or "export"


class WorkbookBuilder:
    """Построитель книг Excel с формулами округления и автошириной колонок."""

    def __init__(self, *, include_timestamp: bool = True):
        self.include_timestamp = include_timestamp
        self._header_font = Font(bold=True)
        self._bold_font = Font(bold=True)
        self._section_font = Font(bold=True, color="FF1E3A8A")
        self._section_fill = PatternFill(
            start_color="FFEFF6FF", end_color="FFEFF6FF", fill_type="solid"
        )
        self._table_header_fill = PatternFill(
            start_color="FFF1F5F9", end_color="FFF1F5F9", fill_type="solid"
        )
        self._col_widths: dict[int, int] = {}

    def _make_filename(self, prefix: str, suffix: str = "") -> str:
        stamp = f"_{datetime.now():%Y%m%d_%H%M}" if self.include_timestamp else ""
        tail = f"_{suffix}" if suffix else ""
        return sanitize_filename(f"{prefix}{tail}{stamp}.xlsx")

    def _track_width(self, col_idx: int, display_text: str) -> None:
        length = len(display_text)
        if length > self._col_widths.get(col_idx, 0):
            self._col_widths[col_idx] = length

    def _set_cell(
        self,
        ws,
        row: int,
        col: int,
        value: Any,
        *,
        number_format: str | None = None,
        font: Font | None = None,
        fill: PatternFill | None = None,
        alignment: Alignment | None = None,
        display_hint: str | None = None,
        force_text: bool = False,
    ):
        if force_text:
            text_val = "" if value is None else str(value)
            cell = ws.cell(row=row, column=col, value=text_val)
            cell.data_type = "s"
        else:
            cell = ws.cell(row=row, column=col, value=value)
        if number_format is not None:
            cell.number_format = number_format
        if font is not None:
            cell.font = font
        if fill is not None:
            cell.fill = fill
        if alignment is not None:
            cell.alignment = alignment

        if display_hint is not None:
            self._track_width(col, display_hint)
        elif value is not None:
            if number_format == MONEY_FORMAT and isinstance(value, (Decimal, int, float)):
                self._track_width(col, format_rub(value))
            elif number_format == PERCENT_FORMAT and isinstance(value, (Decimal, int, float)):
                self._track_width(col, f"{Decimal(str(value)) * 100:.2f}%")
            else:
                self._track_width(col, str(value))
        return cell

    def _apply_auto_widths(self, ws, *, min_width: int = 12, padding: int = 3) -> None:
        for col_idx, width in self._col_widths.items():
            letter = get_column_letter(col_idx)
            ws.column_dimensions[letter].width = min(255, max(min_width, width + padding))

    def _init_kv_sheet(self, title: str, vat_rate: VatRate) -> tuple[Workbook, Any]:
        self._col_widths.clear()
        wb = Workbook()
        ws = wb.active
        ws.title = title
        self._set_cell(ws, 1, 1, "Параметр", font=self._header_font)
        self._set_cell(ws, 1, 2, "Значение", font=self._header_font)
        self._set_cell(ws, 1, 3, "Ставка НДС:", font=self._header_font)
        if vat_rate.is_exempt:
            self._set_cell(ws, 1, 4, "Без НДС", font=self._header_font)
        else:
            self._set_cell(
                ws,
                1,
                4,
                vat_rate.rate,
                number_format=PERCENT_FORMAT,
                font=self._header_font,
            )
        return wb, ws

    def _append_section(self, ws, title: str) -> int:
        row_idx = ws.max_row + 1
        self._set_cell(
            ws,
            row_idx,
            1,
            title,
            font=self._section_font,
            fill=self._section_fill,
            alignment=Alignment(horizontal="left"),
        )
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=2)
        return row_idx

    def _append_money_row(
        self,
        ws,
        label: str,
        value: Any,
        *,
        expected_value: Decimal | None = None,
        is_bold: bool = False,
    ) -> int:
        row_idx = ws.max_row + 1
        font = self._bold_font if is_bold else None
        self._set_cell(ws, row_idx, 1, label, font=font)
        hint = format_rub(expected_value) if expected_value is not None else None
        self._set_cell(
            ws,
            row_idx,
            2,
            value,
            number_format=MONEY_FORMAT,
            font=font,
            display_hint=hint,
        )
        return row_idx

    @staticmethod
    def _vat_add_formula(cell_ref: str, vat_rate: VatRate, rate_ref: str = "$D$1") -> Any:
        if vat_rate.is_exempt:
            return Decimal("0.00")
        return f"=ROUND({cell_ref}*{rate_ref}, 2)"

    @staticmethod
    def _vat_extract_formula(cell_ref: str, vat_rate: VatRate, rate_ref: str = "$D$1") -> Any:
        if vat_rate.is_exempt:
            return Decimal("0.00")
        return f"=ROUND({cell_ref}*({rate_ref}/(1+{rate_ref})), 2)"

    def build_single(self, result: SingleVatResult) -> tuple[Workbook, str]:
        """Создаёт книгу Excel для простого начисления или выделения НДС."""
        rate_str = format_rate(result.vat_rate)
        rate_suffix = format_rate_with_suffix(result.vat_rate)
        wb, ws = self._init_kv_sheet("Расчёт НДС", result.vat_rate)

        if result.mode == "add":
            filename = self._make_filename("Расчет_начисление_НДС", rate_str if result.vat_rate.is_exempt else f"{rate_str}%")
            base_row = self._append_money_row(ws, "Сумма без НДС", result.base)
            vat_label = "Без налога (НДС)" if result.vat_rate.is_exempt else f"НДС ({rate_suffix})"
            vat_row = self._append_money_row(
                ws,
                vat_label,
                self._vat_add_formula(f"B{base_row}", result.vat_rate),
                expected_value=result.vat,
            )
            self._append_money_row(
                ws,
                "Итого (Без НДС)" if result.vat_rate.is_exempt else "Итого с НДС",
                f"=B{base_row}+B{vat_row}",
                expected_value=result.total,
                is_bold=True,
            )
        else:
            filename = self._make_filename("Расчет_выделение_НДС", rate_str if result.vat_rate.is_exempt else f"{rate_str}%")
            total_row = self._append_money_row(
                ws,
                "Сумма (Без НДС)" if result.vat_rate.is_exempt else "Сумма с НДС",
                result.total,
            )
            if result.vat_rate.is_exempt:
                vat_label = "Без налога (НДС)"
            elif result.vat_rate.percent > 0:
                vat_label = f"в т.ч. НДС ({rate_suffix}, расч. {format_calculated_rate(result.vat_rate)})"
            else:
                vat_label = f"в т.ч. НДС ({rate_suffix})"
            vat_row = self._append_money_row(
                ws,
                vat_label,
                self._vat_extract_formula(f"B{total_row}", result.vat_rate),
                expected_value=result.vat,
            )
            self._append_money_row(
                ws,
                "Сумма (Без НДС)" if result.vat_rate.is_exempt else "Сумма без НДС",
                f"=B{total_row}-B{vat_row}",
                expected_value=result.base,
                is_bold=True,
            )

        self._apply_auto_widths(ws)
        return wb, filename

    def build_advance(self, result: AdvanceResult) -> tuple[Workbook, str]:
        """Создаёт книгу Excel для расчёта аванса, отгрузки и зачёта НДС."""
        rate_str = format_rate(result.vat_rate)
        rate_suffix = format_rate_with_suffix(result.vat_rate)
        calc_note = (
            f", расч. {format_calculated_rate(result.vat_rate)}"
            if not result.vat_rate.is_exempt and result.vat_rate.percent > 0
            else ""
        )
        wb, ws = self._init_kv_sheet("Авансы и отгрузка", result.vat_rate)
        filename = self._make_filename(
            "Расчет_аванс_и_отгрузка",
            rate_str if result.vat_rate.is_exempt else f"{rate_str}%",
        )

        def _vat_label(prefix: str, *, is_extract: bool) -> str:
            if result.vat_rate.is_exempt:
                return f"{prefix}: Без налога (НДС)"
            if is_extract and calc_note:
                return f"{prefix} ({rate_suffix}{calc_note})"
            return f"{prefix} ({rate_suffix})"

        self._append_section(ws, "Расчёт по авансу")
        if result.adv_is_with_vat:
            adv_total_row = self._append_money_row(ws, "Аванс с НДС", result.adv_total)
            adv_vat_row = self._append_money_row(
                ws,
                _vat_label("НДС с аванса", is_extract=True),
                self._vat_extract_formula(f"B{adv_total_row}", result.vat_rate),
                expected_value=result.adv_vat,
            )
            adv_base_row = self._append_money_row(
                ws,
                "База аванса (без НДС)",
                f"=B{adv_total_row}-B{adv_vat_row}",
                expected_value=result.adv_base,
            )
        else:
            adv_base_row = self._append_money_row(ws, "Аванс без НДС", result.adv_base)
            adv_vat_row = self._append_money_row(
                ws,
                _vat_label("НДС с аванса", is_extract=False),
                self._vat_add_formula(f"B{adv_base_row}", result.vat_rate),
                expected_value=result.adv_vat,
            )
            adv_total_row = self._append_money_row(
                ws,
                "Аванс с НДС",
                f"=B{adv_base_row}+B{adv_vat_row}",
                expected_value=result.adv_total,
            )

        ws.append([])
        if result.second_mode == "rest":
            self._append_section(ws, "Расчёт по остатку отгрузки")
            if result.second_is_with_vat:
                rest_total_row = self._append_money_row(ws, "Отгрузка с НДС", result.rest_total)
                rest_vat_row = self._append_money_row(
                    ws,
                    _vat_label("НДС с отгрузки", is_extract=True),
                    self._vat_extract_formula(f"B{rest_total_row}", result.vat_rate),
                    expected_value=result.rest_vat,
                )
                rest_base_row = self._append_money_row(
                    ws,
                    "Отгрузка без НДС",
                    f"=B{rest_total_row}-B{rest_vat_row}",
                    expected_value=result.rest_base,
                )
            else:
                rest_base_row = self._append_money_row(ws, "Отгрузка без НДС", result.rest_base)
                rest_vat_row = self._append_money_row(
                    ws,
                    _vat_label("НДС с отгрузки", is_extract=False),
                    self._vat_add_formula(f"B{rest_base_row}", result.vat_rate),
                    expected_value=result.rest_vat,
                )
                rest_total_row = self._append_money_row(
                    ws,
                    "Отгрузка с НДС",
                    f"=B{rest_base_row}+B{rest_vat_row}",
                    expected_value=result.rest_total,
                )

            ws.append([])
            self._append_section(ws, "Итоги по сделке и зачёт НДС")
            self._append_money_row(
                ws,
                "Общая база по договору",
                f"=B{adv_base_row}+B{rest_base_row}",
                expected_value=result.contract_base,
            )
            contract_vat_row = self._append_money_row(
                ws,
                "Общий НДС по договору",
                f"=B{adv_vat_row}+B{rest_vat_row}",
                expected_value=result.contract_vat,
            )
            self._append_money_row(
                ws,
                "Общая сумма договора с НДС",
                f"=B{adv_total_row}+B{rest_total_row}",
                expected_value=result.contract_total,
            )
            deduction_row = self._append_money_row(
                ws,
                "Вычет авансового НДС при отгрузке",
                f"=B{adv_vat_row}",
                expected_value=result.adv_vat_deduction,
            )
            self._append_money_row(
                ws,
                "НДС к доплате при отгрузке",
                f"=B{contract_vat_row}-B{deduction_row}",
                expected_value=result.net_vat_payable,
            )
            self._append_money_row(
                ws,
                "Незачтённый авансовый НДС",
                f"=B{adv_vat_row}-B{deduction_row}",
                expected_value=result.uncredited_adv_vat,
            )
            self._append_money_row(
                ws,
                "Всего НДС по сделке",
                f"=B{contract_vat_row}",
                expected_value=result.total_vat,
                is_bold=True,
            )
        else:
            self._append_section(ws, "Расчёт по общей сумме договора")
            if result.second_is_with_vat:
                contract_total_row = self._append_money_row(
                    ws, "Сумма договора с НДС", result.contract_total
                )
                contract_vat_row = self._append_money_row(
                    ws,
                    _vat_label("НДС по договору", is_extract=True),
                    self._vat_extract_formula(f"B{contract_total_row}", result.vat_rate),
                    expected_value=result.contract_vat,
                )
                contract_base_row = self._append_money_row(
                    ws,
                    "База по договору (без НДС)",
                    f"=B{contract_total_row}-B{contract_vat_row}",
                    expected_value=result.contract_base,
                )
            else:
                contract_base_row = self._append_money_row(
                    ws, "Сумма договора без НДС", result.contract_base
                )
                contract_vat_row = self._append_money_row(
                    ws,
                    _vat_label("НДС по договору", is_extract=False),
                    self._vat_add_formula(f"B{contract_base_row}", result.vat_rate),
                    expected_value=result.contract_vat,
                )
                contract_total_row = self._append_money_row(
                    ws,
                    "Сумма договора с НДС",
                    f"=B{contract_base_row}+B{contract_vat_row}",
                    expected_value=result.contract_total,
                )

            ws.append([])
            self._append_section(ws, "Остаток и зачёт авансового НДС")
            self._append_money_row(
                ws,
                "Остаток базы к отгрузке",
                f"=B{contract_base_row}-B{adv_base_row}",
                expected_value=result.rest_base,
            )
            self._append_money_row(
                ws,
                "НДС на остаток",
                f"=B{contract_vat_row}-B{adv_vat_row}",
                expected_value=result.rest_vat,
            )
            self._append_money_row(
                ws,
                "Остаток к оплате с НДС (переплата / к возврату)"
                if result.is_overpaid
                else "Остаток к оплате с НДС",
                f"=B{contract_total_row}-B{adv_total_row}",
                expected_value=result.rest_total,
            )
            deduction_row = self._append_money_row(
                ws,
                "Вычет авансового НДС при отгрузке",
                f"=IF(AND(B{adv_vat_row}>=0,B{contract_vat_row}>=0),MIN(B{adv_vat_row},B{contract_vat_row}),0)",
                expected_value=result.adv_vat_deduction,
            )
            self._append_money_row(
                ws,
                "НДС к доплате при отгрузке",
                f"=B{contract_vat_row}-B{deduction_row}",
                expected_value=result.net_vat_payable,
            )
            self._append_money_row(
                ws,
                "Незачтённый авансовый НДС",
                f"=B{adv_vat_row}-B{deduction_row}",
                expected_value=result.uncredited_adv_vat,
            )
            self._append_money_row(
                ws,
                "Всего НДС по сделке",
                f"=MAX(B{contract_vat_row},B{adv_vat_row})",
                expected_value=result.total_vat,
                is_bold=True,
            )
            if result.is_overpaid:
                status_row = ws.max_row + 1
                self._set_cell(ws, status_row, 1, "Статус расчётов", font=self._bold_font)
                self._set_cell(
                    ws,
                    status_row,
                    2,
                    "Переплата аванса / к возврату покупателю",
                    font=self._bold_font,
                )

        self._apply_auto_widths(ws)
        return wb, filename

    def build_prepayment(self, result: PrepaymentResult) -> tuple[Workbook, str]:
        """Создаёт книгу Excel для разбиения договора на предоплату и постоплату."""
        rate_str = format_rate(result.vat_rate)
        rate_suffix = format_rate_with_suffix(result.vat_rate)
        wb, ws = self._init_kv_sheet("Предоплата и постоплата", result.vat_rate)
        filename = self._make_filename(
            "Расчет_предоплата",
            rate_str if result.vat_rate.is_exempt else f"{rate_str}%",
        )

        def _prep_vat_label(prefix: str) -> str:
            if result.vat_rate.is_exempt:
                return f"{prefix}: Без налога (НДС)"
            return f"{prefix} ({rate_suffix})"

        if result.contract_is_with_vat:
            c_total_row = self._append_money_row(
                ws, "Общая стоимость договора (с НДС)", result.total_with_vat
            )
            c_vat_row = self._append_money_row(
                ws,
                _prep_vat_label("НДС по договору"),
                self._vat_extract_formula(f"B{c_total_row}", result.vat_rate),
                expected_value=result.total_vat,
            )
            c_base_row = self._append_money_row(
                ws,
                "Общая стоимость договора (без НДС)",
                f"=B{c_total_row}-B{c_vat_row}",
                expected_value=result.total_base,
            )
            anchor_row = c_total_row
        else:
            c_base_row = self._append_money_row(
                ws, "Общая стоимость договора (без НДС)", result.total_base
            )
            c_vat_row = None
            c_total_row = None
            anchor_row = c_base_row

        if result.prepayment_mode == "percent":
            self._set_cell(ws, anchor_row, 3, "Процент предоплаты:", font=self._header_font)
            self._set_cell(
                ws,
                anchor_row,
                4,
                result.prepayment_input_value / Decimal("100"),
                number_format=PERCENT_FORMAT,
            )

        ws.append([])
        self._append_section(ws, "Предоплата")
        if result.prepayment_mode == "percent":
            if result.contract_is_with_vat:
                prep_total_row = self._append_money_row(
                    ws,
                    "Предоплата (с НДС)",
                    f"=ROUND(B{c_total_row}*D{anchor_row}, 2)",
                    expected_value=result.prep_total,
                    is_bold=True,
                )
                prep_vat_row = self._append_money_row(
                    ws,
                    _prep_vat_label("НДС с предоплаты"),
                    self._vat_extract_formula(f"B{prep_total_row}", result.vat_rate),
                    expected_value=result.prep_vat,
                )
                prep_base_row = self._append_money_row(
                    ws,
                    "Предоплата (без НДС)",
                    f"=B{prep_total_row}-B{prep_vat_row}",
                    expected_value=result.prep_base,
                )
            else:
                prep_base_row = self._append_money_row(
                    ws,
                    "Предоплата (без НДС)",
                    f"=ROUND(B{c_base_row}*D{anchor_row}, 2)",
                    expected_value=result.prep_base,
                )
                prep_vat_row = self._append_money_row(
                    ws,
                    _prep_vat_label("НДС с предоплаты"),
                    self._vat_add_formula(f"B{prep_base_row}", result.vat_rate),
                    expected_value=result.prep_vat,
                )
                prep_total_row = self._append_money_row(
                    ws,
                    "Итого предоплата (с НДС)",
                    f"=B{prep_base_row}+B{prep_vat_row}",
                    expected_value=result.prep_total,
                    is_bold=True,
                )
        elif result.prepayment_mode == "fixed_without_vat":
            prep_base_row = self._append_money_row(
                ws, "Предоплата (без НДС)", result.prep_base
            )
            prep_vat_row = self._append_money_row(
                ws,
                _prep_vat_label("НДС с предоплаты"),
                self._vat_add_formula(f"B{prep_base_row}", result.vat_rate),
                expected_value=result.prep_vat,
            )
            prep_total_row = self._append_money_row(
                ws,
                "Итого предоплата (с НДС)",
                f"=B{prep_base_row}+B{prep_vat_row}",
                expected_value=result.prep_total,
                is_bold=True,
            )
        else:
            prep_total_row = self._append_money_row(
                ws,
                "Итого предоплата (с НДС)",
                result.prep_total,
                is_bold=True,
            )
            prep_vat_row = self._append_money_row(
                ws,
                _prep_vat_label("НДС с предоплаты"),
                self._vat_extract_formula(f"B{prep_total_row}", result.vat_rate),
                expected_value=result.prep_vat,
            )
            prep_base_row = self._append_money_row(
                ws,
                "Предоплата (без НДС)",
                f"=B{prep_total_row}-B{prep_vat_row}",
                expected_value=result.prep_base,
            )

        ws.append([])
        self._append_section(ws, "Постоплата")
        if result.contract_is_with_vat and c_vat_row is not None and c_total_row is not None:
            post_base_row = self._append_money_row(
                ws,
                "Постоплата (без НДС)",
                f"=B{c_base_row}-B{prep_base_row}",
                expected_value=result.post_base,
            )
            post_vat_row = self._append_money_row(
                ws,
                _prep_vat_label("НДС с постоплаты"),
                f"=B{c_vat_row}-B{prep_vat_row}",
                expected_value=result.post_vat,
            )
            post_total_row = self._append_money_row(
                ws,
                "Итого постоплата (с НДС)",
                f"=B{c_total_row}-B{prep_total_row}",
                expected_value=result.post_total,
                is_bold=True,
            )
        else:
            post_base_row = self._append_money_row(
                ws,
                "Постоплата (без НДС)",
                f"=B{c_base_row}-B{prep_base_row}",
                expected_value=result.post_base,
            )
            post_vat_row = self._append_money_row(
                ws,
                _prep_vat_label("НДС с постоплаты"),
                self._vat_add_formula(f"B{post_base_row}", result.vat_rate),
                expected_value=result.post_vat,
            )
            post_total_row = self._append_money_row(
                ws,
                "Итого постоплата (с НДС)",
                f"=B{post_base_row}+B{post_vat_row}",
                expected_value=result.post_total,
                is_bold=True,
            )

        ws.append([])
        self._append_section(ws, "Итоги по проекту")
        final_base_row = self._append_money_row(
            ws,
            "Общая стоимость (без НДС)",
            f"=B{prep_base_row}+B{post_base_row}",
            expected_value=result.total_base,
        )
        final_vat_row = self._append_money_row(
            ws,
            "Общий НДС по проекту",
            f"=B{prep_vat_row}+B{post_vat_row}",
            expected_value=result.total_vat,
        )
        self._append_money_row(
            ws,
            "Общая стоимость (с НДС)",
            f"=B{final_base_row}+B{final_vat_row}",
            expected_value=result.total_with_vat,
            is_bold=True,
        )

        self._apply_auto_widths(ws)
        return wb, filename

    def build_estimate(self, result: EstimateResult) -> tuple[Workbook, str]:
        """Создаёт многострочную таблицу сметы/счёта с формулами и сводкой по ставкам."""
        self._col_widths.clear()
        wb = Workbook()
        ws = wb.active
        ws.title = "Смета и НДС"
        filename = self._make_filename("Смета_НДС")

        headers = [
            "№",
            "Наименование",
            "Кол-во",
            "Ед.",
            "Цена",
            "Режим цены",
            "Ставка НДС",
            "Сумма без НДС",
            "НДС",
            "Итого с НДС",
        ]
        for col_idx, title in enumerate(headers, 1):
            self._set_cell(
                ws,
                1,
                col_idx,
                title,
                font=self._header_font,
                fill=self._table_header_fill,
                alignment=Alignment(horizontal="center" if col_idx in (1, 3, 4, 6, 7) else "left"),
            )

        price_fmt = '#,##0.0000 "₽"' if result.price_precision == 4 else MONEY_FORMAT
        first_data_row = 2
        for idx, line in enumerate(result.items, 1):
            row_idx = first_data_row + idx - 1
            self._set_cell(ws, row_idx, 1, idx, alignment=Alignment(horizontal="center"))
            self._set_cell(ws, row_idx, 2, line.item.name, force_text=True)
            self._set_cell(ws, row_idx, 3, line.item.qty)
            self._set_cell(
                ws,
                row_idx,
                4,
                line.item.unit,
                alignment=Alignment(horizontal="center"),
                force_text=True,
            )
            self._set_cell(
                ws,
                row_idx,
                5,
                line.effective_price,
                number_format=price_fmt,
                display_hint=f"{line.effective_price:,.{result.price_precision}f} ₽",
            )
            self._set_cell(
                ws,
                row_idx,
                6,
                "С НДС" if line.item.price_is_with_vat else "Без НДС",
                alignment=Alignment(horizontal="center"),
            )
            if line.item.vat_rate.is_exempt:
                self._set_cell(
                    ws,
                    row_idx,
                    7,
                    "Без НДС",
                    alignment=Alignment(horizontal="center"),
                    force_text=True,
                )
            else:
                self._set_cell(
                    ws,
                    row_idx,
                    7,
                    line.item.vat_rate.rate,
                    number_format=PERCENT_FORMAT,
                    alignment=Alignment(horizontal="right"),
                )

            if line.item.price_is_with_vat:
                total_val = f"=ROUND(C{row_idx}*E{row_idx}, 2)"
                vat_val = (
                    Decimal("0.00")
                    if line.item.vat_rate.is_exempt
                    else f"=IF(ISNUMBER(G{row_idx}), ROUND(J{row_idx}*(G{row_idx}/(1+G{row_idx})), 2), 0)"
                )
                base_val = f"=J{row_idx}-I{row_idx}"
            else:
                base_val = f"=ROUND(C{row_idx}*E{row_idx}, 2)"
                vat_val = (
                    Decimal("0.00")
                    if line.item.vat_rate.is_exempt
                    else f"=IF(ISNUMBER(G{row_idx}), ROUND(H{row_idx}*G{row_idx}, 2), 0)"
                )
                total_val = f"=H{row_idx}+I{row_idx}"

            self._set_cell(
                ws, row_idx, 8, base_val, number_format=MONEY_FORMAT, display_hint=format_rub(line.base)
            )
            self._set_cell(
                ws, row_idx, 9, vat_val, number_format=MONEY_FORMAT, display_hint=format_rub(line.vat)
            )
            self._set_cell(
                ws, row_idx, 10, total_val, number_format=MONEY_FORMAT, display_hint=format_rub(line.total)
            )

        last_data_row = first_data_row + len(result.items) - 1
        total_row = last_data_row + 1 if result.items else 2

        self._set_cell(ws, total_row, 2, "Итого по строкам", font=self._bold_font)
        if result.items:
            self._set_cell(
                ws,
                total_row,
                8,
                f"=SUM(H{first_data_row}:H{last_data_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(sum((r.base for r in result.items), Decimal("0.00"))),
            )
            self._set_cell(
                ws,
                total_row,
                9,
                f"=SUM(I{first_data_row}:I{last_data_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(result.per_line_total_vat),
            )
            self._set_cell(
                ws,
                total_row,
                10,
                f"=SUM(J{first_data_row}:J{last_data_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(sum((r.total for r in result.items), Decimal("0.00"))),
            )
        else:
            for col in (8, 9, 10):
                self._set_cell(ws, total_row, col, Decimal("0.00"), number_format=MONEY_FORMAT, font=self._bold_font)

        mode_label = "По группам ставок" if result.rounding_mode == "per_rate_group" else "По строкам"
        if result.groups:
            summary_start = total_row + 2
            self._set_cell(
                ws,
                summary_start,
                2,
                f"Сводка по группам ставок (режим: {mode_label})",
                font=self._section_font,
                fill=self._section_fill,
            )
            ws.merge_cells(start_row=summary_start, start_column=2, end_row=summary_start, end_column=8)

            grp_header_row = summary_start + 1
            grp_headers = [
                (2, "Ставка"),
                (3, "Позиций"),
                (4, "База (строки)"),
                (5, "НДС (строки)"),
                (6, "НДС (группа)"),
                (7, "Итого (группа)"),
                (8, "Разница НДС"),
            ]
            for col_idx, title in grp_headers:
                self._set_cell(ws, grp_header_row, col_idx, title, font=self._header_font, fill=self._table_header_fill)

            grp_first_row = grp_header_row + 1
            for offset, grp in enumerate(result.groups):
                r_idx = grp_first_row + offset
                if grp.vat_rate.is_exempt:
                    self._set_cell(ws, r_idx, 2, "Без НДС", force_text=True)
                else:
                    self._set_cell(ws, r_idx, 2, grp.vat_rate.rate, number_format=PERCENT_FORMAT)

                rate_range = f"$G${first_data_row}:$G${last_data_row}"
                base_range = f"$H${first_data_row}:$H${last_data_row}"
                vat_range = f"$I${first_data_row}:$I${last_data_row}"
                total_range = f"$J${first_data_row}:$J${last_data_row}"

                self._set_cell(
                    ws,
                    r_idx,
                    3,
                    f"=COUNTIF({rate_range}, B{r_idx})",
                    display_hint=str(grp.lines_count),
                )
                self._set_cell(
                    ws,
                    r_idx,
                    4,
                    f"=SUMIFS({base_range}, {rate_range}, B{r_idx})",
                    number_format=MONEY_FORMAT,
                    display_hint=format_rub(grp.lines_base_sum),
                )
                self._set_cell(
                    ws,
                    r_idx,
                    5,
                    f"=SUMIFS({vat_range}, {rate_range}, B{r_idx})",
                    number_format=MONEY_FORMAT,
                    display_hint=format_rub(grp.lines_vat_sum),
                )

                group_lines = [
                    r
                    for r in result.items
                    if (r.item.vat_rate.is_exempt, r.item.vat_rate.rate)
                    == (grp.vat_rate.is_exempt, grp.vat_rate.rate)
                ]
                all_with_vat = bool(group_lines) and all(r.item.price_is_with_vat for r in group_lines)

                if grp.vat_rate.is_exempt:
                    grp_vat_formula: Any = Decimal("0.00")
                    grp_total_formula = f"=SUMIFS({total_range}, {rate_range}, B{r_idx})"
                elif all_with_vat:
                    grp_vat_formula = (
                        f"=ROUND(SUMIFS({total_range}, {rate_range}, B{r_idx})*(B{r_idx}/(1+B{r_idx})), 2)"
                    )
                    grp_total_formula = f"=SUMIFS({total_range}, {rate_range}, B{r_idx})"
                else:
                    grp_vat_formula = f"=ROUND(D{r_idx}*B{r_idx}, 2)"
                    grp_total_formula = f"=D{r_idx}+F{r_idx}"

                self._set_cell(
                    ws,
                    r_idx,
                    6,
                    grp_vat_formula,
                    number_format=MONEY_FORMAT,
                    display_hint=format_rub(grp.group_vat),
                )
                self._set_cell(
                    ws,
                    r_idx,
                    7,
                    grp_total_formula,
                    number_format=MONEY_FORMAT,
                    display_hint=format_rub(grp.group_total),
                )
                self._set_cell(
                    ws,
                    r_idx,
                    8,
                    f"=F{r_idx}-E{r_idx}",
                    number_format=MONEY_FORMAT,
                    display_hint=format_rub(grp.rounding_diff_vat),
                )

            grp_last_row = grp_first_row + len(result.groups) - 1
            grp_total_row = grp_last_row + 1
            self._set_cell(ws, grp_total_row, 2, "Итого по группам ставок", font=self._bold_font)
            self._set_cell(
                ws,
                grp_total_row,
                3,
                f"=SUM(C{grp_first_row}:C{grp_last_row})",
                font=self._bold_font,
                display_hint=str(len(result.items)),
            )
            self._set_cell(
                ws,
                grp_total_row,
                4,
                f"=SUM(D{grp_first_row}:D{grp_last_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(sum((g.group_base for g in result.groups), Decimal("0.00"))),
            )
            self._set_cell(
                ws,
                grp_total_row,
                5,
                f"=SUM(E{grp_first_row}:E{grp_last_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(result.per_line_total_vat),
            )
            self._set_cell(
                ws,
                grp_total_row,
                6,
                f"=SUM(F{grp_first_row}:F{grp_last_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(result.per_rate_group_total_vat),
            )
            self._set_cell(
                ws,
                grp_total_row,
                7,
                f"=SUM(G{grp_first_row}:G{grp_last_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(sum((g.group_total for g in result.groups), Decimal("0.00"))),
            )
            self._set_cell(
                ws,
                grp_total_row,
                8,
                f"=SUM(H{grp_first_row}:H{grp_last_row})",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(result.rounding_diff_vat),
            )

            adj_row = grp_total_row + 1
            self._set_cell(
                ws,
                adj_row,
                2,
                "Копеечная корректировка (группы − строки)",
                font=self._bold_font,
            )
            self._set_cell(
                ws,
                adj_row,
                6,
                f"=F{grp_total_row}-I{total_row}",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(result.rounding_diff_vat),
            )

            applied_row = adj_row + 1
            self._set_cell(
                ws,
                applied_row,
                2,
                f"Итого к оплате ({mode_label})",
                font=self._bold_font,
            )
            self._set_cell(
                ws,
                applied_row,
                7,
                f"=G{grp_total_row}" if result.rounding_mode == "per_rate_group" else f"=J{total_row}",
                number_format=MONEY_FORMAT,
                font=self._bold_font,
                display_hint=format_rub(result.total_with_vat),
            )

        self._apply_auto_widths(ws)
        return wb, filename

    def build_comparison(self, result: RateComparisonResult) -> tuple[Workbook, str]:
        """Создаёт таблицу сравнения ставок НДС с формулами."""
        self._col_widths.clear()
        wb = Workbook()
        ws = wb.active
        ws.title = "Сравнение ставок"
        filename = self._make_filename("Сравнение_ставок_НДС")

        self._set_cell(ws, 1, 1, "Входная сумма:", font=self._header_font)
        self._set_cell(ws, 1, 2, result.input_amount, number_format=MONEY_FORMAT, font=self._header_font)
        self._set_cell(ws, 1, 3, "С НДС" if result.is_with_vat else "Без НДС", font=self._header_font)
        self._set_cell(ws, 1, 4, f"База: {format_rate_legal(result.baseline_rate)}", font=self._header_font)

        headers = [
            "Ставка",
            "Доля ставки",
            "Сумма без НДС",
            "НДС",
            "Итого с НДС",
            "Δ НДС (₽)",
            "Δ Итого (₽)",
            "Δ Итого (%)",
        ]
        header_row = 3
        for col_idx, title in enumerate(headers, 1):
            self._set_cell(ws, header_row, col_idx, title, font=self._header_font, fill=self._table_header_fill)

        first_row = 4
        baseline_row_idx: int | None = None
        for idx, row_data in enumerate(result.rows):
            if row_data.is_baseline:
                baseline_row_idx = first_row + idx
                break
        if baseline_row_idx is None:
            raise ValueError("Базовая ставка отсутствует среди строк сравнения")

        for idx, row_data in enumerate(result.rows):
            r_idx = first_row + idx
            row_font = self._bold_font if row_data.is_baseline else None
            base_label = "Без налога (НДС)" if row_data.vat_rate.is_exempt else row_data.vat_rate.label
            label = f"{base_label} (база)" if row_data.is_baseline else base_label
            self._set_cell(ws, r_idx, 1, label, font=row_font, force_text=True)
            if row_data.vat_rate.is_exempt:
                self._set_cell(ws, r_idx, 2, "Без НДС", font=row_font, force_text=True)
            else:
                self._set_cell(ws, r_idx, 2, row_data.vat_rate.rate, number_format=PERCENT_FORMAT, font=row_font)

            if result.is_with_vat:
                total_formula = "=$B$1"
                vat_formula = (
                    Decimal("0.00")
                    if row_data.vat_rate.is_exempt
                    else f"=IF(ISNUMBER(B{r_idx}), ROUND(E{r_idx}*(B{r_idx}/(1+B{r_idx})), 2), 0)"
                )
                base_formula = f"=E{r_idx}-D{r_idx}"
            else:
                base_formula = "=$B$1"
                vat_formula = (
                    Decimal("0.00")
                    if row_data.vat_rate.is_exempt
                    else f"=IF(ISNUMBER(B{r_idx}), ROUND(C{r_idx}*B{r_idx}, 2), 0)"
                )
                total_formula = f"=C{r_idx}+D{r_idx}"

            self._set_cell(ws, r_idx, 3, base_formula, number_format=MONEY_FORMAT, font=row_font, display_hint=format_rub(row_data.base))
            self._set_cell(ws, r_idx, 4, vat_formula, number_format=MONEY_FORMAT, font=row_font, display_hint=format_rub(row_data.vat))
            self._set_cell(ws, r_idx, 5, total_formula, number_format=MONEY_FORMAT, font=row_font, display_hint=format_rub(row_data.total))
            self._set_cell(ws, r_idx, 6, f"=D{r_idx}-$D${baseline_row_idx}", number_format=MONEY_FORMAT, font=row_font, display_hint=format_rub(row_data.delta_vat))
            self._set_cell(ws, r_idx, 7, f"=E{r_idx}-$E${baseline_row_idx}", number_format=MONEY_FORMAT, font=row_font, display_hint=format_rub(row_data.delta_total))
            self._set_cell(
                ws,
                r_idx,
                8,
                f"=IF($E${baseline_row_idx}=0, 0, (E{r_idx}-$E${baseline_row_idx})/$E${baseline_row_idx})",
                number_format=PERCENT_FORMAT,
                font=row_font,
                display_hint=f"{row_data.delta_total_pct or Decimal('0'):.2f}%",
            )

        self._apply_auto_widths(ws)
        return wb, filename


def export_single_vat_workbook(
    result: SingleVatResult, *, include_timestamp: bool = True
) -> tuple[Workbook, str]:
    """Экспортирует одиночный расчёт НДС в книгу Excel."""
    return WorkbookBuilder(include_timestamp=include_timestamp).build_single(result)


def export_advance_workbook(
    result: AdvanceResult, *, include_timestamp: bool = True
) -> tuple[Workbook, str]:
    """Экспортирует расчёт авансов и отгрузки в книгу Excel."""
    return WorkbookBuilder(include_timestamp=include_timestamp).build_advance(result)


def export_prepayment_workbook(
    result: PrepaymentResult, *, include_timestamp: bool = True
) -> tuple[Workbook, str]:
    """Экспортирует расчёт предоплаты и постоплаты в книгу Excel."""
    return WorkbookBuilder(include_timestamp=include_timestamp).build_prepayment(result)


def export_estimate_workbook(
    result: EstimateResult, *, include_timestamp: bool = True
) -> tuple[Workbook, str]:
    """Экспортирует многострочную смету в книгу Excel."""
    return WorkbookBuilder(include_timestamp=include_timestamp).build_estimate(result)


def export_comparison_workbook(
    result: RateComparisonResult, *, include_timestamp: bool = True
) -> tuple[Workbook, str]:
    """Экспортирует сравнение ставок в книгу Excel."""
    return WorkbookBuilder(include_timestamp=include_timestamp).build_comparison(result)


def save_workbook(wb: Workbook, filepath: str | Path) -> Path:
    """Атомарно сохраняет книгу Excel через временный файл и os.replace."""
    target = Path(filepath)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target.stem}_", suffix=".tmp.xlsx", dir=str(target.parent)
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(tmp_path)
        for attempt in range(3):
            try:
                os.replace(tmp_path, target)
                break
            except PermissionError:
                if attempt == 2:
                    raise
                time.sleep(0.05)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise
    return target
