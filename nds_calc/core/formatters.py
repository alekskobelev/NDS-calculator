"""Форматирование сумм, ставок, чисел для буфера обмена и текстовых сводок."""

from __future__ import annotations

from decimal import Decimal, InvalidOperation

from .math import (
    HUNDRED,
    format_calculated_rate,
    format_decimal_plain,
    parse_decimal,
    round_kopecks,
)
from .models import (
    AdvanceResult,
    EstimateResult,
    PrepaymentResult,
    RateComparisonResult,
    SingleVatResult,
    VatRate,
)


def format_rub(value: Decimal | float | int | None, *, decimal_sep: str = ",") -> str:
    """Форматирует денежную сумму в рубли с пробелами и копейками."""
    if value is None or isinstance(value, bool):
        return "—"
    try:
        dec_val = value if isinstance(value, Decimal) else Decimal(str(value))
        rounded = round_kopecks(dec_val)
        formatted = f"{rounded:,.2f} ₽".replace(",", " ")
        if decimal_sep != ".":
            formatted = formatted.replace(".", decimal_sep)
        return formatted
    except (ValueError, TypeError, InvalidOperation):
        return "—"


def format_price(
    value: Decimal | float | int | None,
    *,
    precision: int = 2,
    decimal_sep: str = ",",
) -> str:
    """Форматирует цену за единицу с заданной точностью (2 или 4 знака)."""
    if value is None or isinstance(value, bool):
        return "—"
    try:
        dec_val = value if isinstance(value, Decimal) else Decimal(str(value))
        if not dec_val.is_finite():
            return "—"
        formatted = f"{dec_val:,.{precision}f} ₽".replace(",", " ")
        if decimal_sep != ".":
            formatted = formatted.replace(".", decimal_sep)
        return formatted
    except (ValueError, TypeError, InvalidOperation):
        return "—"


def format_rate(rate: VatRate | Decimal | float) -> str:
    """Форматирует ставку для отображения, убирая лишние нули."""
    if isinstance(rate, VatRate):
        return rate.display_short
    dec_rate = rate if isinstance(rate, Decimal) else Decimal(str(rate))
    formatted = f"{dec_rate * HUNDRED:.4f}".rstrip("0").rstrip(".")
    return formatted or "0"


def format_rate_with_suffix(rate: VatRate) -> str:
    """Возвращает строку вида '22%' или 'Без НДС'."""
    if rate.is_exempt:
        return "Без НДС"
    return f"{rate.display_short}%"


def format_rate_legal(rate: VatRate) -> str:
    """Юридически корректное обозначение ставки (п. 5 ст. 168 НК РФ)."""
    if rate.is_exempt:
        return "Без налога (НДС)"
    return f"{rate.display_short}%"


def format_clipboard_number(
    value: Decimal | float | int | str | None, *, use_comma: bool = True
) -> str:
    """Подготавливает чистое число для буфера обмена (запятая по умолчанию для Excel/1С РФ)."""
    if value is None or isinstance(value, bool):
        return ""
    try:
        if isinstance(value, str):
            stripped = value.strip()
            if not stripped or stripped == "—":
                return ""
            dec_val = parse_decimal(stripped, default=None)
        else:
            dec_val = value if isinstance(value, Decimal) else Decimal(str(value))
        rounded = round_kopecks(dec_val)
    except (ValueError, TypeError, InvalidOperation):
        return ""

    result = f"{rounded:.2f}"
    return result.replace(".", ",") if use_comma else result


def format_summary_single(result: SingleVatResult, *, decimal_sep: str = ",") -> str:
    """Формирует текстовую сводку простого расчёта (начисление или выделение НДС)."""
    if result.vat_rate.is_exempt:
        op_title = "Начисление" if result.mode == "add" else "Выделение"
        lines = [
            f"{op_title} (Без налога (НДС))",
            f"Сумма: {format_rub(result.base if result.mode == 'add' else result.total, decimal_sep=decimal_sep)}",
            "НДС: Без налога (НДС)",
            f"Итого (Без НДС): {format_rub(result.total if result.mode == 'add' else result.base, decimal_sep=decimal_sep)}",
        ]
        return "\n".join(lines)

    rate_text = format_rate_with_suffix(result.vat_rate)
    if result.mode == "add":
        lines = [
            f"Начисление НДС ({rate_text})",
            f"Сумма без НДС: {format_rub(result.base, decimal_sep=decimal_sep)}",
            f"НДС ({rate_text}): {format_rub(result.vat, decimal_sep=decimal_sep)}",
            f"Итого с НДС: {format_rub(result.total, decimal_sep=decimal_sep)}",
        ]
    else:
        calc_note = (
            f", расчётная {format_calculated_rate(result.vat_rate)}"
            if result.vat_rate.percent > 0
            else ""
        )
        lines = [
            f"Выделение НДС ({rate_text}{calc_note})",
            f"Сумма с НДС: {format_rub(result.total, decimal_sep=decimal_sep)}",
            f"в т.ч. НДС ({rate_text}): {format_rub(result.vat, decimal_sep=decimal_sep)}",
            f"Сумма без НДС: {format_rub(result.base, decimal_sep=decimal_sep)}",
        ]
    return "\n".join(lines)


def format_summary_advance(result: AdvanceResult, *, decimal_sep: str = ",") -> str:
    """Формирует текстовую сводку расчёта аванса, отгрузки и зачёта авансового НДС."""
    rate_text = format_rate_legal(result.vat_rate)
    calc_note = (
        f", расчётная {format_calculated_rate(result.vat_rate)}"
        if not result.vat_rate.is_exempt and result.vat_rate.percent > 0
        else ""
    )
    vat_word = "Без налога (НДС)" if result.vat_rate.is_exempt else "НДС"
    contract_title = (
        "Договор/отгрузка всего"
        if result.second_mode == "contract_total"
        else "Итого по договору"
    )
    overpaid_note = " (переплата / к возврату)" if result.is_overpaid else ""
    lines = [
        f"Авансы и отгрузка (ставка {rate_text}{calc_note})",
        f"Аванс: {format_rub(result.adv_total, decimal_sep=decimal_sep)} (база {format_rub(result.adv_base, decimal_sep=decimal_sep)}, {vat_word} {format_rub(result.adv_vat, decimal_sep=decimal_sep)})",
        f"Остаток к отгрузке: {format_rub(result.rest_total, decimal_sep=decimal_sep)}{overpaid_note} (база {format_rub(result.rest_base, decimal_sep=decimal_sep)}, {vat_word} {format_rub(result.rest_vat, decimal_sep=decimal_sep)})",
        f"{contract_title}: {format_rub(result.contract_total, decimal_sep=decimal_sep)} (база {format_rub(result.contract_base, decimal_sep=decimal_sep)}, {vat_word} {format_rub(result.contract_vat, decimal_sep=decimal_sep)})",
        f"Вычет авансового НДС: {format_rub(result.adv_vat_deduction, decimal_sep=decimal_sep)}",
        f"НДС к доплате при отгрузке: {format_rub(result.net_vat_payable, decimal_sep=decimal_sep)}",
    ]
    if result.uncredited_adv_vat > 0:
        lines.append(
            f"Незачтённый авансовый НДС: {format_rub(result.uncredited_adv_vat, decimal_sep=decimal_sep)}"
        )
    lines.append(f"Всего НДС по сделке: {format_rub(result.total_vat, decimal_sep=decimal_sep)}")
    return "\n".join(lines)


def format_summary_prepayment(
    result: PrepaymentResult, *, decimal_sep: str = ","
) -> str:
    """Формирует текстовую сводку разбиения договора на предоплату и постоплату."""
    rate_text = format_rate_legal(result.vat_rate)
    pct_str = format_decimal_plain(result.effective_prepayment_percent)
    if decimal_sep != ".":
        pct_str = pct_str.replace(".", decimal_sep)
    if result.vat_rate.is_exempt:
        lines = [
            f"Предоплата / Постоплата ({rate_text}, предоплата {pct_str}%)",
            f"Предоплата (Без НДС): {format_rub(result.prep_total, decimal_sep=decimal_sep)} (Без налога (НДС))",
            f"Постоплата (Без НДС): {format_rub(result.post_total, decimal_sep=decimal_sep)} (Без налога (НДС))",
            f"Итого по договору (Без НДС): {format_rub(result.total_with_vat, decimal_sep=decimal_sep)}",
        ]
        return "\n".join(lines)

    lines = [
        f"Предоплата / Постоплата (ставка {rate_text}, предоплата {pct_str}%)",
        f"Предоплата: {format_rub(result.prep_total, decimal_sep=decimal_sep)} (без НДС {format_rub(result.prep_base, decimal_sep=decimal_sep)}, НДС {format_rub(result.prep_vat, decimal_sep=decimal_sep)})",
        f"Постоплата: {format_rub(result.post_total, decimal_sep=decimal_sep)} (без НДС {format_rub(result.post_base, decimal_sep=decimal_sep)}, НДС {format_rub(result.post_vat, decimal_sep=decimal_sep)})",
        f"Итого по договору: {format_rub(result.total_with_vat, decimal_sep=decimal_sep)} (без НДС {format_rub(result.total_base, decimal_sep=decimal_sep)}, НДС {format_rub(result.total_vat, decimal_sep=decimal_sep)})",
    ]
    return "\n".join(lines)


def format_summary_estimate(result: EstimateResult, *, decimal_sep: str = ",") -> str:
    """Формирует текстовую сводку многострочной сметы/счёта."""
    mode_label = "по строкам" if result.rounding_mode == "per_line" else "по группам ставок"
    lines = [f"Смета / Счёт ({len(result.items)} поз., округление {mode_label})"]
    for idx, row in enumerate(result.items, 1):
        rate_txt = format_rate_legal(row.item.vat_rate)
        qty_txt = format_decimal_plain(row.item.qty)
        if decimal_sep != ".":
            qty_txt = qty_txt.replace(".", decimal_sep)
        price_txt = format_price(
            row.effective_price,
            precision=result.price_precision,
            decimal_sep=decimal_sep,
        )
        if row.item.vat_rate.is_exempt:
            lines.append(
                f"{idx}. {row.item.name} — {qty_txt} {row.item.unit} × "
                f"{price_txt} ({rate_txt}): итого {format_rub(row.total, decimal_sep=decimal_sep)}"
            )
        else:
            lines.append(
                f"{idx}. {row.item.name} — {qty_txt} {row.item.unit} × "
                f"{price_txt} ({rate_txt}): "
                f"без НДС {format_rub(row.base, decimal_sep=decimal_sep)}, "
                f"НДС {format_rub(row.vat, decimal_sep=decimal_sep)}, "
                f"итого {format_rub(row.total, decimal_sep=decimal_sep)}"
            )
    lines.append(f"Итого без НДС: {format_rub(result.total_base, decimal_sep=decimal_sep)}")
    lines.append(f"Итого НДС: {format_rub(result.total_vat, decimal_sep=decimal_sep)}")
    lines.append(f"Всего с НДС: {format_rub(result.total_with_vat, decimal_sep=decimal_sep)}")
    if result.rounding_mode == "per_rate_group" or result.rounding_diff_vat != 0:
        lines.append(
            f"Копеечная корректировка (группы - строки): {format_rub(result.rounding_diff_vat, decimal_sep=decimal_sep)}"
        )
    return "\n".join(lines)


def format_summary_comparison(
    result: RateComparisonResult, *, decimal_sep: str = ","
) -> str:
    """Формирует текстовую сводку сравнения ставок НДС."""
    base_type = "с НДС" if result.is_with_vat else "без НДС"
    baseline_txt = format_rate_legal(result.baseline_rate)
    lines = [
        f"Сравнение ставок НДС (вход {format_rub(result.input_amount, decimal_sep=decimal_sep)} {base_type}, база сравнения: {baseline_txt})"
    ]
    for row in result.rows:
        rate_txt = format_rate_with_suffix(row.vat_rate)
        mark = " [база]" if row.is_baseline else ""
        delta_sign = "+" if row.delta_vat > 0 else ""
        if row.vat_rate.is_exempt:
            lines.append(
                f"• Без налога (НДС){mark}: сумма {format_rub(row.base, decimal_sep=decimal_sep)}, "
                f"НДС отсутствует (Δ НДС {delta_sign}{format_rub(row.delta_vat, decimal_sep=decimal_sep)}), "
                f"итого {format_rub(row.total, decimal_sep=decimal_sep)}"
            )
        elif row.vat_rate.percent == 0:
            lines.append(
                f"• {rate_txt}{mark}: без НДС {format_rub(row.base, decimal_sep=decimal_sep)}, "
                f"НДС {format_rub(row.vat, decimal_sep=decimal_sep)} (ставка 0%, Δ НДС {delta_sign}{format_rub(row.delta_vat, decimal_sep=decimal_sep)}), "
                f"итого {format_rub(row.total, decimal_sep=decimal_sep)}"
            )
        else:
            lines.append(
                f"• {rate_txt}{mark}: без НДС {format_rub(row.base, decimal_sep=decimal_sep)}, "
                f"НДС {format_rub(row.vat, decimal_sep=decimal_sep)} ({delta_sign}{format_rub(row.delta_vat, decimal_sep=decimal_sep)}), "
                f"итого {format_rub(row.total, decimal_sep=decimal_sep)}"
            )
    return "\n".join(lines)
