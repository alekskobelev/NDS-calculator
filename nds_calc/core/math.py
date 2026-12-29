"""Математическое ядро точных бухгалтерских расчётов НДС на Decimal."""

from __future__ import annotations

from collections import defaultdict
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import re
from typing import Literal, Sequence

from .models import (
    AdvanceResult,
    EstimateResult,
    LineItem,
    LineItemResult,
    PrepaymentResult,
    RateComparisonResult,
    RateComparisonRow,
    RateGroupSummary,
    SingleVatResult,
    VAT_PRESETS,
    VAT_PRESETS_BY_CODE,
    VatRate,
)

KOPECK = Decimal("0.01")
HUNDRED = Decimal("100")
MAX_ABS_AMOUNT = Decimal("1000000000000000")

_LEADING_CURRENCY_RE = re.compile(
    r"^\s*(?:₽|(?:руб\.?|rub|р\.)(?=\s|\d|$))\s*", re.IGNORECASE
)
_TRAILING_CURRENCY_RE = re.compile(
    r"(?:\s+(?:руб\.?|rub|р\.?|₽)|(?<=[\d.,])(?:руб\.?|rub|р\.|₽))\s*$",
    re.IGNORECASE,
)


def format_decimal_plain(value: Decimal) -> str:
    """Форматирует Decimal в простую строку без научной нотации и лишних нулей."""
    if not isinstance(value, Decimal) or not value.is_finite():
        raise ValueError(f"Недопустимое число: {value}")
    text = format(value, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    if text in ("", "-0"):
        return "0"
    return text


def _validate_amount(value: Decimal, field_name: str = "Сумма") -> Decimal:
    if isinstance(value, bool) or not isinstance(value, Decimal):
        raise ValueError(f"{field_name}: ожидается Decimal")
    if not value.is_finite():
        raise ValueError(f"{field_name}: недопустимое число")
    if abs(value) > MAX_ABS_AMOUNT:
        raise ValueError(f"{field_name}: превышает допустимый предел ({MAX_ABS_AMOUNT})")
    return value


def _is_valid_thousands_grouping(parts: list[str]) -> bool:
    if len(parts) < 2:
        return False
    first = parts[0]
    if not first.isdigit() or not (1 <= len(first) <= 3):
        return False
    return all(len(part) == 3 and part.isdigit() for part in parts[1:])


def round_kopecks(value: Decimal) -> Decimal:
    """Округляет сумму до копеек (2 знака) по математическому правилу ROUND_HALF_UP."""
    _validate_amount(value, "Сумма")
    try:
        rounded = value.quantize(KOPECK, rounding=ROUND_HALF_UP)
    except InvalidOperation as exc:
        raise ValueError(f"Невозможно округлить число: {value}") from exc
    return Decimal("0.00") if rounded == 0 else rounded


def parse_decimal(
    raw: str,
    default: Decimal | None = Decimal("0"),
    *,
    allow_negative: bool = True,
) -> Decimal:
    """Парсит строку с валютой, пробелами, апострофами и смешанными разделителями в Decimal."""
    if isinstance(raw, bool):
        raise ValueError("Некорректное число: логическое значение")
    if raw is None:
        if default is not None:
            return default
        raise ValueError("Пустое значение")
    if not isinstance(raw, str):
        raise ValueError(f"Некорректное число: {raw}")

    stripped_raw = raw.strip()
    if not stripped_raw:
        if default is not None:
            return default
        raise ValueError("Пустое значение")

    cleaned = _LEADING_CURRENCY_RE.sub("", stripped_raw)
    cleaned = _TRAILING_CURRENCY_RE.sub("", cleaned)
    for ch in (" ", "\u00a0", "\u202f", "\t", "'", "’", "_"):
        cleaned = cleaned.replace(ch, "")
    cleaned = cleaned.strip()

    if not cleaned:
        raise ValueError(f"Некорректное число: {raw}")

    sign = ""
    unsigned = cleaned
    if unsigned[0] in ("+", "-"):
        sign = unsigned[0]
        unsigned = unsigned[1:]
        if not unsigned:
            raise ValueError(f"Некорректное число: {raw}")

    has_comma = "," in unsigned
    has_dot = "." in unsigned

    if has_comma and has_dot:
        if unsigned.rfind(".") > unsigned.rfind(","):
            dot_parts = unsigned.split(".")
            if len(dot_parts) != 2:
                raise ValueError(f"Некорректное число: {raw}")
            int_parts = dot_parts[0].split(",")
            if not _is_valid_thousands_grouping(int_parts):
                raise ValueError(f"Некорректная группировка разрядов: {raw}")
            normalized = sign + "".join(int_parts) + "." + dot_parts[1]
        else:
            comma_parts = unsigned.split(",")
            if len(comma_parts) != 2:
                raise ValueError(f"Некорректное число: {raw}")
            int_parts = comma_parts[0].split(".")
            if not _is_valid_thousands_grouping(int_parts):
                raise ValueError(f"Некорректная группировка разрядов: {raw}")
            normalized = sign + "".join(int_parts) + "." + comma_parts[1]
    elif has_comma:
        if unsigned.count(",") > 1:
            comma_parts = unsigned.split(",")
            if not _is_valid_thousands_grouping(comma_parts):
                raise ValueError(f"Некорректная группировка разрядов: {raw}")
            normalized = sign + "".join(comma_parts)
        else:
            normalized = sign + unsigned.replace(",", ".")
    elif has_dot:
        if unsigned.count(".") > 1:
            dot_parts = unsigned.split(".")
            if not _is_valid_thousands_grouping(dot_parts):
                raise ValueError(f"Некорректная группировка разрядов: {raw}")
            normalized = sign + "".join(dot_parts)
        else:
            normalized = sign + unsigned
    else:
        normalized = sign + unsigned

    try:
        value = Decimal(normalized)
    except InvalidOperation as exc:
        raise ValueError(f"Некорректное число: {raw}") from exc

    if not value.is_finite():
        raise ValueError(f"Недопустимое число: {raw}")
    if abs(value) > MAX_ABS_AMOUNT:
        raise ValueError(f"Число превышает допустимый предел: {raw}")
    if not allow_negative and value < 0:
        raise ValueError(f"Число не может быть отрицательным: {raw}")
    return value


def get_preset_rate(code: str) -> VatRate:
    """Возвращает предустановленную ставку по коду."""
    if code not in VAT_PRESETS_BY_CODE:
        raise KeyError(f"Неизвестный код ставки НДС: {code}")
    return VAT_PRESETS_BY_CODE[code]


def make_custom_vat_rate(raw_percent: str | Decimal | int | float) -> VatRate:
    """Создаёт и валидирует пользовательскую ставку НДС в диапазоне 0..100%."""
    if isinstance(raw_percent, bool):
        raise ValueError("Ставка НДС не может быть логическим значением")
    if isinstance(raw_percent, Decimal):
        pct = raw_percent
    elif isinstance(raw_percent, (int, float)):
        pct = Decimal(str(raw_percent))
    else:
        pct = parse_decimal(raw_percent, default=None, allow_negative=False)

    if not pct.is_finite() or pct < Decimal("0") or pct > HUNDRED:
        raise ValueError("Ставка НДС должна быть в диапазоне от 0% до 100%")

    pct_quant = pct.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
    pct_str = format_decimal_plain(pct_quant)
    return VatRate(
        code=f"custom_{pct_str}",
        label=f"{pct_str}%",
        percent=pct,
        is_exempt=False,
    )


def format_calculated_rate(rate: VatRate) -> str:
    """Возвращает строку расчётной ставки (например, '22/122', '5.5/105.5', '0%', 'Без НДС')."""
    if rate.is_exempt:
        return "Без НДС"
    if rate.percent == 0:
        return "0%"
    p_str = format_decimal_plain(rate.percent)
    denom_str = format_decimal_plain(HUNDRED + rate.percent)
    return f"{p_str}/{denom_str}"


def _normalize_rate(vat_rate: VatRate | Decimal) -> VatRate:
    if isinstance(vat_rate, VatRate):
        return vat_rate
    _validate_amount(vat_rate, "Ставка НДС")
    pct = vat_rate * HUNDRED
    pct_str = format_decimal_plain(pct.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
    return VatRate(code=pct_str, label=f"{pct_str}%", percent=pct, is_exempt=False)


def calculate_add_vat(base: Decimal, vat_rate: VatRate | Decimal) -> SingleVatResult:
    """Начисляет НДС сверху на сумму без НДС."""
    rate_obj = _normalize_rate(vat_rate)
    base_rounded = round_kopecks(base)
    vat = round_kopecks(base_rounded * rate_obj.rate) if rate_obj.rate > 0 else Decimal("0.00")
    total = base_rounded + vat
    return SingleVatResult(
        base=base_rounded,
        vat=vat,
        total=total,
        vat_rate=rate_obj,
        mode="add",
    )


def calculate_extract_vat(total: Decimal, vat_rate: VatRate | Decimal) -> SingleVatResult:
    """Выделяет НДС из суммы с НДС."""
    rate_obj = _normalize_rate(vat_rate)
    total_rounded = round_kopecks(total)
    rate_val = rate_obj.rate
    vat = (
        round_kopecks(total_rounded * rate_val / (Decimal("1") + rate_val))
        if rate_val > 0
        else Decimal("0.00")
    )
    base = total_rounded - vat
    return SingleVatResult(
        base=base,
        vat=vat,
        total=total_rounded,
        vat_rate=rate_obj,
        mode="extract",
    )


def _calculate_single(
    amount: Decimal, rate_obj: VatRate, *, is_with_vat: bool
) -> SingleVatResult:
    if is_with_vat:
        return calculate_extract_vat(amount, rate_obj)
    return calculate_add_vat(amount, rate_obj)


def calculate_advance_vat(
    advance_amount: Decimal,
    second_amount: Decimal,
    vat_rate: VatRate | Decimal,
    *,
    adv_is_with_vat: bool = True,
    second_is_with_vat: bool = False,
    second_mode: Literal["rest", "contract_total"] = "rest",
) -> AdvanceResult:
    """Рассчитывает НДС по авансу, отгрузке, вычету авансового НДС и итогам договора."""
    if second_mode not in ("rest", "contract_total"):
        raise ValueError(f"Неизвестный режим второго поля: {second_mode}")

    rate_obj = _normalize_rate(vat_rate)
    _validate_amount(advance_amount, "Аванс")
    _validate_amount(second_amount, "Отгрузка / договор")
    adv_res = _calculate_single(advance_amount, rate_obj, is_with_vat=adv_is_with_vat)
    second_res = _calculate_single(second_amount, rate_obj, is_with_vat=second_is_with_vat)

    if second_mode == "rest":
        rest_base = second_res.base
        rest_vat = second_res.vat
        rest_total = second_res.total
        contract_base = adv_res.base + rest_base
        contract_vat = adv_res.vat + rest_vat
        contract_total = adv_res.total + rest_total
        adv_vat_deduction = adv_res.vat
        net_vat_payable = contract_vat - adv_vat_deduction
        total_vat = contract_vat
    else:
        contract_base = second_res.base
        contract_vat = second_res.vat
        contract_total = second_res.total
        rest_base = contract_base - adv_res.base
        rest_vat = contract_vat - adv_res.vat
        rest_total = contract_total - adv_res.total
        if adv_res.vat >= 0 and contract_vat >= 0:
            adv_vat_deduction = min(adv_res.vat, contract_vat)
        else:
            adv_vat_deduction = Decimal("0.00")
        net_vat_payable = contract_vat - adv_vat_deduction
        total_vat = max(contract_vat, adv_res.vat)

    uncredited_adv_vat = adv_res.vat - adv_vat_deduction
    is_overpaid = rest_total < Decimal("0.00")

    return AdvanceResult(
        adv_base=adv_res.base,
        adv_vat=adv_res.vat,
        adv_total=adv_res.total,
        rest_base=rest_base,
        rest_vat=rest_vat,
        rest_total=rest_total,
        contract_base=contract_base,
        contract_vat=contract_vat,
        contract_total=contract_total,
        adv_vat_deduction=adv_vat_deduction,
        net_vat_payable=net_vat_payable,
        total_vat=total_vat,
        vat_rate=rate_obj,
        adv_is_with_vat=adv_is_with_vat,
        second_is_with_vat=second_is_with_vat,
        second_mode=second_mode,
        uncredited_adv_vat=uncredited_adv_vat,
        is_overpaid=is_overpaid,
    )


def calculate_prepayment_vat(
    contract_amount: Decimal,
    prepayment_value: Decimal,
    vat_rate: VatRate | Decimal,
    *,
    contract_is_with_vat: bool = False,
    prepayment_mode: Literal["percent", "fixed_without_vat", "fixed_with_vat"] = "percent",
) -> PrepaymentResult:
    """Рассчитывает предоплату, постоплату и итоги договора со строгой сходимостью копеек."""
    if prepayment_mode not in ("percent", "fixed_without_vat", "fixed_with_vat"):
        raise ValueError(f"Неизвестный режим предоплаты: {prepayment_mode}")

    rate_obj = _normalize_rate(vat_rate)
    _validate_amount(contract_amount, "Сумма договора")
    _validate_amount(prepayment_value, "Значение предоплаты")
    contract_res = _calculate_single(
        contract_amount, rate_obj, is_with_vat=contract_is_with_vat
    )

    if prepayment_mode == "percent":
        if prepayment_value < Decimal("0") or prepayment_value > HUNDRED:
            raise ValueError("Процент предоплаты должен быть в диапазоне от 0 до 100%")
        if contract_is_with_vat:
            prep_total_raw = round_kopecks(contract_res.total * prepayment_value / HUNDRED)
            prep_res = calculate_extract_vat(prep_total_raw, rate_obj)
        else:
            prep_base_raw = round_kopecks(contract_res.base * prepayment_value / HUNDRED)
            prep_res = calculate_add_vat(prep_base_raw, rate_obj)
    elif prepayment_mode == "fixed_without_vat":
        prep_res = calculate_add_vat(prepayment_value, rate_obj)
        if prep_res.base < 0 or prep_res.base > contract_res.base:
            raise ValueError("Сумма предоплаты без НДС должна быть в пределах суммы договора")
        if contract_is_with_vat:
            if prep_res.total > contract_res.total:
                if prep_res.base == contract_res.base:
                    prep_res = SingleVatResult(
                        base=contract_res.base,
                        vat=contract_res.vat,
                        total=contract_res.total,
                        vat_rate=rate_obj,
                        mode="add",
                    )
                else:
                    raise ValueError("Сумма предоплаты с НДС превышает сумму договора")
            elif prep_res.vat > contract_res.vat:
                adj_vat = contract_res.vat
                prep_res = SingleVatResult(
                    base=prep_res.base,
                    vat=adj_vat,
                    total=prep_res.base + adj_vat,
                    vat_rate=rate_obj,
                    mode="add",
                )
    else:
        prep_res = calculate_extract_vat(prepayment_value, rate_obj)
        if prep_res.total < 0 or prep_res.total > contract_res.total:
            raise ValueError("Сумма предоплаты с НДС должна быть в пределах суммы договора")
        if contract_is_with_vat and prep_res.vat > contract_res.vat:
            adj_vat = contract_res.vat
            prep_res = SingleVatResult(
                base=prep_res.total - adj_vat,
                vat=adj_vat,
                total=prep_res.total,
                vat_rate=rate_obj,
                mode="extract",
            )

    if contract_is_with_vat:
        post_total = contract_res.total - prep_res.total
        post_vat = contract_res.vat - prep_res.vat
        post_base = contract_res.base - prep_res.base
        total_base = contract_res.base
        total_vat = contract_res.vat
        total_with_vat = contract_res.total
    else:
        post_base = contract_res.base - prep_res.base
        post_res = calculate_add_vat(post_base, rate_obj)
        post_vat = post_res.vat
        post_total = post_res.total
        total_base = prep_res.base + post_base
        total_vat = prep_res.vat + post_vat
        total_with_vat = prep_res.total + post_total

    if prepayment_mode == "percent":
        eff_pct = round_kopecks(prepayment_value)
    elif contract_is_with_vat and total_with_vat > 0:
        eff_pct = round_kopecks(prep_res.total * HUNDRED / total_with_vat)
    elif not contract_is_with_vat and total_base > 0:
        eff_pct = round_kopecks(prep_res.base * HUNDRED / total_base)
    else:
        eff_pct = Decimal("0.00")

    return PrepaymentResult(
        prep_base=prep_res.base,
        prep_vat=prep_res.vat,
        prep_total=prep_res.total,
        post_base=post_base,
        post_vat=post_vat,
        post_total=post_total,
        total_base=total_base,
        total_vat=total_vat,
        total_with_vat=total_with_vat,
        vat_rate=rate_obj,
        contract_is_with_vat=contract_is_with_vat,
        prepayment_mode=prepayment_mode,
        prepayment_input_value=prepayment_value,
        effective_prepayment_percent=eff_pct,
    )


def calculate_estimate(
    items: Sequence[LineItem],
    *,
    rounding_mode: Literal["per_line", "per_rate_group"] = "per_line",
    price_precision: int = 2,
) -> EstimateResult:
    """Рассчитывает многострочную смету/счёт с группировкой по ставкам и копеечной сверкой."""
    if rounding_mode not in ("per_line", "per_rate_group"):
        raise ValueError(f"Неизвестный режим округления сметы: {rounding_mode}")
    if price_precision not in (2, 4):
        raise ValueError("Точность цены должна быть 2 или 4 знака")

    price_quant = Decimal("10") ** (-price_precision)
    calculated_items: list[LineItemResult] = []
    grouped: dict[tuple[bool, Decimal], list[LineItemResult]] = defaultdict(list)

    for item in items:
        _validate_amount(item.qty, f"Количество ({item.name})")
        _validate_amount(item.price, f"Цена ({item.name})")
        if item.qty < 0 or item.price < 0:
            raise ValueError(f"Отрицательные значения недопустимы в позиции: {item.name}")
        effective_price = item.price.quantize(price_quant, rounding=ROUND_HALF_UP)
        raw_amount = item.qty * effective_price
        _validate_amount(raw_amount, f"Сумма строки ({item.name})")
        line_res = _calculate_single(
            raw_amount, item.vat_rate, is_with_vat=item.price_is_with_vat
        )
        item_result = LineItemResult(
            item=item,
            effective_price=effective_price,
            base=line_res.base,
            vat=line_res.vat,
            total=line_res.total,
        )
        calculated_items.append(item_result)
        grouped[(item.vat_rate.is_exempt, item.vat_rate.rate)].append(item_result)

    groups: list[RateGroupSummary] = []
    for _key, group_lines in grouped.items():
        group_rate = group_lines[0].item.vat_rate
        lines_base_sum = sum((r.base for r in group_lines), Decimal("0.00"))
        lines_vat_sum = sum((r.vat for r in group_lines), Decimal("0.00"))
        lines_total_sum = sum((r.total for r in group_lines), Decimal("0.00"))

        if group_rate.is_exempt or group_rate.rate == 0:
            group_base = lines_base_sum
            group_vat = Decimal("0.00")
            group_total = lines_total_sum
        elif all(r.item.price_is_with_vat for r in group_lines):
            raw_group_total = round_kopecks(
                sum((r.item.qty * r.effective_price for r in group_lines), Decimal("0"))
            )
            group_res = calculate_extract_vat(raw_group_total, group_rate)
            group_base, group_vat, group_total = (
                group_res.base,
                group_res.vat,
                group_res.total,
            )
        elif all(not r.item.price_is_with_vat for r in group_lines):
            raw_group_base = round_kopecks(
                sum((r.item.qty * r.effective_price for r in group_lines), Decimal("0"))
            )
            group_res = calculate_add_vat(raw_group_base, group_rate)
            group_base, group_vat, group_total = (
                group_res.base,
                group_res.vat,
                group_res.total,
            )
        else:
            group_res = calculate_add_vat(lines_base_sum, group_rate)
            group_base, group_vat, group_total = (
                group_res.base,
                group_res.vat,
                group_res.total,
            )

        groups.append(
            RateGroupSummary(
                vat_rate=group_rate,
                lines_count=len(group_lines),
                lines_base_sum=lines_base_sum,
                lines_vat_sum=lines_vat_sum,
                lines_total_sum=lines_total_sum,
                group_base=group_base,
                group_vat=group_vat,
                group_total=group_total,
                rounding_diff_vat=group_vat - lines_vat_sum,
            )
        )

    per_line_total_vat = sum((g.lines_vat_sum for g in groups), Decimal("0.00"))
    per_rate_group_total_vat = sum((g.group_vat for g in groups), Decimal("0.00"))

    if rounding_mode == "per_line":
        total_base = sum((g.lines_base_sum for g in groups), Decimal("0.00"))
        total_vat = per_line_total_vat
        total_with_vat = sum((g.lines_total_sum for g in groups), Decimal("0.00"))
    else:
        total_base = sum((g.group_base for g in groups), Decimal("0.00"))
        total_vat = per_rate_group_total_vat
        total_with_vat = sum((g.group_total for g in groups), Decimal("0.00"))

    return EstimateResult(
        items=tuple(calculated_items),
        groups=tuple(groups),
        rounding_mode=rounding_mode,
        price_precision=price_precision,
        total_base=total_base,
        total_vat=total_vat,
        total_with_vat=total_with_vat,
        per_line_total_vat=per_line_total_vat,
        per_rate_group_total_vat=per_rate_group_total_vat,
        rounding_diff_vat=per_rate_group_total_vat - per_line_total_vat,
    )


def compare_rates(
    amount: Decimal,
    *,
    is_with_vat: bool = False,
    rates: Sequence[VatRate] | None = None,
    baseline_rate: VatRate | None = None,
) -> RateComparisonResult:
    """Сравнивает налоговую нагрузку по набору ставок относительно базовой ставки.

    Дублирующиеся по (is_exempt, rate) ставки автоматически дедуплицируются.
    Если baseline_rate отсутствует среди переданных rates, он гарантированно
    добавляется в результирующую матрицу.
    """
    _validate_amount(amount, "Сумма сравнения")
    raw_rates = tuple(rates) if rates is not None else VAT_PRESETS
    if not raw_rates:
        raise ValueError("Список ставок для сравнения не может быть пустым")

    deduped: list[VatRate] = []
    seen_keys: set[tuple[bool, Decimal]] = set()
    for rate_obj in raw_rates:
        key = (rate_obj.is_exempt, rate_obj.rate)
        if key not in seen_keys:
            seen_keys.add(key)
            deduped.append(rate_obj)

    if baseline_rate is None:
        baseline_rate = VAT_PRESETS_BY_CODE.get("20", deduped[0])
        if (baseline_rate.is_exempt, baseline_rate.rate) not in seen_keys:
            baseline_rate = deduped[0]
    else:
        base_key = (baseline_rate.is_exempt, baseline_rate.rate)
        if base_key not in seen_keys:
            deduped.append(baseline_rate)
            seen_keys.add(base_key)

    rate_list = tuple(deduped)

    base_calc = _calculate_single(amount, baseline_rate, is_with_vat=is_with_vat)
    rows: list[RateComparisonRow] = []

    for rate_obj in rate_list:
        calc = _calculate_single(amount, rate_obj, is_with_vat=is_with_vat)
        delta_base = calc.base - base_calc.base
        delta_vat = calc.vat - base_calc.vat
        delta_total = calc.total - base_calc.total

        delta_vat_pct = (
            round_kopecks(delta_vat * HUNDRED / base_calc.vat)
            if base_calc.vat != 0
            else None
        )
        delta_total_pct = (
            round_kopecks(delta_total * HUNDRED / base_calc.total)
            if base_calc.total != 0
            else None
        )

        is_base = (
            rate_obj.is_exempt == baseline_rate.is_exempt
            and rate_obj.rate == baseline_rate.rate
        )
        rows.append(
            RateComparisonRow(
                vat_rate=rate_obj,
                base=calc.base,
                vat=calc.vat,
                total=calc.total,
                delta_base=delta_base,
                delta_vat=delta_vat,
                delta_total=delta_total,
                delta_vat_pct=delta_vat_pct,
                delta_total_pct=delta_total_pct,
                is_baseline=is_base,
            )
        )

    return RateComparisonResult(
        input_amount=round_kopecks(amount),
        is_with_vat=is_with_vat,
        baseline_rate=baseline_rate,
        rows=tuple(rows),
    )
