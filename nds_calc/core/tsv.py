"""Чистый парсер табличных данных (TSV / CSV с ';') для вставки в смету."""

from __future__ import annotations

from decimal import Decimal
import re
from typing import Any

from .math import format_decimal_plain, make_custom_vat_rate, parse_decimal

MAX_TSV_ROWS = 200

_HEADER_KEYWORDS = frozenset(
    {
        "№",
        "#",
        "n",
        "п/п",
        "наименование",
        "название",
        "товар",
        "услуга",
        "позиция",
        "товар / услуга",
        "кол-во",
        "количество",
        "кол.",
        "ед.",
        "ед",
        "ед. изм.",
        "единица",
        "цена",
        "стоимость",
        "режим",
        "режим цены",
        "ставка",
        "ставка ндс",
        "ндс",
        "сумма",
        "сумма без ндс",
        "итого",
        "итого с ндс",
    }
)

_TOTAL_ROW_LABELS = frozenset({"итого", "всего", "итого по строкам", "всего с ндс"})


def _is_valid_number(raw: str) -> Decimal | None:
    try:
        return parse_decimal(raw, default=None, allow_negative=False)
    except ValueError:
        return None


def _is_header_row(parts: list[str]) -> bool:
    if not parts:
        return False
    normalized = [p.strip().lower() for p in parts if p.strip()]
    if not normalized:
        return False
    hits = sum(1 for token in normalized if token in _HEADER_KEYWORDS)
    if hits >= 2:
        return True
    if len(normalized) == 1 and normalized[0] in _HEADER_KEYWORDS:
        return True
    return False


def _is_total_summary_row(parts: list[str]) -> bool:
    non_empty = [p.strip().lower() for p in parts if p.strip()]
    if not non_empty:
        return False
    if non_empty[0] in _TOTAL_ROW_LABELS:
        return True
    if len(parts) >= 2 and not parts[0].strip() and parts[1].strip().lower() in _TOTAL_ROW_LABELS:
        return True
    return False


def _parse_rate_token(raw_rate: str) -> tuple[str, str | None]:
    cleaned = raw_rate.strip()
    low = cleaned.lower()
    if not low or low in ("общая", "общая ставка", "global", "по умолчанию"):
        return "global", None
    if low in ("без ндс", "без налога (ндс)", "без налога", "exempt", "б/ндс"):
        return "exempt", None

    stripped_pct = cleaned.rstrip("%").strip()
    try:
        pct_val = parse_decimal(stripped_pct, default=None, allow_negative=False)
    except ValueError:
        # Проверяем шаблоны вида "7% (УСН)" или "5% УСН"
        match = re.match(r"^\s*([\d.,]+)\s*%?\s*(?:\(?\s*усн\s*\)?)?\s*$", low)
        if not match:
            return "global", f"Некорректная ставка НДС: {cleaned}"
        try:
            pct_val = parse_decimal(match.group(1), default=None, allow_negative=False)
        except ValueError:
            return "global", f"Некорректная ставка НДС: {cleaned}"

    try:
        custom = make_custom_vat_rate(pct_val)
    except ValueError as exc:
        return "global", str(exc)

    pct_plain = format_decimal_plain(custom.percent)
    if pct_plain == "22":
        return "22", None
    if pct_plain == "20":
        return "20", None
    if pct_plain == "10":
        return "10", None
    if pct_plain == "7":
        return "usn_7", None
    if pct_plain == "5":
        return "usn_5", None
    if pct_plain == "0":
        return "0", None
    return custom.code, None


def _split_line(line: str) -> list[str]:
    if "\t" in line:
        return [p.strip() for p in line.split("\t")]
    if ";" in line:
        candidates = [p.strip() for p in line.split(";")]
        has_number = any(_is_valid_number(p) is not None for p in candidates)
        if has_number or _is_header_row(candidates) or _is_total_summary_row(candidates):
            return candidates
    return [line.strip()]


def parse_estimate_tsv(text: str) -> list[dict[str, Any]]:
    """Парсит текст из буфера обмена (TSV/CSV с ';') в список строк для сметы.

    Возвращает список словарей формата:
        {
            "name": str,
            "qty": str,
            "unit": str,
            "price": str,
            "price_is_with_vat": bool,
            "rate_code": str,
            "error": str | None,
        }
    """
    if not text or not text.strip():
        return []

    raw_lines = [ln for ln in text.splitlines() if ln.strip()]
    if not raw_lines:
        return []

    parsed_rows: list[dict[str, Any]] = []
    first_non_empty_seen = False

    for line in raw_lines:
        parts = _split_line(line)
        if not first_non_empty_seen:
            first_non_empty_seen = True
            if _is_header_row(parts):
                continue

        if _is_total_summary_row(parts):
            continue

        # Распознаём собственную выгрузку с ведущей колонкой "№"
        if (
            len(parts) >= 5
            and parts[0].isdigit()
            and int(parts[0]) >= 1
            and parts[1]
            and _is_valid_number(parts[1]) is None
            and _is_valid_number(parts[2]) is not None
        ):
            parts = parts[1:]

        name = "Позиция"
        qty_str = "1"
        unit = "шт"
        price_str = ""
        price_is_with_vat = False
        rate_code = "global"
        row_errors: list[str] = []

        if len(parts) >= 4:
            name = parts[0] or "Позиция"
            raw_qty = parts[1]
            unit = parts[2] or "шт"
            raw_price = parts[3]

            qty_dec = _is_valid_number(raw_qty)
            if qty_dec is None:
                qty_str = raw_qty
                row_errors.append(f"Некорректное количество: {raw_qty or '(пусто)'}")
            else:
                qty_str = format_decimal_plain(qty_dec)

            price_dec = _is_valid_number(raw_price)
            if price_dec is None:
                price_str = raw_price
                row_errors.append(f"Некорректная цена: {raw_price or '(пусто)'}")
            else:
                price_str = format_decimal_plain(price_dec)

            if len(parts) >= 5 and "с ндс" in parts[4].lower():
                price_is_with_vat = True
            if len(parts) >= 6 and parts[5].strip():
                rate_code, rate_err = _parse_rate_token(parts[5])
                if rate_err:
                    row_errors.append(rate_err)

        elif len(parts) == 3:
            name = parts[0] or "Позиция"
            qty_dec = _is_valid_number(parts[1])
            if qty_dec is not None:
                qty_str = format_decimal_plain(qty_dec)
            else:
                unit = parts[1] or "шт"

            price_dec = _is_valid_number(parts[2])
            if price_dec is None:
                price_str = parts[2]
                row_errors.append(f"Некорректная цена: {parts[2] or '(пусто)'}")
            else:
                price_str = format_decimal_plain(price_dec)

        elif len(parts) == 2:
            name = parts[0] or "Позиция"
            price_dec = _is_valid_number(parts[1])
            if price_dec is None:
                price_str = parts[1]
                row_errors.append(f"Некорректная цена: {parts[1] or '(пусто)'}")
            else:
                price_str = format_decimal_plain(price_dec)

        else:
            single_dec = _is_valid_number(parts[0])
            if single_dec is not None:
                price_str = format_decimal_plain(single_dec)
            else:
                name = parts[0] or "Позиция"

        parsed_rows.append(
            {
                "name": name,
                "qty": qty_str,
                "unit": unit,
                "price": price_str,
                "price_is_with_vat": price_is_with_vat,
                "rate_code": rate_code,
                "error": "; ".join(row_errors) if row_errors else None,
            }
        )

        if len(parsed_rows) > MAX_TSV_ROWS:
            raise ValueError(
                f"Превышен лимит строк при вставке из буфера (максимум {MAX_TSV_ROWS})"
            )

    return parsed_rows
