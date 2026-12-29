"""Экспорт смет и сравнения ставок в CSV (UTF-8 BOM, разделитель ';')."""

from __future__ import annotations

import csv
from datetime import datetime
from decimal import Decimal
import os
from pathlib import Path
import tempfile
import time

from ..core.formatters import format_clipboard_number, format_rate_with_suffix
from ..core.math import format_decimal_plain
from ..core.models import EstimateResult, RateComparisonResult
from .excel import sanitize_filename

_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _sanitize_csv_text(text: str) -> str:
    """Защита от CSV/Excel formula injection (CWE-1236)."""
    if text and text[0] in _FORMULA_PREFIXES:
        return "'" + text
    return text


def make_csv_filename(prefix: str, *, include_timestamp: bool = True) -> str:
    """Формирует безопасное имя CSV-файла с опциональной меткой времени."""
    stamp = f"_{datetime.now():%Y%m%d_%H%M}" if include_timestamp else ""
    return sanitize_filename(f"{prefix}{stamp}.csv")


def _atomic_write_csv_rows(target: Path, rows: list[list[object]]) -> Path:
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target.stem}_", suffix=".tmp.csv", dir=str(target.parent)
    )
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.writer(fh, delimiter=";", lineterminator="\n")
            writer.writerows(rows)
            fh.flush()
            os.fsync(fh.fileno())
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


def export_estimate_csv(
    result: EstimateResult,
    filepath: str | Path,
    *,
    use_comma: bool = True,
) -> Path:
    """Сохраняет смету в CSV-файл, совместимый с русскоязычным Excel."""
    target = Path(filepath)
    rows: list[list[object]] = [
        [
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
    ]

    for idx, line in enumerate(result.items, 1):
        qty_str = format_decimal_plain(line.item.qty)
        price_str = f"{line.effective_price:.{result.price_precision}f}"
        if use_comma:
            qty_str = qty_str.replace(".", ",")
            price_str = price_str.replace(".", ",")

        if line.item.vat_rate.is_exempt:
            rate_str = "Без НДС"
        elif line.item.vat_rate.percent == 0:
            rate_str = "0,00%" if use_comma else "0.00%"
        else:
            rate_str = format_rate_with_suffix(line.item.vat_rate)

        rows.append(
            [
                idx,
                _sanitize_csv_text(line.item.name),
                qty_str,
                _sanitize_csv_text(line.item.unit),
                price_str,
                "С НДС" if line.item.price_is_with_vat else "Без НДС",
                rate_str,
                format_clipboard_number(line.base, use_comma=use_comma),
                format_clipboard_number(line.vat, use_comma=use_comma),
                format_clipboard_number(line.total, use_comma=use_comma),
            ]
        )

    lines_base = sum((r.base for r in result.items), Decimal("0.00"))
    lines_total = sum((r.total for r in result.items), Decimal("0.00"))
    mode_label = "По группам ставок" if result.rounding_mode == "per_rate_group" else "По строкам"

    rows.append(["", "Режим округления", mode_label, "", "", "", "", "", "", ""])

    if result.rounding_mode == "per_rate_group":
        rows.append(
            [
                "",
                "Итого по строкам",
                "",
                "",
                "",
                "",
                "",
                format_clipboard_number(lines_base, use_comma=use_comma),
                format_clipboard_number(result.per_line_total_vat, use_comma=use_comma),
                format_clipboard_number(lines_total, use_comma=use_comma),
            ]
        )
        rows.append(
            [
                "",
                "Копеечная корректировка (группы - строки)",
                "",
                "",
                "",
                "",
                "",
                "",
                format_clipboard_number(result.rounding_diff_vat, use_comma=use_comma),
                "",
            ]
        )
        rows.append(
            [
                "",
                "ИТОГО (по группам ставок)",
                "",
                "",
                "",
                "",
                "",
                format_clipboard_number(result.total_base, use_comma=use_comma),
                format_clipboard_number(result.total_vat, use_comma=use_comma),
                format_clipboard_number(result.total_with_vat, use_comma=use_comma),
            ]
        )
    else:
        rows.append(
            [
                "",
                "ИТОГО (по строкам)",
                "",
                "",
                "",
                "",
                "",
                format_clipboard_number(result.total_base, use_comma=use_comma),
                format_clipboard_number(result.total_vat, use_comma=use_comma),
                format_clipboard_number(result.total_with_vat, use_comma=use_comma),
            ]
        )

    return _atomic_write_csv_rows(target, rows)


def export_comparison_csv(
    result: RateComparisonResult,
    filepath: str | Path,
    *,
    use_comma: bool = True,
) -> Path:
    """Сохраняет матрицу сравнения ставок НДС в CSV."""
    target = Path(filepath)
    rows: list[list[object]] = [
        [
            "Ставка",
            "Сумма без НДС",
            "НДС",
            "Итого с НДС",
            "Δ НДС",
            "Δ Итого",
            "Δ Итого (%)",
        ]
    ]
    for row in result.rows:
        delta_pct = (
            format_clipboard_number(row.delta_total_pct, use_comma=use_comma)
            if row.delta_total_pct is not None
            else ""
        )
        if row.vat_rate.is_exempt:
            rate_label = "Без НДС"
        elif row.vat_rate.percent == 0:
            rate_label = "0,00%" if use_comma else "0.00%"
        else:
            rate_label = row.vat_rate.label

        rows.append(
            [
                _sanitize_csv_text(rate_label),
                format_clipboard_number(row.base, use_comma=use_comma),
                format_clipboard_number(row.vat, use_comma=use_comma),
                format_clipboard_number(row.total, use_comma=use_comma),
                format_clipboard_number(row.delta_vat, use_comma=use_comma),
                format_clipboard_number(row.delta_total, use_comma=use_comma),
                delta_pct,
            ]
        )

    return _atomic_write_csv_rows(target, rows)
