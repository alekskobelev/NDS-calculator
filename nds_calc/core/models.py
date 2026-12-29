"""Модели данных предметной области и конфигурации Калькулятора НДС PRO."""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from typing import Any, Literal


@dataclass(frozen=True, slots=True)
class VatRate:
    """Представление налоговой ставки НДС (включая «Без НДС»)."""

    code: str
    label: str
    percent: Decimal
    is_exempt: bool = False

    @property
    def rate(self) -> Decimal:
        """Возвращает долю ставки (например, Decimal('0.22')) или 0 для льготы."""
        if self.is_exempt:
            return Decimal("0")
        return self.percent / Decimal("100")

    @property
    def display_short(self) -> str:
        """Краткое отображение ставки без лишних нулей или «Без НДС»."""
        if self.is_exempt:
            return "Без НДС"
        formatted = f"{self.percent:.4f}".rstrip("0").rstrip(".")
        return formatted or "0"


VAT_PRESETS: tuple[VatRate, ...] = (
    VatRate(code="22", label="22%", percent=Decimal("22")),
    VatRate(code="20", label="20%", percent=Decimal("20")),
    VatRate(code="10", label="10%", percent=Decimal("10")),
    VatRate(code="usn_7", label="7% (УСН)", percent=Decimal("7")),
    VatRate(code="usn_5", label="5% (УСН)", percent=Decimal("5")),
    VatRate(code="0", label="0%", percent=Decimal("0")),
    VatRate(code="exempt", label="Без НДС", percent=Decimal("0"), is_exempt=True),
)

VAT_PRESETS_BY_CODE: dict[str, VatRate] = {rate.code: rate for rate in VAT_PRESETS}


@dataclass(frozen=True, slots=True)
class SingleVatResult:
    """Результат простого начисления или выделения НДС."""

    base: Decimal
    vat: Decimal
    total: Decimal
    vat_rate: VatRate
    mode: Literal["add", "extract"]


@dataclass(frozen=True, slots=True)
class AdvanceResult:
    """Результат расчёта аванса, отгрузки, зачёта авансового НДС и итогов договора."""

    adv_base: Decimal
    adv_vat: Decimal
    adv_total: Decimal
    rest_base: Decimal
    rest_vat: Decimal
    rest_total: Decimal
    contract_base: Decimal
    contract_vat: Decimal
    contract_total: Decimal
    adv_vat_deduction: Decimal
    net_vat_payable: Decimal
    total_vat: Decimal
    vat_rate: VatRate
    adv_is_with_vat: bool
    second_is_with_vat: bool
    second_mode: Literal["rest", "contract_total"]
    uncredited_adv_vat: Decimal = Decimal("0.00")
    is_overpaid: bool = False


@dataclass(frozen=True, slots=True)
class PrepaymentResult:
    """Результат разбиения договора на предоплату и постоплату."""

    prep_base: Decimal
    prep_vat: Decimal
    prep_total: Decimal
    post_base: Decimal
    post_vat: Decimal
    post_total: Decimal
    total_base: Decimal
    total_vat: Decimal
    total_with_vat: Decimal
    vat_rate: VatRate
    contract_is_with_vat: bool
    prepayment_mode: Literal["percent", "fixed_without_vat", "fixed_with_vat"]
    prepayment_input_value: Decimal
    effective_prepayment_percent: Decimal


@dataclass(frozen=True, slots=True)
class LineItem:
    """Позиция в смете / счёте."""

    name: str
    qty: Decimal
    unit: str
    price: Decimal
    vat_rate: VatRate
    price_is_with_vat: bool = False


@dataclass(frozen=True, slots=True)
class LineItemResult:
    """Рассчитанная позиция сметы / счёта."""

    item: LineItem
    effective_price: Decimal
    base: Decimal
    vat: Decimal
    total: Decimal


@dataclass(frozen=True, slots=True)
class RateGroupSummary:
    """Сводка по группе ставок в смете с копеечной сверкой."""

    vat_rate: VatRate
    lines_count: int
    lines_base_sum: Decimal
    lines_vat_sum: Decimal
    lines_total_sum: Decimal
    group_base: Decimal
    group_vat: Decimal
    group_total: Decimal
    rounding_diff_vat: Decimal


@dataclass(frozen=True, slots=True)
class EstimateResult:
    """Итог расчёта многострочной сметы / счёта."""

    items: tuple[LineItemResult, ...]
    groups: tuple[RateGroupSummary, ...]
    rounding_mode: Literal["per_line", "per_rate_group"]
    price_precision: int
    total_base: Decimal
    total_vat: Decimal
    total_with_vat: Decimal
    per_line_total_vat: Decimal
    per_rate_group_total_vat: Decimal
    rounding_diff_vat: Decimal


@dataclass(frozen=True, slots=True)
class RateComparisonRow:
    """Строка матрицы сравнения ставок НДС."""

    vat_rate: VatRate
    base: Decimal
    vat: Decimal
    total: Decimal
    delta_base: Decimal
    delta_vat: Decimal
    delta_total: Decimal
    delta_vat_pct: Decimal | None
    delta_total_pct: Decimal | None
    is_baseline: bool = False


@dataclass(frozen=True, slots=True)
class RateComparisonResult:
    """Результат сравнения ставок для заданной суммы."""

    input_amount: Decimal
    is_with_vat: bool
    baseline_rate: VatRate
    rows: tuple[RateComparisonRow, ...]


@dataclass(slots=True)
class AppSettings:
    """Пользовательские настройки приложения."""

    schema_version: int = 1
    theme: str = "system"
    last_rate_code: str = "22"
    custom_rate_percent: str = ""
    last_tab: str = "add"
    window_geometry: str = ""
    last_export_dir: str = ""
    clipboard_use_comma: bool = True
    estimate_rounding_mode: str = "per_line"
    estimate_price_precision: int = 2
    decimal_sep: str = ","


@dataclass(slots=True)
class HistoryEntry:
    """Запись в журнале истории расчётов."""

    id: str
    timestamp: str
    mode: str
    title: str
    rate_label: str
    summary_text: str
    payload: dict[str, Any] = field(default_factory=dict)


@dataclass(slots=True)
class TemplateItem:
    """Сохранённый шаблон расчёта или сметы."""

    id: str
    name: str
    mode: str
    created_at: str
    payload: dict[str, Any] = field(default_factory=dict)
