# -*- coding: utf-8 -*-
"""Вкладка 6: Сравнение налоговой нагрузки по ставкам НДС РФ."""

from __future__ import annotations

from decimal import InvalidOperation
import tkinter as tk
from typing import Any

from ...core.formatters import format_rate_with_suffix, format_rub, format_summary_comparison
from ...core.math import compare_rates, parse_decimal
from ...core.models import (
    HistoryEntry,
    RateComparisonResult,
    RateComparisonRow,
    TemplateItem,
    VAT_PRESETS,
    VAT_PRESETS_BY_CODE,
    VatRate,
)
from ..widgets import ActionButton, Card, StyledEntry
from .base import BaseTab, SegmentedToggle


class CompareTab(BaseTab):
    """Вкладка сравнения расчёта по всем ставкам РФ относительно базовой."""

    tab_id = "compare"
    tab_title = "Сравнение"
    supports_csv = True

    def __init__(self, parent: tk.Misc, **kwargs: Any) -> None:
        super().__init__(parent, **kwargs)
        self._last_result: RateComparisonResult | None = None
        self._matrix_signature: tuple[str, ...] | None = None
        self._table_rows_widgets: list[dict[str, Any]] = []
        self._build_ui()
        self.recalculate()

    def _build_ui(self) -> None:
        input_card = self._register_widget(
            Card(
                self.body,
                title="Сравнение ставок НДС",
                subtitle="Сравнение 22%, 20%, 10%, 7% (УСН), 5% (УСН), 0% и Без НДС",
                theme=self._theme,
                fonts=self._fonts,
            )
        )
        input_card.pack(fill="x", pady=(0, 8))

        top_row = self._make_frame(input_card, bg_key="surface")
        top_row.pack(fill="x", pady=(0, 6))

        self._make_label(
            top_row,
            text="Сумма:",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(side="left", padx=(0, 8))

        self.toggle_with_vat = self._register_widget(
            SegmentedToggle(
                top_row,
                [(False, "без НДС"), (True, "с НДС")],
                initial=False,
                on_change=lambda _v: self.recalculate(),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=8,
                pady_btn=2,
            )
        )
        self.toggle_with_vat.pack(side="right")

        self.entry_amount = self._register_widget(
            StyledEntry(
                input_card,
                default_value="100000",
                unit="₽",
                theme=self._theme,
                fonts=self._fonts,
                on_change=lambda _v: self.recalculate(),
                on_clear=self.clear,
                select_on_focus=True,
                show_clear_button=True,
            )
        )
        self.entry_amount.pack(fill="x")
        self._bind_entry_interactions(self.entry_amount)

        base_row = self._make_frame(input_card, bg_key="surface")
        base_row.pack(fill="x", pady=(10, 0))
        self._make_label(
            base_row,
            text="База для Δ:",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(side="left", padx=(0, 8))

        baseline_options = [(r.code, r.label) for r in VAT_PRESETS] + [("custom", "Своя")]
        self.toggle_baseline = self._register_widget(
            SegmentedToggle(
                base_row,
                baseline_options,
                initial="22",
                on_change=self._on_baseline_changed,
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=6,
                pady_btn=2,
            )
        )
        self.toggle_baseline.pack(side="left")

        self.error_label = self._make_error_label(input_card, bg_key="surface")

        self.matrix_card = self._register_widget(
            Card(
                self.body,
                title="Матрица расчёта",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        self.matrix_card.pack(fill="both", expand=True, pady=(0, 4))

        # Единая таблица (заголовок + строки данных) для точного выравнивания колонок
        self.matrix_table = self._make_frame(self.matrix_card, bg_key="surface")
        self.matrix_table.pack(fill="x")

        col_specs = (
            (0, 2, 120),
            (1, 1, 105),
            (2, 1, 110),
            (3, 1, 110),
            (4, 1, 100),
            (5, 0, 72),
            (6, 0, 56),
        )
        for col, weight, minsize in col_specs:
            self.matrix_table.columnconfigure(col, weight=weight, minsize=minsize)

        hdr_cols = [
            (0, "Ставка", "w"),
            (1, "Без НДС", "e"),
            (2, "НДС", "e"),
            (3, "Итого с НДС", "e"),
            (4, "Δ НДС (₽)", "e"),
            (5, "Δ Итого %", "e"),
            (6, "", "center"),
        ]
        for col, title, anchor in hdr_cols:
            lbl = self._make_label(
                self.matrix_table,
                text=title,
                fg_key="muted",
                bg_key="surface_alt",
                font_key="ui_sm_bold",
                anchor=anchor,
                padx=6,
                pady=5,
            )
            lbl.grid(row=0, column=col, sticky="nsew")

        hdr_div = self._make_frame(self.matrix_table, bg_key="divider", height=1)
        hdr_div.grid(row=1, column=0, columnspan=7, sticky="ew")

    def _on_baseline_changed(self, code: str) -> None:
        if self._on_select_global_rate is not None:
            if code == "custom":
                top_rate = self._current_vat_rate()
                if top_rate is None or not top_rate.code.startswith("custom_"):
                    self._on_select_global_rate("custom")
            else:
                self._on_select_global_rate(code)
        self.recalculate()

    def sync_baseline_from_global(self, rate_code: str) -> None:
        """Синхронизирует базовую ставку сравнения при смене верхнего RateSelector."""
        if rate_code.startswith("custom"):
            self.toggle_baseline.set("custom", notify=False)
        elif rate_code in VAT_PRESETS_BY_CODE:
            self.toggle_baseline.set(rate_code, notify=False)
        self.recalculate()

    def _destroy_data_rows(self) -> None:
        for entry in self._table_rows_widgets:
            for lbl, _fg, _font in entry["labels"]:
                lbl.destroy()
            entry["btn_cell"].destroy()
            if entry["divider"] is not None:
                entry["divider"].destroy()
        self._table_rows_widgets.clear()

    def _clear_matrix(self) -> None:
        self._last_result = None
        self._matrix_signature = None
        self._destroy_data_rows()

    def _row_display_specs(
        self, row_data: RateComparisonRow, sep: str
    ) -> list[tuple[int, str, str, str, str]]:
        is_base = row_data.is_baseline
        rate_txt = f"{row_data.vat_rate.label} [база]" if is_base else row_data.vat_rate.label

        if row_data.vat_rate.is_exempt:
            vat_txt = "Без НДС"
        elif row_data.vat_rate.percent == 0:
            vat_txt = f"0{sep}00 ₽ (0%)"
        else:
            vat_txt = format_rub(row_data.vat, decimal_sep=sep)

        if row_data.delta_vat > 0:
            delta_fg_key = "danger"
            delta_prefix = "+"
        elif row_data.delta_vat < 0:
            delta_fg_key = "vat"
            delta_prefix = ""
        else:
            delta_fg_key = "muted"
            delta_prefix = ""

        if row_data.delta_vat == 0:
            delta_vat_txt = format_rub(0, decimal_sep=sep)
        else:
            delta_vat_txt = f"{delta_prefix}{format_rub(row_data.delta_vat, decimal_sep=sep)}"

        if row_data.delta_total_pct is None:
            delta_pct_txt = "—"
        elif row_data.delta_total_pct == 0:
            delta_pct_txt = "0%"
        else:
            pct_sign = "+" if row_data.delta_total_pct > 0 else ""
            pct_num = f"{row_data.delta_total_pct:.2f}"
            if sep != ".":
                pct_num = pct_num.replace(".", sep)
            delta_pct_txt = f"{pct_sign}{pct_num}%"

        return [
            (0, rate_txt, "primary" if is_base else "text", "ui_sm_bold" if is_base else "ui_sm", "w"),
            (1, format_rub(row_data.base, decimal_sep=sep), "text", "mono", "e"),
            (2, vat_txt, "vat", "mono", "e"),
            (3, format_rub(row_data.total, decimal_sep=sep), "summary" if is_base else "text", "mono_bold" if is_base else "mono", "e"),
            (4, delta_vat_txt, delta_fg_key, "mono", "e"),
            (5, delta_pct_txt, delta_fg_key, "mono", "e"),
        ]

    def _render_matrix(self, result: RateComparisonResult) -> None:
        sep = self._decimal_sep()
        sig = tuple(r.vat_rate.code for r in result.rows)

        if sig == self._matrix_signature and len(self._table_rows_widgets) == len(result.rows):
            for entry, row_data in zip(self._table_rows_widgets, result.rows):
                is_base = row_data.is_baseline
                row_bg = self._theme["primary_soft"] if is_base else self._theme["surface"]
                entry["is_base"] = is_base
                entry["row_data"] = row_data
                entry["btn_cell"].configure(bg=row_bg)

                cells_spec = self._row_display_specs(row_data, sep)
                new_meta: list[tuple[tk.Label, str, str]] = []
                for (lbl, _old_fg, _old_font), (_col, txt, fg_key, font_key, _anchor) in zip(
                    entry["labels"], cells_spec
                ):
                    lbl.configure(
                        text=txt,
                        bg=row_bg,
                        fg=self._theme[fg_key],
                        font=self._fonts[font_key],
                    )
                    new_meta.append((lbl, fg_key, font_key))
                entry["labels"] = new_meta
                entry["copy_btn"].configure(command=lambda rd=row_data: self._copy_matrix_row(rd))
            return

        self._destroy_data_rows()
        self._matrix_signature = sig

        for idx, row_data in enumerate(result.rows):
            is_base = row_data.is_baseline
            bg_key = "primary_soft" if is_base else "surface"
            row_bg = self._theme[bg_key]
            grid_row = 2 + idx * 2

            cells_spec = self._row_display_specs(row_data, sep)
            labels_meta: list[tuple[tk.Label, str, str]] = []
            for col, txt, fg_key, font_key, anchor in cells_spec:
                lbl = tk.Label(
                    self.matrix_table,
                    text=txt,
                    bg=row_bg,
                    fg=self._theme[fg_key],
                    font=self._fonts[font_key],
                    anchor=anchor,
                    padx=6,
                    pady=5,
                )
                lbl.grid(row=grid_row, column=col, sticky="nsew")
                labels_meta.append((lbl, fg_key, font_key))

            btn_cell = tk.Frame(self.matrix_table, bg=row_bg, padx=4, pady=3)
            btn_cell.grid(row=grid_row, column=6, sticky="nsew")

            copy_btn = ActionButton(
                btn_cell,
                text="Коп.",
                command=lambda rd=row_data: self._copy_matrix_row(rd),
                variant="secondary",
                theme=self._theme,
                fonts=self._fonts,
                takefocus=0,
                padx=8,
                pady=2,
            )
            copy_btn.pack(anchor="center")

            div: tk.Frame | None = None
            if idx < len(result.rows) - 1:
                div = tk.Frame(self.matrix_table, bg=self._theme["divider"], height=1)
                div.grid(row=grid_row + 1, column=0, columnspan=7, sticky="ew")

            self._table_rows_widgets.append(
                {
                    "btn_cell": btn_cell,
                    "labels": labels_meta,
                    "copy_btn": copy_btn,
                    "is_base": is_base,
                    "divider": div,
                    "row_data": row_data,
                }
            )

    def _copy_matrix_row(self, row_data: RateComparisonRow) -> None:
        self._handle_copy_row(
            row_data.total,
            row_data.vat_rate.is_exempt,
            format_rub(row_data.total, decimal_sep=self._decimal_sep()),
        )

    def recalculate(self) -> None:
        raw = self.entry_amount.get().strip()
        if not raw:
            self.entry_amount.set_error(False)
            self._set_inline_error(self.error_label, "")
            self._clear_matrix()
            return

        try:
            amount_val = parse_decimal(raw, default=None, allow_negative=True)
        except (ValueError, InvalidOperation):
            msg = "Введите корректную сумму для сравнения ставок"
            self.entry_amount.set_error(True, msg)
            self._set_inline_error(self.error_label, msg)
            self._clear_matrix()
            return

        self.entry_amount.set_error(False)
        self._set_inline_error(self.error_label, "")

        rates_list: list[VatRate] = list(VAT_PRESETS)
        top_rate = self._current_vat_rate()
        if top_rate is not None and top_rate.code.startswith("custom_"):
            if all(r.rate != top_rate.rate or r.is_exempt != top_rate.is_exempt for r in rates_list):
                rates_list.insert(0, top_rate)

        baseline_code = self.toggle_baseline.get()
        if baseline_code == "custom":
            if top_rate is not None and top_rate.code.startswith("custom_"):
                baseline_rate = top_rate
            else:
                baseline_rate = VAT_PRESETS_BY_CODE["22"]
        else:
            baseline_rate = VAT_PRESETS_BY_CODE.get(baseline_code, VAT_PRESETS_BY_CODE["22"])

        res = compare_rates(
            amount_val,
            is_with_vat=bool(self.toggle_with_vat.get()),
            rates=rates_list,
            baseline_rate=baseline_rate,
        )
        self._last_result = res
        self._render_matrix(res)

    def _ensure_valid_result(self) -> RateComparisonResult | None:
        self.recalculate()
        if self._last_result is not None:
            return self._last_result

        if not self.entry_amount.get().strip():
            msg = "Введите сумму для сравнения ставок"
            self.entry_amount.set_error(True, msg)
            self._set_inline_error(self.error_label, msg)
            self.entry_amount.entry.focus_set()
        self._notify_status("Исправьте ошибки ввода", is_error=True)
        return None

    def clear(self) -> None:
        self.entry_amount.set("")
        self.entry_amount.set_error(False)
        self._set_inline_error(self.error_label, "")
        self._clear_matrix()
        self.entry_amount.entry.focus_set()

    def copy_summary(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        self._handle_copy_text(
            format_summary_comparison(res, decimal_sep=self._decimal_sep()),
            "Таблица сравнения ставок скопирована",
        )

    def export_excel(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        from ...export.excel import export_comparison_workbook

        wb, filename = export_comparison_workbook(res)
        self._save_workbook_via_dialog(wb, filename)

    def export_csv(self) -> None:
        res = self._ensure_valid_result()
        if res is None:
            return
        from ...export.csv_exporter import export_comparison_csv, make_csv_filename

        self._save_csv_via_dialog(
            make_csv_filename("Сравнение_ставок_НДС"),
            lambda path, use_comma: export_comparison_csv(res, path, use_comma=use_comma),
        )

    def handle_enter(self) -> None:
        self.copy_summary()

    def focus_primary(self) -> None:
        self.entry_amount.entry.focus_set()
        self.entry_amount.select_all()

    def get_payload(self) -> dict[str, Any]:
        top_rate = self._current_vat_rate()
        return {
            "amount": self.entry_amount.get().strip(),
            "is_with_vat": bool(self.toggle_with_vat.get()),
            "baseline_code": self.toggle_baseline.get(),
            "rate_code": top_rate.code if top_rate is not None else "22",
        }

    def load_payload(self, payload: dict[str, Any]) -> None:
        if "is_with_vat" in payload:
            self.toggle_with_vat.set(bool(payload["is_with_vat"]), notify=False)
        if "baseline_code" in payload:
            self.toggle_baseline.set(str(payload["baseline_code"]), notify=False)
        if "amount" in payload:
            self.entry_amount.set(str(payload["amount"]))
        self.recalculate()

    def get_history_entry(self) -> HistoryEntry | None:
        if self._last_result is None:
            return None
        res = self._last_result
        sep = self._decimal_sep()
        mode_lbl = "с НДС" if res.is_with_vat else "без НДС"
        return HistoryEntry(
            id=self._new_entry_id(),
            timestamp=self._now_timestamp(),
            mode=self.tab_id,
            title=f"Сравнение ставок от {format_rub(res.input_amount, decimal_sep=sep)} ({mode_lbl})",
            rate_label=f"База {format_rate_with_suffix(res.baseline_rate)}",
            summary_text=format_summary_comparison(res, decimal_sep=sep),
            payload=self.get_payload(),
        )

    def get_template_snapshot(self) -> TemplateItem | None:
        if self._last_result is None:
            return None
        return TemplateItem(
            id=self._new_entry_id(),
            name=f"Сравнение ({format_rub(self._last_result.input_amount, decimal_sep=self._decimal_sep())})",
            mode=self.tab_id,
            created_at=self._now_timestamp(),
            payload=self.get_payload(),
        )

    def apply_theme(self, theme: dict[str, str], fonts: dict[str, Any] | None = None) -> None:
        super().apply_theme(theme, fonts)
        for entry in self._table_rows_widgets:
            row_bg = theme["primary_soft"] if entry["is_base"] else theme["surface"]
            entry["btn_cell"].configure(bg=row_bg)
            for lbl, fg_key, font_key in entry["labels"]:
                lbl.configure(bg=row_bg, fg=theme[fg_key], font=self._fonts[font_key])
            entry["copy_btn"].apply_theme(theme, self._fonts)
            div = entry["divider"]
            if div is not None:
                div.configure(bg=theme["divider"])
