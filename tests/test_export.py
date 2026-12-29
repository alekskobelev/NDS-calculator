"""Юнит-тесты экспорта в Excel (.xlsx) и CSV."""

from decimal import Decimal
from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook

from nds_calc.core import (
    LineItem,
    RateComparisonResult,
    RateComparisonRow,
    VAT_PRESETS_BY_CODE,
    calculate_add_vat,
    calculate_advance_vat,
    calculate_estimate,
    calculate_extract_vat,
    calculate_prepayment_vat,
    compare_rates,
    get_preset_rate,
)
from nds_calc.export import (
    MONEY_FORMAT,
    export_advance_workbook,
    export_comparison_csv,
    export_comparison_workbook,
    export_estimate_csv,
    export_estimate_workbook,
    export_prepayment_workbook,
    export_single_vat_workbook,
    make_csv_filename,
    sanitize_filename,
    save_workbook,
)


class TestExporters(unittest.TestCase):
    def test_single_vat_excel_formulas_and_exempt_vs_zero(self):
        res_22 = calculate_add_vat(Decimal("100000"), get_preset_rate("22"))
        wb, filename = export_single_vat_workbook(res_22, include_timestamp=False)
        ws = wb.active
        self.assertEqual(filename, "Расчет_начисление_НДС_22%.xlsx")
        self.assertEqual(Decimal(str(ws["D1"].value)), Decimal("0.22"))
        self.assertEqual(ws["B2"].value, Decimal("100000.00"))
        self.assertEqual(ws["B3"].value, "=ROUND(B2*$D$1, 2)")
        self.assertEqual(ws["B4"].value, "=B2+B3")
        self.assertEqual(ws["B4"].number_format, MONEY_FORMAT)
        self.assertNotEqual(ws.column_dimensions["B"].width, 25)
        self.assertLessEqual(ws.column_dimensions["B"].width, 255)

        res_0 = calculate_extract_vat(Decimal("10000"), get_preset_rate("0"))
        wb0, _ = export_single_vat_workbook(res_0, include_timestamp=False)
        self.assertEqual(wb0.active["D1"].value, Decimal("0"))
        self.assertEqual(wb0.active["B3"].value, "=ROUND(B2*($D$1/(1+$D$1)), 2)")

        res_exempt = calculate_extract_vat(Decimal("10000"), get_preset_rate("exempt"))
        wb_ex, _ = export_single_vat_workbook(res_exempt, include_timestamp=False)
        self.assertEqual(wb_ex.active["D1"].value, "Без НДС")
        self.assertEqual(wb_ex.active["A3"].value, "Без налога (НДС)")
        self.assertEqual(wb_ex.active["B3"].value, Decimal("0.00"))

    def test_advance_overpayment_and_prepayment_excel(self):
        rate22 = get_preset_rate("22")
        adv = calculate_advance_vat(
            Decimal("122000"),
            Decimal("61000"),
            rate22,
            adv_is_with_vat=True,
            second_is_with_vat=True,
            second_mode="contract_total",
        )
        wb_adv, fname_adv = export_advance_workbook(adv, include_timestamp=False)
        self.assertEqual(fname_adv, "Расчет_аванс_и_отгрузка_22%.xlsx")
        col_a = [str(wb_adv.active.cell(r, 1).value) for r in range(1, wb_adv.active.max_row + 1)]
        col_b = [wb_adv.active.cell(r, 2).value for r in range(1, wb_adv.active.max_row + 1)]
        self.assertIn("Незачтённый авансовый НДС", col_a)
        self.assertIn("Статус расчётов", col_a)
        self.assertTrue(any(isinstance(v, str) and v.startswith("=IF(AND(") for v in col_b))

        prep = calculate_prepayment_vat(
            Decimal("500000"),
            Decimal("30"),
            rate22,
            contract_is_with_vat=True,
            prepayment_mode="percent",
        )
        wb_prep, _ = export_prepayment_workbook(prep, include_timestamp=False)
        ws_prep = wb_prep.active
        self.assertEqual(ws_prep["B2"].value, Decimal("500000.00"))
        self.assertEqual(Decimal(str(ws_prep["D2"].value)), Decimal("0.30"))

        with tempfile.TemporaryDirectory() as tmp:
            saved = save_workbook(wb_prep, Path(tmp) / "prep.xlsx")
            self.assertTrue(saved.exists())
            reopened = load_workbook(saved, data_only=False)
            self.assertEqual(reopened.active["B2"].value, 500000)

    def test_estimate_excel_formula_injection_sumifs_and_csv(self):
        items = [
            LineItem("=SUM(A1:A2)", Decimal("1"), "+шт", Decimal("10.0200"), get_preset_rate("22"), False),
            LineItem("@cmd", Decimal("1"), "шт", Decimal("10.0200"), get_preset_rate("22"), False),
            LineItem("Товар 3", Decimal("1"), "шт", Decimal("10.0200"), get_preset_rate("22"), False),
            LineItem("Микро", Decimal("0.0000001"), "кг", Decimal("50000"), get_preset_rate("exempt"), True),
        ]
        est = calculate_estimate(items, rounding_mode="per_rate_group", price_precision=4)
        wb, _ = export_estimate_workbook(est, include_timestamp=False)
        ws = wb.active

        # C2: принудительно текстовый тип для опасных строк
        self.assertEqual(ws["B2"].data_type, "s")
        self.assertEqual(ws["B2"].value, "=SUM(A1:A2)")
        self.assertEqual(ws["D2"].data_type, "s")
        self.assertEqual(ws["D2"].value, "+шт")
        self.assertEqual(ws["B3"].data_type, "s")
        self.assertEqual(ws["B3"].value, "@cmd")

        self.assertEqual(ws["H2"].value, "=ROUND(C2*E2, 2)")
        self.assertEqual(ws["I2"].value, "=IF(ISNUMBER(G2), ROUND(H2*G2, 2), 0)")
        self.assertEqual(ws["G5"].value, "Без НДС")
        self.assertEqual(ws["I5"].value, Decimal("0.00"))
        self.assertEqual(ws["J6"].value, "=SUM(J2:J5)")

        all_cells = [
            str(ws.cell(r, c).value)
            for r in range(1, ws.max_row + 1)
            for c in range(1, ws.max_column + 1)
            if ws.cell(r, c).value is not None
        ]
        self.assertTrue(any("SUMIFS(" in v for v in all_cells))
        self.assertTrue(any("Итого по группам ставок" in v for v in all_cells))
        self.assertTrue(any("Копеечная корректировка" in v for v in all_cells))

        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = save_workbook(wb, Path(tmp) / "estimate.xlsx")
            reopened = load_workbook(xlsx_path, data_only=False)
            self.assertEqual(reopened.active["B2"].data_type, "s")
            self.assertEqual(reopened.active["B2"].value, "=SUM(A1:A2)")

            csv_path = export_estimate_csv(est, Path(tmp) / "estimate.csv")
            raw = csv_path.read_bytes()
            self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
            text = raw.decode("utf-8-sig")
            self.assertIn(";", text)
            self.assertIn("'=SUM(A1:A2)", text)
            self.assertIn("'+шт", text)
            self.assertIn("'@cmd", text)
            self.assertIn("0,0000001", text)
            self.assertIn("10,0200", text)
            self.assertIn("Без НДС", text)
            self.assertIn("ИТОГО (по группам ставок)", text)

    def test_comparison_excel_csv_and_filename_sanitization(self):
        self.assertEqual(sanitize_filename('a<b>c:d/e\\f?g*h"i|j'), "a_b_c_d_e_f_g_h_i_j")
        self.assertTrue(make_csv_filename("Смета: №1", include_timestamp=False).endswith(".csv"))

        cmp_res = compare_rates(
            Decimal("100000"),
            is_with_vat=False,
            rates=[VAT_PRESETS_BY_CODE["20"], VAT_PRESETS_BY_CODE["22"], VAT_PRESETS_BY_CODE["0"], VAT_PRESETS_BY_CODE["exempt"]],
            baseline_rate=VAT_PRESETS_BY_CODE["20"],
        )
        wb, _ = export_comparison_workbook(cmp_res, include_timestamp=False)
        ws = wb.active
        self.assertEqual(ws["B1"].value, Decimal("100000.00"))
        self.assertEqual(ws["F5"].value, "=D5-$D$4")
        self.assertEqual(ws["D7"].value, Decimal("0.00"))

        # Отсутствие baseline_rate должно бросать ValueError
        bad_cmp = RateComparisonResult(
            input_amount=Decimal("1000"),
            is_with_vat=False,
            baseline_rate=VAT_PRESETS_BY_CODE["22"],
            rows=(
                RateComparisonRow(
                    VAT_PRESETS_BY_CODE["20"],
                    Decimal("1000"),
                    Decimal("200"),
                    Decimal("1200"),
                    Decimal("0"),
                    Decimal("0"),
                    Decimal("0"),
                    Decimal("0"),
                    Decimal("0"),
                    is_baseline=False,
                ),
            ),
        )
        with self.assertRaises(ValueError):
            export_comparison_workbook(bad_cmp, include_timestamp=False)

        with tempfile.TemporaryDirectory() as tmp:
            csv_path = export_comparison_csv(cmp_res, Path(tmp) / "compare.csv")
            text = csv_path.read_text(encoding="utf-8-sig")
            self.assertIn("22%", text)
            self.assertIn("0,00%", text)
            self.assertIn("Без НДС", text)
            self.assertIn("2000,00", text)


if __name__ == "__main__":
    unittest.main()
