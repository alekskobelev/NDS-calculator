"""Юнит-тесты форматирования сумм, ставок, буфера обмена и сводок."""

from decimal import Decimal
import unittest

from nds_calc.core import (
    LineItem,
    VAT_PRESETS_BY_CODE,
    calculate_add_vat,
    calculate_advance_vat,
    calculate_estimate,
    calculate_extract_vat,
    calculate_prepayment_vat,
    compare_rates,
    format_clipboard_number,
    format_rate,
    format_rate_legal,
    format_rate_with_suffix,
    format_rub,
    format_summary_advance,
    format_summary_comparison,
    format_summary_estimate,
    format_summary_prepayment,
    format_summary_single,
    get_preset_rate,
)


class TestFormatters(unittest.TestCase):
    def test_format_rub_and_rate(self):
        self.assertEqual(format_rub(Decimal("123456.7")), "123 456,70 ₽")
        self.assertEqual(format_rub(Decimal("123456.7"), decimal_sep="."), "123 456.70 ₽")
        self.assertEqual(format_rub(Decimal("1e30")), "—")
        self.assertEqual(format_rub(None), "—")
        self.assertEqual(format_rate(get_preset_rate("22")), "22")
        self.assertEqual(format_rate(get_preset_rate("exempt")), "Без НДС")
        self.assertEqual(format_rate_with_suffix(get_preset_rate("usn_7")), "7%")
        self.assertEqual(format_rate_with_suffix(get_preset_rate("exempt")), "Без НДС")
        self.assertEqual(format_rate_legal(get_preset_rate("exempt")), "Без налога (НДС)")

    def test_format_clipboard_number(self):
        self.assertEqual(format_clipboard_number(Decimal("100000.5")), "100000,50")
        self.assertEqual(format_clipboard_number(Decimal("100000.5"), use_comma=False), "100000.50")
        self.assertEqual(format_clipboard_number("122 000.00 ₽"), "122000,00")
        self.assertEqual(format_clipboard_number("1,000.50", use_comma=True), "1000,50")
        self.assertEqual(format_clipboard_number("1e30"), "")
        self.assertEqual(format_clipboard_number("—"), "")
        self.assertEqual(format_clipboard_number(None), "")

    def test_summaries_all_modes(self):
        rate22 = get_preset_rate("22")
        single_add = calculate_add_vat(Decimal("100000"), rate22)
        self.assertIn("Итого с НДС: 122 000,00 ₽", format_summary_single(single_add))
        self.assertIn("Итого с НДС: 122 000.00 ₽", format_summary_single(single_add, decimal_sep="."))

        single_ext = calculate_extract_vat(Decimal("100000"), get_preset_rate("exempt"))
        ext_txt = format_summary_single(single_ext)
        self.assertIn("Без налога (НДС)", ext_txt)
        self.assertIn("Итого (Без НДС): 100 000,00 ₽", ext_txt)

        adv = calculate_advance_vat(Decimal("122000"), Decimal("100000"), rate22)
        adv_txt = format_summary_advance(adv)
        self.assertIn("Итого по договору: 244 000,00 ₽", adv_txt)
        self.assertIn("Вычет авансового НДС: 22 000,00 ₽", adv_txt)
        self.assertIn("НДС к доплате при отгрузке: 22 000,00 ₽", adv_txt)

        adv_over = calculate_advance_vat(
            Decimal("122000"),
            Decimal("61000"),
            rate22,
            adv_is_with_vat=True,
            second_is_with_vat=True,
            second_mode="contract_total",
        )
        over_txt = format_summary_advance(adv_over)
        self.assertIn("Незачтённый авансовый НДС: 11 000,00 ₽", over_txt)
        self.assertIn("переплата", over_txt)

        prep = calculate_prepayment_vat(Decimal("500000"), Decimal("30"), rate22)
        self.assertIn("предоплата 30%", format_summary_prepayment(prep))

        est = calculate_estimate(
            [LineItem("Услуга", Decimal("0.0000001"), "шт", Decimal("1000.1234"), rate22)],
            price_precision=4,
        )
        est_txt = format_summary_estimate(est)
        self.assertIn("0,0000001", est_txt)
        self.assertIn("1 000,1234 ₽", est_txt)

        cmp_res = compare_rates(
            Decimal("1000"),
            rates=[VAT_PRESETS_BY_CODE["20"], VAT_PRESETS_BY_CODE["0"], VAT_PRESETS_BY_CODE["exempt"]],
            baseline_rate=VAT_PRESETS_BY_CODE["20"],
        )
        cmp_txt = format_summary_comparison(cmp_res)
        self.assertIn("20% [база]", cmp_txt)
        self.assertIn("ставка 0%", cmp_txt)
        self.assertIn("Без налога (НДС)", cmp_txt)


if __name__ == "__main__":
    unittest.main()
