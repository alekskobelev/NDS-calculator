"""Юнит-тесты математического ядра НДС."""

from decimal import Decimal
import unittest

from nds_calc.core import (
    MAX_ABS_AMOUNT,
    MAX_TSV_ROWS,
    LineItem,
    VAT_PRESETS,
    VAT_PRESETS_BY_CODE,
    calculate_add_vat,
    calculate_advance_vat,
    calculate_estimate,
    calculate_extract_vat,
    calculate_prepayment_vat,
    compare_rates,
    format_calculated_rate,
    format_decimal_plain,
    get_preset_rate,
    make_custom_vat_rate,
    parse_decimal,
    parse_estimate_tsv,
    round_kopecks,
)


class TestMathCore(unittest.TestCase):
    def test_round_kopecks_half_up_negative_zero_and_limits(self):
        self.assertEqual(round_kopecks(Decimal("10.005")), Decimal("10.01"))
        self.assertEqual(round_kopecks(Decimal("10.004")), Decimal("10.00"))
        self.assertEqual(round_kopecks(Decimal("-0.001")), Decimal("0.00"))
        self.assertFalse(round_kopecks(Decimal("-0.001")).is_signed())

        with self.assertRaises(ValueError):
            round_kopecks(Decimal("1e30"))
        with self.assertRaises(ValueError):
            round_kopecks(Decimal("NaN"))
        with self.assertRaises(ValueError):
            round_kopecks(MAX_ABS_AMOUNT + Decimal("1"))

    def test_parse_decimal_dirty_inputs_and_safety(self):
        self.assertEqual(parse_decimal("100 000,50 ₽"), Decimal("100000.50"))
        self.assertEqual(parse_decimal("100\u00a0000\u202f250,75 руб."), Decimal("100000250.75"))
        self.assertEqual(parse_decimal("50'000.25 RUB"), Decimal("50000.25"))
        self.assertEqual(parse_decimal("1,234,567.89"), Decimal("1234567.89"))
        self.assertEqual(parse_decimal("1.234.567,89 р."), Decimal("1234567.89"))
        self.assertEqual(parse_decimal("1,234,567"), Decimal("1234567"))
        self.assertEqual(parse_decimal("1.234.567"), Decimal("1234567"))
        self.assertEqual(parse_decimal("1,000"), Decimal("1.000"))
        self.assertEqual(parse_decimal("-250,50", allow_negative=True), Decimal("-250.50"))
        self.assertEqual(parse_decimal("   ", default=Decimal("0")), Decimal("0"))

        for bad in (
            "100 р. 50",
            "100пар",
            "1.2.3",
            "1,2,3",
            "1e30",
            "NaN",
            "Infinity",
            "sNaN",
            "₽",
        ):
            with self.subTest(bad=bad):
                with self.assertRaises(ValueError):
                    parse_decimal(bad, default=None)

        with self.assertRaises(ValueError):
            parse_decimal("   ", default=None)
        with self.assertRaises(ValueError):
            parse_decimal(True)  # type: ignore[arg-type]
        with self.assertRaises(ValueError):
            parse_decimal("-100", allow_negative=False)

    def test_vat_presets_custom_rate_and_helpers(self):
        codes = [r.code for r in VAT_PRESETS]
        self.assertEqual(codes, ["22", "20", "10", "usn_7", "usn_5", "0", "exempt"])
        self.assertTrue(get_preset_rate("exempt").is_exempt)
        self.assertFalse(get_preset_rate("0").is_exempt)
        self.assertEqual(get_preset_rate("usn_5").rate, Decimal("0.05"))
        self.assertEqual(get_preset_rate("usn_7").rate, Decimal("0.07"))

        custom = make_custom_vat_rate("15,5")
        self.assertEqual(custom.percent, Decimal("15.5"))
        self.assertEqual(custom.rate, Decimal("0.155"))
        self.assertEqual(custom.label, "15.5%")

        precise = make_custom_vat_rate("5.555")
        self.assertEqual(precise.code, "custom_5.555")
        self.assertEqual(precise.label, "5.555%")
        self.assertEqual(format_calculated_rate(precise), "5.555/105.555")
        self.assertEqual(format_calculated_rate(get_preset_rate("22")), "22/122")
        self.assertEqual(format_calculated_rate(get_preset_rate("usn_7")), "7/107")
        self.assertEqual(format_calculated_rate(get_preset_rate("0")), "0%")
        self.assertEqual(format_calculated_rate(get_preset_rate("exempt")), "Без НДС")
        self.assertEqual(format_decimal_plain(Decimal("1E-7")), "0.0000001")

        self.assertEqual(make_custom_vat_rate("0").rate, Decimal("0"))
        self.assertEqual(make_custom_vat_rate("100").rate, Decimal("1"))
        for invalid in ("-1", "100.01", "", True):
            with self.assertRaises(ValueError):
                make_custom_vat_rate(invalid)  # type: ignore[arg-type]

    def test_add_and_extract_vat_all_rf_rates(self):
        for rate in VAT_PRESETS:
            add_res = calculate_add_vat(Decimal("100000"), rate)
            self.assertEqual(add_res.base + add_res.vat, add_res.total)

            ext_res = calculate_extract_vat(add_res.total, rate)
            self.assertEqual(ext_res.base + ext_res.vat, ext_res.total)
            self.assertEqual(ext_res.total, add_res.total)

        usn5 = calculate_add_vat(Decimal("100000"), get_preset_rate("usn_5"))
        self.assertEqual(usn5.vat, Decimal("5000.00"))
        self.assertEqual(usn5.total, Decimal("105000.00"))

        usn7_ext = calculate_extract_vat(Decimal("107000"), get_preset_rate("usn_7"))
        self.assertEqual(usn7_ext.vat, Decimal("7000.00"))
        self.assertEqual(usn7_ext.base, Decimal("100000.00"))

        exempt = calculate_add_vat(Decimal("100000"), get_preset_rate("exempt"))
        self.assertEqual(exempt.vat, Decimal("0.00"))
        self.assertEqual(exempt.total, Decimal("100000.00"))

    def test_advance_vat_modes_overpayment_and_flag_matrix(self):
        rate22 = get_preset_rate("22")
        for adv_with_vat in (True, False):
            for second_with_vat in (True, False):
                for second_mode in ("rest", "contract_total"):
                    res = calculate_advance_vat(
                        Decimal("122000"),
                        Decimal("244000"),
                        rate22,
                        adv_is_with_vat=adv_with_vat,
                        second_is_with_vat=second_with_vat,
                        second_mode=second_mode,  # type: ignore[arg-type]
                    )
                    self.assertEqual(res.adv_base + res.adv_vat, res.adv_total)
                    self.assertEqual(res.contract_base + res.contract_vat, res.contract_total)
                    self.assertEqual(res.adv_vat_deduction + res.uncredited_adv_vat, res.adv_vat)

        # Аванс = 0
        res_zero = calculate_advance_vat(Decimal("0"), Decimal("100000"), rate22)
        self.assertEqual(res_zero.adv_vat, Decimal("0.00"))
        self.assertEqual(res_zero.adv_vat_deduction, Decimal("0.00"))
        self.assertEqual(res_zero.uncredited_adv_vat, Decimal("0.00"))
        self.assertEqual(res_zero.net_vat_payable, Decimal("22000.00"))
        self.assertFalse(res_zero.is_overpaid)

        # Аванс > договора: вычет ограничен НДС по договору + незачтённый авансовый НДС + переплата
        res_over = calculate_advance_vat(
            Decimal("122000"),
            Decimal("61000"),
            rate22,
            adv_is_with_vat=True,
            second_is_with_vat=True,
            second_mode="contract_total",
        )
        self.assertEqual(res_over.adv_vat_deduction, Decimal("11000.00"))
        self.assertEqual(res_over.uncredited_adv_vat, Decimal("11000.00"))
        self.assertEqual(res_over.net_vat_payable, Decimal("0.00"))
        self.assertEqual(res_over.total_vat, Decimal("22000.00"))
        self.assertTrue(res_over.is_overpaid)
        self.assertEqual(res_over.rest_total, Decimal("-61000.00"))

        # 0% и Без НДС
        for zero_rate in (get_preset_rate("0"), get_preset_rate("exempt")):
            rz = calculate_advance_vat(Decimal("50000"), Decimal("100000"), zero_rate)
            self.assertEqual(rz.total_vat, Decimal("0.00"))
            self.assertEqual(rz.uncredited_adv_vat, Decimal("0.00"))

    def test_prepayment_vat_kopeck_convergence_and_edge_cases(self):
        rate20 = get_preset_rate("20")
        for contract_with_vat in (False, True):
            for mode, val in (
                ("percent", Decimal("0")),
                ("percent", Decimal("33.33")),
                ("percent", Decimal("100")),
                ("fixed_without_vat", Decimal("100.01")),
                ("fixed_with_vat", Decimal("120.01")),
            ):
                res = calculate_prepayment_vat(
                    Decimal("1000.03"),
                    val,
                    rate20,
                    contract_is_with_vat=contract_with_vat,
                    prepayment_mode=mode,  # type: ignore[arg-type]
                )
                self.assertEqual(res.prep_base + res.post_base, res.total_base)
                self.assertEqual(res.prep_vat + res.post_vat, res.total_vat)
                self.assertEqual(res.prep_total + res.post_total, res.total_with_vat)
                self.assertEqual(res.total_base + res.total_vat, res.total_with_vat)
                self.assertGreaterEqual(res.post_base, Decimal("0.00"))
                self.assertGreaterEqual(res.post_vat, Decimal("0.00"))
                self.assertGreaterEqual(res.post_total, Decimal("0.00"))

        # Краевой кейс: contract_is_with_vat=True + fixed_without_vat при ставке 50% на 1.00
        edge = calculate_prepayment_vat(
            Decimal("1.00"),
            Decimal("0.67"),
            Decimal("0.50"),
            contract_is_with_vat=True,
            prepayment_mode="fixed_without_vat",
        )
        self.assertGreaterEqual(edge.post_base, Decimal("0.00"))
        self.assertGreaterEqual(edge.post_vat, Decimal("0.00"))
        self.assertGreaterEqual(edge.post_total, Decimal("0.00"))
        self.assertEqual(edge.prep_total + edge.post_total, edge.total_with_vat)

        with self.assertRaises(ValueError):
            calculate_prepayment_vat(Decimal("1000"), Decimal("105"), rate20)
        with self.assertRaises(ValueError):
            calculate_prepayment_vat(
                Decimal("1000"), Decimal("1001"), rate20, prepayment_mode="fixed_without_vat"
            )
        with self.assertRaises(ValueError):
            calculate_prepayment_vat(
                Decimal("1000"), Decimal("1201"), rate20, prepayment_mode="fixed_with_vat"
            )

    def test_estimate_precision_empty_mixed_and_rounding_diff(self):
        # Пустая смета
        empty_res = calculate_estimate([])
        self.assertEqual(empty_res.price_precision, 2)
        self.assertEqual(empty_res.total_with_vat, Decimal("0.00"))
        self.assertEqual(empty_res.rounding_diff_vat, Decimal("0.00"))

        rate22 = get_preset_rate("22")
        rate0 = get_preset_rate("0")
        rate_exempt = get_preset_rate("exempt")
        items = [
            LineItem("Товар А", Decimal("1"), "шт", Decimal("10.0200"), rate22, False),
            LineItem("Товар Б", Decimal("1"), "шт", Decimal("10.0200"), rate22, False),
            LineItem("Товар В", Decimal("1"), "шт", Decimal("10.0200"), rate22, False),
            LineItem("Ноль и дробь", Decimal("0.333"), "кг", Decimal("100.1234"), rate0, True),
            LineItem("Нулевое кол-во", Decimal("0"), "шт", Decimal("500"), rate22, True),
            LineItem("Услуга без НДС", Decimal("2"), "ч", Decimal("50.1234"), rate_exempt, False),
        ]

        res_line = calculate_estimate(items, rounding_mode="per_line", price_precision=4)
        self.assertEqual(res_line.items[5].effective_price, Decimal("50.1234"))
        self.assertEqual(res_line.per_line_total_vat, Decimal("6.60"))
        self.assertEqual(res_line.per_rate_group_total_vat, Decimal("6.61"))
        self.assertEqual(res_line.rounding_diff_vat, Decimal("0.01"))
        self.assertEqual(res_line.total_vat, Decimal("6.60"))

        res_grp = calculate_estimate(items, rounding_mode="per_rate_group", price_precision=4)
        self.assertEqual(res_grp.total_vat, Decimal("6.61"))
        self.assertEqual(res_grp.total_base + res_grp.total_vat, res_grp.total_with_vat)

        # Дефолтная точность 2 знака
        res_p2 = calculate_estimate([LineItem("Т", Decimal("1"), "шт", Decimal("10.126"), rate22)])
        self.assertEqual(res_p2.price_precision, 2)
        self.assertEqual(res_p2.items[0].effective_price, Decimal("10.13"))

    def test_compare_rates_dedup_and_baseline_inclusion(self):
        custom20 = make_custom_vat_rate("20")
        res = compare_rates(
            Decimal("122000"),
            is_with_vat=True,
            rates=[VAT_PRESETS_BY_CODE["22"], VAT_PRESETS_BY_CODE["20"], custom20, VAT_PRESETS_BY_CODE["0"]],
            baseline_rate=VAT_PRESETS_BY_CODE["exempt"],
        )
        # custom20 дедуплицируется с 20%, а отсутствующий exempt добавляется
        self.assertEqual(len(res.rows), 4)
        self.assertTrue(any(r.is_baseline and r.vat_rate.is_exempt for r in res.rows))
        exempt_row = next(r for r in res.rows if r.is_baseline)
        self.assertIsNone(exempt_row.delta_vat_pct)

    def test_parse_estimate_tsv_cases(self):
        self.assertEqual(parse_estimate_tsv(""), [])
        self.assertEqual(parse_estimate_tsv("   \n  "), [])

        tsv = (
            "№\tНаименование\tКол-во\tЕд.\tЦена\tРежим цены\tСтавка НДС\n"
            "1\tСервер\t2\tшт\t150000.1234\tС НДС\t7% (УСН)\t300000\n"
            "Консультация; настройка\n"
            "Кабель\tм\t450\n"
            "Ошибка цены\t2\tшт\tabc\n"
            "ИТОГО\t\t\t\t\t\t\t300000\n"
        )
        rows = parse_estimate_tsv(tsv)
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[0]["name"], "Сервер")
        self.assertEqual(rows[0]["qty"], "2")
        self.assertEqual(rows[0]["price"], "150000.1234")
        self.assertTrue(rows[0]["price_is_with_vat"])
        self.assertEqual(rows[0]["rate_code"], "usn_7")
        self.assertIsNone(rows[0]["error"])

        self.assertEqual(rows[1]["name"], "Консультация; настройка")
        self.assertEqual(rows[1]["price"], "")

        self.assertEqual(rows[2]["unit"], "м")
        self.assertEqual(rows[2]["price"], "450")

        self.assertEqual(rows[3]["price"], "abc")
        self.assertIsNotNone(rows[3]["error"])

        too_many = "\n".join(f"Товар {i}\t1\tшт\t100" for i in range(MAX_TSV_ROWS + 1))
        with self.assertRaises(ValueError):
            parse_estimate_tsv(too_many)


if __name__ == "__main__":
    unittest.main()
