"""Регрессионные UI-тесты приложения NDSProApp (скрытое окно tk.Tk + временный JsonStore)."""

from decimal import Decimal
from pathlib import Path
import tempfile
import tkinter as tk
import unittest
from unittest.mock import patch

from nds_calc.core import AppSettings, HistoryEntry
from nds_calc.storage import JsonStore
from nds_calc.ui.app import NDSProApp
from nds_calc.ui.theme import THEMES
from nds_calc.ui.widgets import ScrollableFrame


class TestUIRegression(unittest.TestCase):
    def _create_app(
        self, tmp_dir: Path, settings: AppSettings | None = None
    ) -> tuple[NDSProApp, JsonStore]:
        store = JsonStore(data_dir=tmp_dir)
        if settings is not None:
            store.save_settings(settings)
        app = NDSProApp(store=store)
        app.withdraw()
        app.update_idletasks()
        return app, store

    def test_c1_startup_with_custom_rate_variants(self):
        for rate_code in ("custom", "custom_5.555"):
            with self.subTest(rate_code=rate_code):
                with tempfile.TemporaryDirectory() as tmp:
                    settings = AppSettings(
                        last_rate_code=rate_code,
                        custom_rate_percent="5.555",
                        last_tab="add",
                    )
                    app, _ = self._create_app(Path(tmp), settings)
                    try:
                        vat_rate = app.get_current_vat_rate()
                        self.assertIsNotNone(vat_rate)
                        assert vat_rate is not None
                        self.assertEqual(vat_rate.percent, Decimal("5.555"))
                        self.assertIn("5.555%", app.lbl_header_rate.cget("text"))
                    finally:
                        app.destroy()

    def test_h2_scrollable_frame_no_mousewheel_binding_leak(self):
        with tempfile.TemporaryDirectory() as tmp:
            app, _ = self._create_app(Path(tmp))
            try:
                sf = ScrollableFrame(app)
                sf.pack()
                app.update_idletasks()
                top = sf.winfo_toplevel()
                initial_wheel = top.bind("<MouseWheel>")
                for _ in range(10):
                    sf.event_generate("<Enter>")
                    sf.event_generate("<Leave>")
                    app.update_idletasks()
                self.assertEqual(top.bind("<MouseWheel>"), initial_wheel)
                sf.destroy()
            finally:
                app.destroy()

    def test_h3_export_cancel_does_not_record_history(self):
        with tempfile.TemporaryDirectory() as tmp:
            app, store = self._create_app(Path(tmp))
            try:
                with patch("nds_calc.ui.app.filedialog.asksaveasfilename", return_value=""):
                    app.add_tab.export_excel()
                self.assertEqual(store.load_history(), [])

                target_xlsx = Path(tmp) / "saved.xlsx"
                with patch(
                    "nds_calc.ui.app.filedialog.asksaveasfilename",
                    return_value=str(target_xlsx),
                ):
                    app.add_tab.export_excel()
                self.assertTrue(target_xlsx.exists())
                self.assertEqual(len(store.load_history()), 1)
            finally:
                app.destroy()

    def test_h5_h6_estimate_load_payload_and_tsv_paste(self):
        with tempfile.TemporaryDirectory() as tmp:
            app, _ = self._create_app(Path(tmp))
            try:
                est = app.estimate_tab
                app.select_tab("estimate", focus=False)

                # TSV-вставка заменяет 2 нетронутые демо-строки и читает 6-ю колонку ставки
                tsv = (
                    "Наименование\tКол-во\tЕд.\tЦена\tРежим\tСтавка\n"
                    "Сервер\t2\tшт\t10000\tС НДС\t7% (УСН)\n"
                    "Лицензия\t1\tшт\t5000\tбез НДС\tБез НДС\n"
                )
                app.clipboard_clear()
                app.clipboard_append(tsv)
                app.update_idletasks()
                est._paste_tsv()
                self.assertEqual(len(est._rows), 2)
                self.assertEqual(est._rows[0].name_entry.get(), "Сервер")
                self.assertEqual(est._rows[0].rate_code, "usn_7")
                self.assertTrue(est._rows[0].price_is_with_vat)
                self.assertEqual(est._rows[1].rate_code, "exempt")

                payload = est.get_payload()
                self.assertIn("rate_code", payload)

                # H5/H6: невалидный price_precision и битый items не роняют и не стирают таблицу
                est.load_payload({"price_precision": "bad", "items": "not-a-list"})
                self.assertEqual(len(est._rows), 2)
                self.assertEqual(est._rows[0].name_entry.get(), "Сервер")

                # Esc не очищает смету
                app.event_generate("<Escape>")
                app.update_idletasks()
                self.assertEqual(len(est._rows), 2)
            finally:
                app.destroy()

    def test_h9_a5_compare_sync_and_negative_rules(self):
        with tempfile.TemporaryDirectory() as tmp:
            app, _ = self._create_app(Path(tmp))
            try:
                # По умолчанию база сравнения — 22%
                self.assertEqual(app.compare_tab.toggle_baseline.get(), "22")

                # Синхронизация CompareTab -> RateSelector
                app.select_tab("compare", focus=False)
                app.compare_tab.toggle_baseline.set("usn_5", notify=True)
                self.assertEqual(app.rate_selector.get_selection()[2], "usn_5")

                # Синхронизация RateSelector -> CompareTab
                app.rate_selector.select_rate("10", notify=True)
                self.assertEqual(app.compare_tab.toggle_baseline.get(), "10")

                # Отрицательные суммы разрешены в Add / Extract / Compare
                app.add_tab.entry_base.set("-1000")
                app.add_tab.recalculate()
                self.assertIsNotNone(app.add_tab.row_total.value)
                self.assertLess(app.add_tab.row_total.value, Decimal("0"))

                app.extract_tab.entry_total.set("-1100")
                app.extract_tab.recalculate()
                self.assertIsNotNone(app.extract_tab.row_base.value)
                self.assertLess(app.extract_tab.row_base.value, Decimal("0"))

                app.compare_tab.entry_amount.set("-1000")
                app.compare_tab.recalculate()
                self.assertIsNotNone(app.compare_tab._last_result)

                # Отрицательные суммы запрещены в Advance / Prepayment
                app.advance_tab.entry_adv.set("-500")
                app.advance_tab.recalculate()
                self.assertIsNone(app.advance_tab._last_result)
                self.assertTrue(bool(app.advance_tab.error_label.cget("text")))

                app.prepayment_tab.entry_cost.set("-500")
                app.prepayment_tab.recalculate()
                self.assertIsNone(app.prepayment_tab._last_result)
                self.assertTrue(bool(app.prepayment_tab.error_label.cget("text")))
            finally:
                app.destroy()

    def test_a3_decimal_sep_toggle_and_3way_theme_preserving_error_color(self):
        with tempfile.TemporaryDirectory() as tmp:
            app, store = self._create_app(Path(tmp))
            try:
                # Изначально разделитель ',' и денежные поля ввода отформатированы с пробелами и ,00
                self.assertIn(",", app.add_tab.row_total.value_label.cget("text"))
                self.assertEqual(app.advance_tab.entry_adv.get(), "122 000,00")
                self.assertEqual(app.advance_tab.entry_second.get(), "100 000,00")
                self.assertEqual(app.prepayment_tab.entry_prep_val.get(), "30")

                # Ввод с точкой в режиме ',' нормализуется к запятой и пробелам разрядов
                app.prepayment_tab.entry_cost.set("123000.00")
                self.assertEqual(app.prepayment_tab.entry_cost.get(), "123 000,00")

                # Переключение на '.' синхронизирует и результаты, и поля ввода
                app.toggle_clipboard_comma()
                self.assertEqual(app.get_decimal_sep(), ".")
                self.assertIn(".", app.add_tab.row_total.value_label.cget("text"))
                self.assertEqual(app.advance_tab.entry_adv.get(), "122 000.00")
                self.assertEqual(app.prepayment_tab.entry_cost.get(), "123 000.00")
                self.assertEqual(store.load_settings().decimal_sep, ".")

                # Ошибочная строка в EstimateTab сохраняет danger при смене темы
                app.select_tab("estimate", focus=False)
                app.estimate_tab._rows[0].price_entry.set("invalid")
                app.estimate_tab.recalculate()
                self.assertTrue(app.estimate_tab._rows[0].has_error)

                # 3-позиционная тема: light -> dark -> system (или полный цикл)
                app.apply_theme("light")
                self.assertEqual(app._theme_mode, "light")
                app.toggle_theme()
                self.assertEqual(app._theme_mode, "dark")
                self.assertEqual(
                    app.estimate_tab._rows[0].total_label.cget("fg"),
                    THEMES["dark"]["danger"],
                )
                app.toggle_theme()
                self.assertEqual(app._theme_mode, "system")
                app.toggle_theme()
                self.assertEqual(app._theme_mode, "light")
                self.assertEqual(
                    app.estimate_tab._rows[0].total_label.cget("fg"),
                    THEMES["light"]["danger"],
                )
            finally:
                app.destroy()

    def test_history_tab_buttons_order_delete_and_oserror_handling(self):
        with tempfile.TemporaryDirectory() as tmp:
            app, store = self._create_app(Path(tmp))
            try:
                store.add_history_entry(
                    HistoryEntry(
                        id="h1",
                        timestamp="2026-12-25 10:00",
                        mode="add",
                        title="Тест 1",
                        rate_label="22%",
                        summary_text="Сводка 1",
                        payload={"amount": "1000", "rate_code": "22"},
                    )
                )
                app.select_tab("history", focus=False)
                htab = app.history_tab

                # Переключение Журнал <-> Шаблоны сохраняет порядок колонок (Обновить < Очистить)
                htab.toggle_section.set("templates", notify=True)
                htab.toggle_section.set("history", notify=True)
                col_refresh = int(htab.btn_refresh.grid_info()["column"])
                col_clear = int(htab.btn_clear_all.grid_info()["column"])
                self.assertLess(col_refresh, col_clear)

                # Удаление отдельной записи
                htab._delete_history_entry("h1")
                self.assertEqual(store.load_history(), [])

                # Обработка OSError при чтении store
                with patch.object(store, "load_history", side_effect=OSError("disk locked")):
                    htab.refresh(reload=True)
                self.assertIn("Ошибка", app.lbl_status.cget("text"))
            finally:
                app.destroy()


if __name__ == "__main__":
    unittest.main()
