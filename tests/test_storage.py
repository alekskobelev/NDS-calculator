"""Юнит-тесты JSON-хранилища настроек, истории и шаблонов."""

from pathlib import Path
import tempfile
import unittest

from nds_calc.core import AppSettings, HistoryEntry, TemplateItem
from nds_calc.storage import JsonStore, resolve_data_dir


class TestJsonStore(unittest.TestCase):
    def test_resolve_portable_data_dir_requires_marker_in_dev(self):
        with tempfile.TemporaryDirectory() as tmp:
            app_dir = Path(tmp)
            data_dir = app_dir / "data"
            data_dir.mkdir()
            # В dev-режиме случайная папка data/ не включает portable-режим
            self.assertNotEqual(resolve_data_dir(app_dir), data_dir)

            app_dir2 = Path(tmp) / "portable_marker"
            app_dir2.mkdir()
            (app_dir2 / "portable.json").write_text("{}", encoding="utf-8")
            self.assertEqual(resolve_data_dir(app_dir2), app_dir2 / "data")

    def test_settings_history_and_templates_roundtrip(self):
        with tempfile.TemporaryDirectory() as tmp:
            store = JsonStore(data_dir=Path(tmp), max_history=3)

            settings = AppSettings(
                theme="dark",
                last_rate_code="usn_5",
                clipboard_use_comma=False,
                estimate_price_precision=4,
                decimal_sep=".",
            )
            store.save_settings(settings)
            loaded = store.load_settings()
            self.assertEqual(loaded.theme, "dark")
            self.assertEqual(loaded.last_rate_code, "usn_5")
            self.assertFalse(loaded.clipboard_use_comma)
            self.assertEqual(loaded.estimate_price_precision, 4)
            self.assertEqual(loaded.decimal_sep, ".")

            for i in range(5):
                store.add_history_entry(
                    HistoryEntry(
                        id=f"id-{i}",
                        timestamp=f"2026-12-14T10:0{i}:00",
                        mode="add",
                        title=f"Расчёт {i}",
                        rate_label="22%",
                        summary_text=f"sum {i}",
                        payload={"amount": i},
                    )
                )
            history = store.load_history()
            self.assertEqual([h.id for h in history], ["id-4", "id-3", "id-2"])

            remaining = store.delete_history_entry("id-3")
            self.assertEqual([h.id for h in remaining], ["id-4", "id-2"])

            store.clear_history()
            self.assertEqual(store.load_history(), [])

            tpl = TemplateItem(
                id="tpl-1",
                name="Аванс 30%",
                mode="prepayment",
                created_at="2026-12-14T10:00:00",
                payload={"percent": "30"},
            )
            store.save_template(tpl)
            self.assertEqual(len(store.load_templates()), 1)
            store.delete_template("tpl-1")
            self.assertEqual(store.load_templates(), [])

    def test_resilient_to_corrupt_json_and_type_coercion(self):
        with tempfile.TemporaryDirectory() as tmp:
            data_dir = Path(tmp)
            store = JsonStore(data_dir=data_dir)

            # Битые типы и строковый bool "false"
            store.settings_path.write_text(
                '{"schema_version": 1, "theme": "neon", "clipboard_use_comma": "false", '
                '"estimate_price_precision": "4", "decimal_sep": ";"}',
                encoding="utf-8",
            )
            coerced = store.load_settings()
            self.assertEqual(coerced.theme, "system")
            self.assertFalse(coerced.clipboard_use_comma)
            self.assertEqual(coerced.estimate_price_precision, 4)
            self.assertEqual(coerced.decimal_sep, ",")

            # Два последовательных битых settings.json -> два бэкапа без перезаписи
            store.settings_path.write_text('{"schema_version": "abc"}', encoding="utf-8")
            s1 = store.load_settings()
            self.assertEqual(s1.schema_version, 1)

            store.settings_path.write_text("[]", encoding="utf-8")
            s2 = store.load_settings()
            self.assertEqual(s2.last_rate_code, "22")
            backups = list(data_dir.glob("settings.corrupt.*.json"))
            self.assertEqual(len(backups), 2)

            store.history_path.write_text('{"wrong_type": true}', encoding="utf-8")
            self.assertEqual(store.load_history(), [])
            self.assertEqual(len(list(data_dir.glob("history.corrupt.*.json"))), 1)


if __name__ == "__main__":
    unittest.main()
