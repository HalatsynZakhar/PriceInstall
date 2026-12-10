from __future__ import annotations

import io
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook

from horoshop_prices import (
    ArticleMappings, CatalogIndex, Credentials, FieldChange, HoroshopClient, PricePlan, PriceRow, WholesaleChange,
    build_excel_template, build_failed_excel, build_mappings_excel, build_report_excel, extract_clusters,
    leading_zeros_count, load_article_mappings, load_settings, normalize_article_code,
    parse_article_mappings, parse_excel_prices, plan_prices, save_article_mappings,
)


class HoroshopPricesTests(unittest.TestCase):
    def settings(self):
        with tempfile.TemporaryDirectory() as directory:
            config = Path(directory) / "config.json"
            config.write_text('{"horoshop":{"domain":"https://shop.test"},"wholesale_defaults":{"recalculate_from_rrc":true,"rules":[{"tier":1,"minimal_threshold":2,"discount_percent":10},{"tier":2,"minimal_threshold":5,"discount_percent":15},{"tier":3,"minimal_threshold":10,"discount_percent":25}]}}', encoding="utf-8")
            return load_settings(config)

    def excel(self, headers, rows):
        workbook = Workbook()
        workbook.active.append(headers)
        for row in rows:
            workbook.active.append(row)
        output = io.BytesIO(); workbook.save(output); workbook.close()
        return output.getvalue()

    def catalog(self):
        return CatalogIndex.from_raw([{"article":"REAL-1","article_for_display":"Display-1","price":1000,"price_old":1000,"wholesale_prices":[{"minimal_threshold":2,"price":900},{"minimal_threshold":20,"price":700}]}])

    def multi_catalog(self):
        return CatalogIndex.from_raw([
            {"article":"REAL-1","article_for_display":"Display-1","price":1000,"price_old":1000,"wholesale_prices":[]},
            {"article":"REAL-2","article_for_display":"Display-2","price":1100,"price_old":1100,"wholesale_prices":[]},
        ])

    def test_wholesale_excel_prices_and_restored_tiers_are_floored(self):
        catalog = CatalogIndex.from_raw([{
            "article": "REAL-1", "price": "90.05", "price_old": "100.05",
            "wholesale_prices": [{"minimal_threshold": 20, "price": "70.999"}],
        }])
        workbook = self.excel(["Артикул", "Поточна ціна (грн)", "Опт 1 (грн)"], [["REAL-1", "90,05", "89,999"]])
        plan = plan_prices(parse_excel_prices(workbook), catalog, self.settings())[0]
        self.assertTrue(plan.ready, plan.error)
        self.assertEqual(plan.payload["price"], 90.05)
        self.assertEqual(plan.payload["wholesale_prices"], [
            {"minimal_threshold": 2, "price": 89},
            {"minimal_threshold": 5, "price": 85},
            {"minimal_threshold": 10, "price": 75},
            {"minimal_threshold": 20, "price": 70},
        ])

    def test_legacy_excel_cluster_with_repeated_model_and_detached_colours(self):
        members = ("M42", "M42 Red", "M42-M42-Red", "M42 Blue", "M42-M42-Blue", "red", "OTHER")
        rules = ArticleMappings({key: members for key in members})
        self.assertEqual(set(rules.rule_targets("M42")), set(members[:5]))
        self.assertEqual(rules.rule_targets("M42 Red"), ("M42 Red", "M42-M42-Red"))
        self.assertEqual(rules.rule_targets("red"), ())
        self.assertEqual(rules.rule_targets("OTHER"), ("OTHER",))

    def test_group_rules_preserve_variant_scope_across_excel(self):
        rules = ArticleMappings({
            "MODEL42": ("MODEL42", "BLUE42", "GREEN42"),
            "BLUE42": ("BLUE42", "MODEL42"),
            "GREEN42": ("GREEN42", "MODEL42"),
        })
        restored = parse_article_mappings(build_mappings_excel(rules))
        self.assertEqual(restored.entries, rules.entries)
        self.assertEqual(restored.rule_targets("model42"), ("model42", "BLUE42", "GREEN42"))
        self.assertEqual(restored.rule_targets("BLUE42"), ("BLUE42",))

    def test_sale_price_disables_wholesale_price_above_it(self):
        row = PriceRow("Display-1", FieldChange(Decimal("750")), None, FieldChange(), False, False, (), 2)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertEqual(plan.payload["wholesale_prices"], [{"minimal_threshold": 20, "price": 700.0}])
        self.assertIn("Вимкнено", "; ".join(plan.warnings))

    def test_moves_existing_current_price_to_rrc(self):
        row = PriceRow("REAL-1", FieldChange(Decimal("800")), None, FieldChange(), True, False, (), 2)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertEqual(plan.payload["price"], 800.0)
        self.assertEqual(plan.payload["price_old"], 1000.0)

    def test_explicit_delete_is_different_from_blank(self):
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(delete=True), False, False, (WholesaleChange(1, FieldChange(delete=True)),), 2)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertEqual(plan.payload["price_old"], 0)
        self.assertEqual(plan.payload["wholesale_prices"], [{"minimal_threshold": 20, "price": 700.0}])

    def test_moves_rrc_to_current_price(self):
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, True, (), 2)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertEqual(plan.payload["price"], 1000.0)

    def test_current_price_can_be_calculated_as_fractional_percent_of_rrc(self):
        row = PriceRow("REAL-1", FieldChange(), Decimal("75.6"), FieldChange(), False, False, (), 2)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertEqual(plan.payload["price"], 756.0)

    def test_raising_rrc_updates_current_price_if_prices_matched_and_recalculates_wholesale(self):
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(Decimal("1200")), False, False, (), 2)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertEqual(plan.payload["price"], 1200.0)
        self.assertEqual(plan.payload["price_old"], 1200.0)
        self.assertEqual(plan.payload["wholesale_prices"], [
            {"minimal_threshold": 2, "price": 1080.0},
            {"minimal_threshold": 5, "price": 1020.0},
            {"minimal_threshold": 10, "price": 900.0},
            {"minimal_threshold": 20, "price": 700.0},
        ])
        self.assertIn("Поточну ціну встановлено в значення нової РРЦ", "; ".join(plan.warnings))

    def test_raising_rrc_does_not_update_current_price_if_item_was_discounted_but_recalculates_wholesale(self):
        discounted_catalog = CatalogIndex.from_raw([{"article":"REAL-1","article_for_display":"Display-1","price":800,"price_old":1000,"wholesale_prices":[{"minimal_threshold":2,"price":900},{"minimal_threshold":20,"price":700}]}])
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(Decimal("1200")), False, False, (), 2)
        plan = plan_prices([row], discounted_catalog, self.settings())[0]
        self.assertNotIn("price", plan.payload)
        self.assertEqual(plan.payload["price_old"], 1200.0)
        self.assertEqual(plan.payload["wholesale_prices"], [{"minimal_threshold": 20, "price": 700.0}])

    def test_raising_rrc_with_explicit_current_price_respects_explicit_price(self):
        row = PriceRow("REAL-1", FieldChange(Decimal("1100")), None, FieldChange(Decimal("1200")), False, False, (), 2)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertEqual(plan.payload["price"], 1100.0)
        self.assertEqual(plan.payload["price_old"], 1200.0)
        self.assertEqual(len(plan.payload["wholesale_prices"]), 4)

    def test_excel_supports_one_row_and_reordered_columns(self):
        rows = parse_excel_prices(self.excel(["Опт 1", "Артикул", "Поточна ціна", "Поточну ціну в РРЦ (Так)", "Опт 1 від"], [(800, "A", 900, "Так", 3)]))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].wholesale[0].threshold, 3)
        self.assertTrue(rows[0].move_current_to_old)

    def test_empty_cells_do_not_create_operation(self):
        with self.assertRaisesRegex(ValueError, "немає жодної команди"):
            parse_excel_prices(self.excel(["Артикул", "Поточна ціна"], [("A", "")]))

    def test_missing_required_article_header_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "обов'язковий стовпець"):
            parse_excel_prices(self.excel(["Поточна ціна"], [(100,)]))

    def test_duplicate_service_headers_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "повторюється"):
            parse_excel_prices(self.excel(["Артикул", "Опт 1", "Опт 1"], [("A", 100, 90)]))

    def test_template_contains_all_price_columns(self):
        workbook = load_workbook(io.BytesIO(build_excel_template()), read_only=True)
        headers = [cell.value for cell in next(workbook["Ціни"].iter_rows(max_row=1))]
        self.assertIn("Поточну ціну в РРЦ (Так)", headers)
        self.assertIn("Поточна ціна (% від РРЦ)", headers)
        self.assertIn("Опт 5 від (шт.)", headers)
        workbook.close()

    def test_normalized_article_lookup_is_optional(self):
        row = PriceRow("Display.1", FieldChange(Decimal("900")), None, FieldChange(), False, False, (), 2)
        without_normalization = plan_prices([row], self.catalog(), self.settings())[0]
        with_normalization = plan_prices([row], self.catalog(), self.settings(), normalize_articles=True)[0]
        self.assertFalse(without_normalization.ready)
        self.assertEqual(with_normalization.article, "REAL-1")
        self.assertEqual(normalize_article_code("A  (B)__C...D"), "A-B-C-D")

    def test_mapping_file_can_expand_one_source_article_to_multiple_targets(self):
        mappings = parse_article_mappings(self.excel(["Артикул", "Подартикул"], [("SET-1", "REAL-1"), ("SET-1", "REAL-2")]))
        row = PriceRow("SET-1", FieldChange(Decimal("900")), None, FieldChange(), False, False, (), 2)
        plans = plan_prices([row], self.multi_catalog(), self.settings(), mappings=mappings)
        self.assertEqual([plan.article for plan in plans], ["REAL-1", "REAL-2"])
        self.assertEqual([plan.payload["price"] for plan in plans], [900.0, 900.0])

    def test_mapping_row_uses_every_article_variant_including_internal_article(self):
        catalog = CatalogIndex.from_raw([{"article": "TECH/1 (A)", "article_for_display": "Visible-1", "price": 1000, "price_old": 1000, "wholesale_prices": []}])
        mappings = parse_article_mappings(self.excel(
            ["Артикул постачальника", "Артикул для відображення", "Технічний артикул"],
            [("SELLER-1", "Visible-1", "TECH/1 (A)")],
        ))
        row = PriceRow("SELLER-1", FieldChange(Decimal("900")), None, FieldChange(), False, False, (), 2)
        plans = plan_prices([row], catalog, self.settings(), mappings=mappings)
        self.assertEqual(mappings.targets_for("SELLER-1", False), ("SELLER-1", "Visible-1", "TECH/1 (A)"))
        self.assertEqual([plan.article for plan in plans], ["TECH/1 (A)"])
        self.assertEqual(plans[0].payload["price"], 900.0)

    def test_mapping_uses_all_rows_with_the_same_key(self):
        mappings = parse_article_mappings(self.excel([12520, "12520-12513"], [(12520, "12520-12516")]))
        catalog = CatalogIndex.from_raw([
            {"article": "12520", "article_for_display": "Base", "price": 1000, "price_old": 1000, "wholesale_prices": []},
            {"article": "12520-12513", "article_for_display": "First", "price": 1000, "price_old": 1000, "wholesale_prices": []},
            {"article": "12520-12516", "article_for_display": "Second", "price": 1000, "price_old": 1000, "wholesale_prices": []},
        ])
        row = PriceRow("12520", FieldChange(Decimal("900")), None, FieldChange(), False, False, (), 2)
        plans = plan_prices([row], catalog, self.settings(), mappings=mappings)
        self.assertEqual(mappings.targets_for("12520", False), ("12520", "12520-12513", "12520-12516"))
        self.assertEqual([plan.article for plan in plans], ["12520", "12520-12513", "12520-12516"])

    def test_mapping_file_skips_blank_and_single_article_rows(self):
        mappings = parse_article_mappings(self.excel(
            ["Варіант 1", "Варіант 2", "Варіант 3"],
            [("", "", ""), ("SINGLE", "", ""), ("SET-1", "REAL-1", "")],
        ))
        self.assertEqual(mappings.targets_for("SET-1", False), ("SET-1", "REAL-1"))

    def test_mapping_database_merges_and_persists_rules(self):
        initial = ArticleMappings({"SET-1": ("REAL-1",)})
        additional = ArticleMappings({"SET-1": ("REAL-2",), "SET-2": ("REAL-3",)})
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "data" / "article_mappings.json"
            save_article_mappings(path, initial.merged_with(additional))
            restored = load_article_mappings(path)
        self.assertEqual(restored.entries, {"SET-1": ("REAL-1", "REAL-2"), "SET-2": ("REAL-3",)})

    def test_failed_excel_contains_user_price_fields(self):
        row = PriceRow("UNKNOWN", FieldChange(Decimal("900")), None, FieldChange(delete=True), False, False, (WholesaleChange(1, FieldChange(Decimal("800")), 3),), 7)
        data = build_failed_excel([(PricePlan("", "UNKNOWN", {}, (row,), error="not found"), "Помилка", "not found")])
        workbook = load_workbook(io.BytesIO(data), read_only=True)
        values = next(workbook["Не встановлено"].iter_rows(min_row=2, max_row=2, values_only=True))
        self.assertEqual(values[1], "not found")
        self.assertEqual(values[4], 7)
        self.assertEqual(values[5], "UNKNOWN")
        self.assertEqual(values[6], 900)
        self.assertEqual(values[8], "Видалити")
        self.assertEqual(values[14], 800)
        self.assertEqual(values[15], 3)
        workbook.close()

    def test_report_excel_contains_all_old_and_new_prices_and_display_articles(self):
        mappings = ArticleMappings({"Input-Article": ("Display-1",)})
        row = PriceRow("Input-Article", FieldChange(), None, FieldChange(Decimal("1200")), False, False, (), 3)
        plan = plan_prices([row], self.catalog(), self.settings(), mappings=mappings)[0]
        data = build_report_excel([plan])
        workbook = load_workbook(io.BytesIO(data), read_only=True)
        self.assertIn("Детальний звіт цін", workbook.sheetnames)
        sheet = workbook["Детальний звіт цін"]
        headers = [cell for cell in next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))]
        self.assertEqual(headers[0], "Рядок")
        self.assertEqual(headers[1], "Артикул у файлі")
        self.assertEqual(headers[2], "Артикул сайту")
        self.assertEqual(headers[3], "Внутрішній артикул Хорошоп")
        self.assertEqual(headers[4], "Стара поточна ціна (грн)")
        self.assertEqual(headers[5], "Нова поточна ціна (грн)")
        self.assertEqual(headers[6], "Стара РРЦ (грн)")
        self.assertEqual(headers[7], "Нова РРЦ (грн)")
        self.assertEqual(headers[8], "Стара ціна МОНО (грн)")
        self.assertEqual(headers[9], "Нова ціна МОНО (грн)")
        self.assertEqual(headers[10], "Старий Опт 1 (грн)")
        self.assertEqual(headers[11], "Старий Опт 1 від (шт.)")
        self.assertEqual(headers[12], "Новий Опт 1 (грн)")
        self.assertEqual(headers[13], "Новий Опт 1 від (шт.)")

        values = next(sheet.iter_rows(min_row=2, max_row=2, values_only=True))
        self.assertEqual(values[0], 3)
        self.assertEqual(values[1], "Input-Article")
        self.assertEqual(values[2], "Display-1")
        self.assertEqual(values[3], "REAL-1")
        self.assertEqual(values[4], 1000.0)
        self.assertEqual(values[5], 1200.0)
        self.assertEqual(values[6], 1000.0)
        self.assertEqual(values[7], 1200.0)
        self.assertIn(values[8], (None, ""))
        self.assertIn(values[9], (None, ""))
        self.assertEqual(values[10], 900.0)
        self.assertEqual(values[11], 2)
        self.assertEqual(values[12], 1080.0)
        self.assertEqual(values[13], 2)
        workbook.close()

    def test_with_report_excel_encodes_base64_report(self):
        from price_server import with_report_excel
        row = PriceRow("REAL-1", FieldChange(Decimal("1100")), None, FieldChange(), False, False, (), 1)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        result = with_report_excel({}, [plan], "custom_report.xlsx")
        self.assertIn("report_excel", result)
        self.assertEqual(result["report_excel_name"], "custom_report.xlsx")

    def test_leading_zeros_preserved_in_normalize_article_code(self):
        self.assertEqual(normalize_article_code("04040"), "04040")
        self.assertEqual(normalize_article_code("04055"), "04055")
        self.assertEqual(normalize_article_code("4040"), "4040")
        self.assertEqual(normalize_article_code("4055"), "4055")
        self.assertEqual(normalize_article_code("004040"), "004040")
        self.assertEqual(normalize_article_code("  04040  "), "04040")
        self.assertEqual(leading_zeros_count("04040"), 1)
        self.assertEqual(leading_zeros_count("4040"), 0)

    def test_mapping_targets_for_never_matches_different_leading_zeros(self):
        mappings = ArticleMappings({
            "04040": ("04040", "TARGET-04040"),
            "4040": ("4040", "TARGET-4040"),
            "04055": ("04055", "TARGET-04055"),
            "4055": ("4055", "TARGET-4055"),
        })
        self.assertEqual(mappings.targets_for("04040", False), ("04040", "TARGET-04040"))
        self.assertEqual(mappings.targets_for("4040", False), ("4040", "TARGET-4040"))
        self.assertEqual(mappings.targets_for("04040", True), ("04040", "TARGET-04040"))
        self.assertEqual(mappings.targets_for("4040", True), ("4040", "TARGET-4040"))
        mappings_only_zero = ArticleMappings({"04040": ("04040", "TARGET-04040")})
        self.assertEqual(mappings_only_zero.targets_for("4040", True), ("4040",))
        mappings_only_non_zero = ArticleMappings({"4040": ("4040", "TARGET-4040")})
        self.assertEqual(mappings_only_non_zero.targets_for("04040", True), ("04040",))

    def test_catalog_resolve_never_matches_different_leading_zeros(self):
        catalog = CatalogIndex.from_raw([
            {"article": "INT-04040", "article_for_display": "04040", "price": 100, "price_old": 100, "wholesale_prices": []},
            {"article": "INT-4040", "article_for_display": "4040", "price": 200, "price_old": 200, "wholesale_prices": []},
        ])
        prod_0, _ = catalog.resolve("04040", use_normalized=True)
        prod_no_0, _ = catalog.resolve("4040", use_normalized=True)
        self.assertIsNotNone(prod_0)
        self.assertEqual(prod_0.article, "INT-04040")
        self.assertIsNotNone(prod_no_0)
        self.assertEqual(prod_no_0.article, "INT-4040")

        catalog_only_zero = CatalogIndex.from_raw([
            {"article": "INT-04040", "article_for_display": "04040", "price": 100, "price_old": 100, "wholesale_prices": []},
        ])
        prod_failed, err = catalog_only_zero.resolve("4040", use_normalized=True)
        self.assertIsNone(prod_failed)
        self.assertIn("не знайдений у каталозі", err)

    def test_parse_article_mappings_skips_useless_rows(self):
        mappings = parse_article_mappings(self.excel(
            ["Варіант 1", "Варіант 2", "Варіант 3"],
            [
                ("SINGLE-ONLY", "", ""),
                ("DUPLICATE", "DUPLICATE", ""),
                ("CASE-A", "case-a", ""),
                (" 123 ", "123", ""),
                ("04040", "VALID-1", ""),
            ],
        ))
        self.assertEqual(set(mappings.entries.keys()), {"04040", "VALID-1"})
        self.assertNotIn("SINGLE-ONLY", mappings.entries)
        self.assertNotIn("DUPLICATE", mappings.entries)
        self.assertNotIn("CASE-A", mappings.entries)

    def test_parse_article_mappings_rejects_conflicting_leading_zeros_in_same_row(self):
        with self.assertRaisesRegex(ValueError, "відрізняються лише початковими нулями"):
            parse_article_mappings(self.excel(
                ["Варіант 1", "Варіант 2"],
                [("04040", "4040")],
            ))
        with self.assertRaisesRegex(ValueError, "відрізняються лише початковими нулями"):
            parse_article_mappings(self.excel(
                ["Варіант 1", "Варіант 2"],
                [("04055", "4055")],
            ))

    def test_build_mappings_excel_roundtrip_and_clusters(self):
        mappings = ArticleMappings({
            "04040": ("04040", "UUID-04040"),
            "UUID-04040": ("UUID-04040", "04040"),
            "4040": ("4040", "UUID-4040"),
            "UUID-4040": ("UUID-4040", "4040"),
        })
        excel_bytes = build_mappings_excel(mappings)
        wb = load_workbook(io.BytesIO(excel_bytes), read_only=True)
        self.assertIn("Таблиця сопоставлень", wb.sheetnames)
        self.assertIn("Повний реєстр", wb.sheetnames)
        wb.close()

        restored = parse_article_mappings(excel_bytes)
        self.assertEqual(restored.targets_for("04040", False), ("04040", "UUID-04040"))
        self.assertEqual(restored.targets_for("4040", False), ("4040", "UUID-4040"))

    def test_clear_mappings_creates_backup_and_resets(self):
        import asyncio
        import price_server
        with tempfile.TemporaryDirectory() as temp_dir:
            test_file = Path(temp_dir) / "data" / "article_mappings.json"
            save_article_mappings(test_file, ArticleMappings({"04040": ("04040", "TARGET-1")}))
            original_file = price_server.MAPPINGS_FILE
            try:
                price_server.MAPPINGS_FILE = test_file
                info_before = price_server.mappings_info()
                self.assertEqual(info_before["sources"], 1)

                export_res = price_server.export_mappings()
                self.assertEqual(export_res.media_type, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.assertTrue(len(export_res.body) > 0)

                clear_res = asyncio.run(price_server.clear_mappings())
                self.assertEqual(clear_res["status"], "cleared")
                self.assertTrue(clear_res["backup"].endswith(".bak"))

                info_after = price_server.mappings_info()
                self.assertEqual(info_after["sources"], 0)
                self.assertEqual(info_after["rules"], 0)

                # Verify backup exists
                backup_path = test_file.parent / clear_res["backup"]
                self.assertTrue(backup_path.exists())
                backup_mappings = load_article_mappings(backup_path)
                self.assertEqual(backup_mappings.targets_for("04040", False), ("04040", "TARGET-1"))
            finally:
                price_server.MAPPINGS_FILE = original_file

    def test_plan_prices_direct_mono_price(self):
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, mono=FieldChange(Decimal("1500")))
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertTrue(plan.ready)
        self.assertEqual(plan.payload["price_levels"], [{"level_id": 4, "price": 1500.0}])

    def test_plan_prices_delete_mono_price(self):
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, mono=FieldChange(delete=True))
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertTrue(plan.ready)
        self.assertEqual(plan.payload["price_levels"], [{"level_id": 4, "price": 0}])
        self.assertIn("Ціну МОНО видалено", "; ".join(plan.warnings))

    def test_plan_prices_move_current_to_mono(self):
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, move_current_to_mono=True)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertTrue(plan.ready)
        self.assertEqual(plan.payload["price_levels"], [{"level_id": 4, "price": 1000.0}])
        self.assertIn("Ціну МОНО скопійовано з поточної ціни", "; ".join(plan.warnings))

    def test_plan_prices_move_old_to_mono(self):
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, move_old_to_mono=True)
        plan = plan_prices([row], self.catalog(), self.settings())[0]
        self.assertTrue(plan.ready)
        self.assertEqual(plan.payload["price_levels"], [{"level_id": 4, "price": 1000.0}])
        self.assertIn("Ціну МОНО скопійовано з РРЦ", "; ".join(plan.warnings))

    def test_plan_prices_preserves_other_price_levels(self):
        catalog = CatalogIndex.from_raw([
            {"article": "REAL-1", "article_for_display": "Display-1", "price": 1000, "price_old": 1000, "wholesale_prices": [], "price_levels": [{"level_id": 1, "price": 850.0}, {"level_id": 3, "price": 950.0}]}
        ], mono_price_level_id=4)
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, mono=FieldChange(Decimal("1600")))
        plan = plan_prices([row], catalog, self.settings(), mono_price_level_id=4)[0]
        self.assertTrue(plan.ready)
        self.assertEqual(plan.payload["price_levels"], [{"level_id": 1, "price": 850.0}, {"level_id": 3, "price": 950.0}, {"level_id": 4, "price": 1600.0}])

    def test_resolve_mono_price_level_id(self):
        from unittest.mock import patch
        client = HoroshopClient(self.settings(), Credentials())
        with patch.object(client, "export_price_levels", return_value=[{"id": 1, "title": "Скрыть цены"}, {"id": 4, "title": "MONO"}]):
            self.assertEqual(client.resolve_mono_price_level_id(), 4)
        with patch.object(client, "export_price_levels", return_value=[{"id": 1, "title": "Скрыть цены"}, {"id": 9, "title": "МОНО"}]):
            self.assertEqual(client.resolve_mono_price_level_id(), 9)
        with patch.object(client, "export_price_levels", return_value=[]):
            self.assertEqual(client.resolve_mono_price_level_id(), 4)

    def test_parse_excel_mono_columns(self):
        rows = parse_excel_prices(self.excel(
            ["Артикул", "Ціна МОНО (грн)", "Поточну ціну в МОНО (Так)", "РРЦ в МОНО (Так)"],
            [("ITEM-1", 1500, "", ""), ("ITEM-2", "", "Так", ""), ("ITEM-3", "", "", "Так")],
        ))
        self.assertEqual(len(rows), 3)
        self.assertEqual(rows[0].mono.value, Decimal("1500"))
        self.assertTrue(rows[1].move_current_to_mono)
        self.assertTrue(rows[2].move_old_to_mono)

    def test_parse_excel_rejects_conflicting_mono_options(self):
        with self.assertRaisesRegex(ValueError, "в одному рядку можна обрати лише один автоматичний перенос у МОНО"):
            parse_excel_prices(self.excel(
                ["Артикул", "Поточну ціну в МОНО (Так)", "РРЦ в МОНО (Так)"],
                [("ITEM-1", "Так", "Так")],
            ))
        with self.assertRaisesRegex(ValueError, "не поєднуйте ціну МОНО"):
            parse_excel_prices(self.excel(
                ["Артикул", "Ціна МОНО (грн)", "Поточну ціну в МОНО (Так)"],
                [("ITEM-1", 1500, "Так")],
            ))

    def test_template_contains_mono_columns(self):
        workbook = load_workbook(io.BytesIO(build_excel_template()), read_only=True)
        headers = [cell.value for cell in next(workbook["Ціни"].iter_rows(max_row=1))]
        self.assertIn("Ціна МОНО (грн)", headers)
        self.assertIn("Поточну ціну в МОНО (Так)", headers)
        self.assertIn("РРЦ в МОНО (Так)", headers)
        workbook.close()

    def test_serialise_mono_changes(self):
        from price_server import serialise
        plan1 = plan_prices([PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, mono=FieldChange(Decimal("1500")))], self.catalog(), self.settings())[0]
        self.assertIn("МОНО: 1500", serialise(plan1)["changes"])

        plan2 = plan_prices([PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, mono=FieldChange(delete=True))], self.catalog(), self.settings())[0]
        self.assertIn("МОНО: видалити", serialise(plan2)["changes"])

        plan3 = plan_prices([PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, move_current_to_mono=True)], self.catalog(), self.settings())[0]
        self.assertIn("Поточну ціну перенести в МОНО", serialise(plan3)["changes"])

        plan4 = plan_prices([PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, move_old_to_mono=True)], self.catalog(), self.settings())[0]
        self.assertIn("РРЦ перенести в МОНО", serialise(plan4)["changes"])

    def test_http_basic_auth_in_price_server(self):
        from fastapi import HTTPException
        from fastapi.security import HTTPBasicCredentials
        import price_server

        with tempfile.TemporaryDirectory() as temp_dir:
            config = Path(temp_dir) / "config.json"
            config.write_text('{"auth":{"username":"admin","password":"Bublik44"},"horoshop":{"domain":"https://shop.test","login":"test","password":"pwd"}}', encoding="utf-8")
            s = load_settings(config)
            old_settings = price_server.settings
            try:
                price_server.settings = s

                with self.assertRaises(HTTPException) as ctx:
                    price_server.verify_auth(None)
                self.assertEqual(ctx.exception.status_code, 401)
                self.assertIn("Basic", ctx.exception.headers.get("WWW-Authenticate", ""))

                with self.assertRaises(HTTPException) as ctx:
                    price_server.verify_auth(HTTPBasicCredentials(username="admin", password="wrong"))
                self.assertEqual(ctx.exception.status_code, 401)

                price_server.verify_auth(HTTPBasicCredentials(username="admin", password="Bublik44"))

                info = price_server.server_info()
                self.assertTrue(info["has_auth"])
                self.assertTrue(info["has_default_credentials"])
                self.assertEqual(info["default_login"], "test")

                config_no_auth = Path(temp_dir) / "config_no_auth.json"
                config_no_auth.write_text('{"horoshop":{"domain":"https://shop.test"}}', encoding="utf-8")
                price_server.settings = load_settings(config_no_auth)
                price_server.verify_auth(None)
            finally:
                price_server.settings = old_settings

    def test_preview_and_execute_rows_with_mono(self):
        from unittest.mock import patch
        import price_server
        catalog = CatalogIndex.from_raw([{"article": "REAL-1", "article_for_display": "Display-1", "price": 1000, "price_old": 1000, "wholesale_prices": [], "price_levels": []}], mono_price_level_id=4)
        mock_client = HoroshopClient(self.settings(), Credentials())
        row = PriceRow("REAL-1", FieldChange(), None, FieldChange(), False, False, (), 1, mono=FieldChange(Decimal("1500")))
        with patch.object(price_server, "get_settings", return_value=self.settings()):
            with patch.object(price_server, "catalog_for", return_value=(catalog, mock_client, 4)):
                with patch.object(mock_client, "import_products", return_value={"status": "OK", "code": 0, "response": {"log": [{"article": "REAL-1", "status": "OK", "code": 0}]}}):
                    preview = price_server.preview_rows([row], Credentials(), False, ArticleMappings.empty())
                    self.assertEqual(preview["ready"], 1)
                    self.assertEqual(preview["errors"], 0)
                    self.assertIn("report_excel", preview)

                    exec_res = price_server.execute_rows([row], Credentials(), False, ArticleMappings.empty())
                    self.assertEqual(exec_res["imported"], 1)
                    self.assertEqual(exec_res["errors"], 0)
                    self.assertIn("report_excel", exec_res)


if __name__ == "__main__":
    unittest.main()
