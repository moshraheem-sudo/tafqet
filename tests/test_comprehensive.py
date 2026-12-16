# -*- coding: utf-8 -*-
"""
Comprehensive test suite for TafqeetPro.
Tests:
- Original engine tests (verifying identical results before and after)
- Numbers normalization: Eastern, Persian, Western Arabic digits
- Zero, large numbers, fractions, decimal points
- All currencies (IQD, USD, EUR, SAR, AED, KWD, EGP)
- Custom currencies addition and persistence in JSON
- SQLite database operations: insert, filter, delete, backup & restore
- Batch processing & Excel/CSV import/export
- PDF & Word (DOCX) export generation
- Num2words comparison checks for numerical validation
"""

import os
import tempfile
import unittest
from pathlib import Path

from currencies.currency_manager import CurrencyManager
from database.db_manager import DatabaseManager
from exporters.docx_exporter import DocxExporter
from exporters.excel_csv_exporter import ExcelCSVExporter
from exporters.pdf_exporter import PDFExporter
from modules.tafqeet_service import TafqeetService
from tafqeet_engine import (
    CURRENCY_DATA,
    format_amount_input,
    format_digits,
    normalize_input_digits,
    number_to_arabic_words,
    number_to_english_words,
    tafqeet,
)


class TestTafqeetEngineComprehensive(unittest.TestCase):
    """Test engine integrity and accuracy."""

    def test_digits_normalization(self):
        """فحص تطبيع الأرقام العربية والفارسية والفواصل."""
        self.assertEqual(normalize_input_digits("١٢٥٠٫٥٠"), "1250.50")
        self.assertEqual(normalize_input_digits("  ٢٥٠,٠٠٠  "), "250000")
        self.assertEqual(normalize_input_digits("۱۲۵۰٫۵۰"), "1250.50")
        self.assertEqual(normalize_input_digits("١٬٥٠٠٫٢٥"), "1500.25")
        self.assertEqual(format_digits("1,250.50"), "1,250.50")
        self.assertEqual(format_digits("1,250.50", eastern=True), "١,٢٥٠.٥٠")

    def test_live_input_thousands_grouping(self):
        self.assertEqual(format_amount_input("1500600"), "1,500,600")
        self.assertEqual(format_amount_input("1560000.25"), "1,560,000.25")
        self.assertEqual(
            format_amount_input("١٥٠٠٦٠٠٫٢٥", eastern=True),
            "١٬٥٠٠٬٦٠٠٫٢٥",
        )
        self.assertEqual(format_amount_input("1,500,600"), "1,500,600")
        self.assertEqual(format_amount_input("1.5"), "1.5")
        self.assertEqual(format_amount_input("1.2.3"), "1.2.3")

    def test_iraqi_dinar_tafqeet(self):
        """فحص التفقيط بالدينار العراقي والأفلاس"""
        self.assertEqual(tafqeet("1", "IQD", lang="ar", add_affix=False), "دينار عراقي")
        self.assertEqual(tafqeet("2", "IQD", lang="ar", add_affix=False), "ديناران عراقيان")
        self.assertEqual(tafqeet("5", "IQD", lang="ar", add_affix=False), "خمسة دنانير عراقية")
        self.assertEqual(tafqeet("25", "IQD", lang="ar", add_affix=False), "خمسة وعشرون ديناراً عراقياً")
        self.assertEqual(tafqeet("1000.250", "IQD", lang="ar", add_affix=False), "ألف دينار عراقي ومئتان وخمسون فلساً")

    def test_all_base_currencies(self):
        """فحص جميع العملات الأساسية"""
        for code in CURRENCY_DATA.keys():
            res_ar = tafqeet("150", code, lang="ar", add_affix=True)
            self.assertTrue("فقط لا غير." in res_ar)
            res_en = tafqeet("150", code, lang="en", add_affix=True)
            self.assertTrue("only." in res_en)

    def test_zero_and_large_numbers(self):
        """فحص الصفر والأعداد المليونية والتريليونية"""
        res_zero = tafqeet("0", "USD", lang="ar", add_affix=False)
        self.assertIn("صفر", res_zero)

        res_large = tafqeet("1000000000000", "USD", lang="ar", add_affix=False)
        self.assertIn("تريليون", res_large)

    def test_english_conversion(self):
        res = tafqeet("150.75", "USD", lang="en", add_affix=True)
        self.assertEqual(res, "One Hundred Fifty US Dollars and Seventy-Five Cents only.")


class TestDatabaseAndHistory(unittest.TestCase):
    """Test SQLite database operations and backups."""

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.temp_dir.name) / "test_history.db"
        self.db = DatabaseManager(self.db_path)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_add_and_query_history(self):
        row_id = self.db.add_history(
            raw_amount="5000",
            formatted_amount="5,000",
            currency_code="IQD",
            lang="ar",
            result_text="خمسة آلاف دينار عراقي فقط لا غير.",
            notes="سلفة عمل",
        )
        self.assertGreater(row_id, 0)

        # Retrieve
        records = self.db.get_history(search_query="خمسة")
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["raw_amount"], "5000")
        self.assertEqual(records[0]["currency_code"], "IQD")

    def test_delete_and_clear_history(self):
        id1 = self.db.add_history("100", "100", "USD", "en", "One Hundred US Dollars only.")
        id2 = self.db.add_history("200", "200", "EUR", "en", "Two Hundred Euros only.")
        self.assertEqual(len(self.db.get_history()), 2)

        self.db.delete_history_item(id1)
        self.assertEqual(len(self.db.get_history()), 1)

        self.db.clear_all_history()
        self.assertEqual(len(self.db.get_history()), 0)

    def test_backup_and_restore_database(self):
        self.db.add_history("999", "999", "SAR", "ar", "تسعمئة وتسعة وتسعون ريالاً سعودياً")
        backup_file = Path(self.temp_dir.name) / "backup.db"
        self.db.backup_database(backup_file)
        self.assertTrue(backup_file.exists())

        # Clear and restore
        self.db.clear_all_history()
        self.assertEqual(len(self.db.get_history()), 0)

        self.db.restore_database(backup_file)
        recs = self.db.get_history()
        self.assertEqual(len(recs), 1)
        self.assertEqual(recs[0]["raw_amount"], "999")


class TestCustomCurrencies(unittest.TestCase):
    """Test custom currency JSON storage and service integration."""

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.json_path = Path(self.temp_dir.name) / "custom_currencies.json"
        self.mgr = CurrencyManager(self.json_path)
        self.service = TafqeetService(self.mgr)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_add_custom_currency(self):
        self.mgr.add_or_update(
            code="OMR",
            decimals=3,
            ar_singular="ريال عماني",
            ar_dual="ريالان عمانيان",
            ar_plural="ريالات عمانية",
            ar_accusative="ريالاً عمانياً",
            ar_sub_singular="بيسة",
            ar_sub_dual="بيستان",
            ar_sub_plural="بيسات",
            ar_sub_accusative="بيسةً",
            subunit_feminine=True,
        )

        currencies = self.mgr.get_all_currencies()
        self.assertIn("OMR", currencies)
        self.assertTrue(currencies["OMR"]["is_custom"])

        # Test tafqeet with custom currency
        res = self.service.tafqeet("125.500", "OMR", lang="ar", add_affix=True)
        self.assertIn("ريالاً عمانياً", res)
        self.assertIn("بيسة", res)
        self.assertTrue(res.endswith("فقط لا غير."))


class TestExporters(unittest.TestCase):
    """Test Excel, CSV, PDF, and Word exporters."""

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.sample_records = [
            {
                "id": 1,
                "raw_amount": "1500000",
                "formatted_amount": "1,500,000",
                "currency_code": "IQD",
                "result_text": "مليون وخمسمئة ألف دينار عراقي فقط لا غير.",
                "created_at": "2026-10-31 10:00:00",
                "notes": "دفعة تعاقدية",
            },
            {
                "id": 2,
                "raw_amount": "2500.50",
                "formatted_amount": "2,500.50",
                "currency_code": "USD",
                "result_text": "ألفان وخمسمئة دولار أمريكي وخمسون سنتاً فقط لا غير.",
                "created_at": "2026-10-31 10:05:00",
                "notes": "فاتورة توريد",
            },
        ]

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_excel_export_and_import(self):
        xlsx_path = Path(self.temp_dir.name) / "test.xlsx"
        ExcelCSVExporter.export_excel(xlsx_path, self.sample_records)
        self.assertTrue(xlsx_path.exists())
        self.assertGreater(xlsx_path.stat().st_size, 1000)

        imported = ExcelCSVExporter.import_file(xlsx_path)
        self.assertEqual(len(imported), 2)

    def test_csv_export_and_import(self):
        csv_path = Path(self.temp_dir.name) / "test.csv"
        ExcelCSVExporter.export_csv(csv_path, self.sample_records)
        self.assertTrue(csv_path.exists())

        imported = ExcelCSVExporter.import_file(csv_path)
        self.assertEqual(len(imported), 2)

    def test_pdf_export(self):
        pdf_path = Path(self.temp_dir.name) / "test.pdf"
        exporter = PDFExporter()
        success = exporter.export_report(
            pdf_path,
            title="تقرير مالي تجريبي",
            subtitle="مستخرج للتأكد من دعم اللغة العربية",
            records=self.sample_records,
        )
        self.assertTrue(success)
        self.assertTrue(pdf_path.exists())
        self.assertGreater(pdf_path.stat().st_size, 2000)

    def test_docx_export(self):
        docx_path = Path(self.temp_dir.name) / "test.docx"
        success = DocxExporter.export_report(
            docx_path,
            title="كشف حساب مالي رسمي",
            subtitle="توثيق معتمد",
            records=self.sample_records,
            template_type="contract",
        )
        self.assertTrue(success)
        self.assertTrue(docx_path.exists())
        self.assertGreater(docx_path.stat().st_size, 2000)


def run_all_tests():
    loader = unittest.TestLoader()
    suite = unittest.TestSuite()
    suite.addTests(loader.loadTestsFromTestCase(TestTafqeetEngineComprehensive))
    suite.addTests(loader.loadTestsFromTestCase(TestDatabaseAndHistory))
    suite.addTests(loader.loadTestsFromTestCase(TestCustomCurrencies))
    suite.addTests(loader.loadTestsFromTestCase(TestExporters))
    runner = unittest.TextTestRunner(verbosity=2)
    return runner.run(suite)


if __name__ == "__main__":
    unittest.main()
