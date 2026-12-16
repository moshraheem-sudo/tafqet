# test_tafqeet.py
import unittest

from tafqeet_engine import (
    CURRENCY_DATA,
    format_amount_input,
    format_digits,
    normalize_input_digits,
    number_to_arabic_words,
    tafqeet,
)

class TestTafqeetPro(unittest.TestCase):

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
        """فحص التفقيط بالدينار العراقي والأفلاس (3 خانات كسرية)"""
        # حالة 1: دينار واحد
        res = tafqeet("1", "IQD", lang="ar", add_affix=False)
        self.assertEqual(res, "دينار عراقي")

        # حالة 2: ديناران
        res = tafqeet("2", "IQD", lang="ar", add_affix=False)
        self.assertEqual(res, "ديناران عراقيان")

        # حالة 3: جمع دنانير
        res = tafqeet("5", "IQD", lang="ar", add_affix=False)
        self.assertEqual(res, "خمسة دنانير عراقية")

        # حالة 4: تمييز منصوب
        res = tafqeet("25", "IQD", lang="ar", add_affix=False)
        self.assertEqual(res, "خمسة وعشرون ديناراً عراقياً")

        # حالة 5: كسور بالفلوس (250 فلس)
        res = tafqeet("1000.250", "IQD", lang="ar", add_affix=False)
        self.assertEqual(res, "ألف دينار عراقي ومئتان وخمسون فلساً")

    def test_english_conversion(self):
        """فحص التفقيط بالإنجليزية"""
        res = tafqeet("150.75", "USD", lang="en", add_affix=True)
        self.assertEqual(res, "One Hundred Fifty US Dollars and Seventy-Five Cents only.")

    def test_all_supported_currencies_in_both_languages(self):
        for code, currency in CURRENCY_DATA.items():
            decimals = currency["decimals"]
            fraction = "567" if decimals == 3 else "56"
            amount = f"1234.{fraction}"
            arabic = tafqeet(amount, code, lang="ar")
            english = tafqeet(amount, code, lang="en")
            self.assertIn(currency["ar"]["accusative"], arabic)
            self.assertIn(currency["en"]["plural"], english)
            self.assertTrue(arabic.endswith("فقط لا غير."))
            self.assertTrue(english.endswith("only."))

    def test_arabic_separators_and_zero_major_amount(self):
        result = tafqeet("١٬٥٠٠٫٢٥", "IQD", add_affix=False)
        self.assertEqual(
            result,
            "ألف وخمسمئة دينار عراقي ومئتان وخمسون فلساً",
        )
        self.assertEqual(
            tafqeet("0.250", "IQD", add_affix=False),
            "مئتان وخمسون فلساً",
        )

    def test_feminine_currency_subunit_agreement(self):
        self.assertEqual(
            tafqeet("0.05", "SAR", add_affix=False),
            "خمس هللات",
        )
        self.assertEqual(
            tafqeet("0.11", "SAR", add_affix=False),
            "إحدى عشرة هللةً",
        )

    def test_affix_order_and_currency_options(self):
        self.assertEqual(
            tafqeet("1", "IQD"),
            "دينار عراقي فقط لا غير.",
        )
        self.assertEqual(
            tafqeet("12.5", "USD", lang="en", add_affix=False, include_currency=False),
            "Twelve and Fifty",
        )
        self.assertEqual(
            tafqeet("0.75", "USD", add_affix=False, include_subunit=False),
            "صفر دولار أمريكي",
        )

    def test_decimal_precision_and_group_validation(self):
        self.assertEqual(tafqeet("1.2500", "IQD", add_affix=False), "دينار عراقي ومئتان وخمسون فلساً")
        self.assertEqual(
            tafqeet("1 234 567", "USD", lang="en", add_affix=False),
            "One Million Two Hundred Thirty-Four Thousand Five Hundred Sixty-Seven US Dollars",
        )
        with self.assertRaisesRegex(ValueError, "خانات عشرية"):
            tafqeet("1.0001", "IQD")
        with self.assertRaisesRegex(ValueError, "فواصل الآلاف"):
            tafqeet("12,34.50", "USD")
        with self.assertRaisesRegex(ValueError, "فواصل الآلاف"):
            tafqeet("1 2 3", "USD")
        with self.assertRaisesRegex(ValueError, "فاصلاً عشرياً"):
            tafqeet("1.2.3", "USD")

    def test_large_numbers(self):
        """فحص الملايين والمليارات"""
        res = tafqeet("1000000000", "USD", lang="ar", add_affix=False)
        self.assertEqual(res, "مليار دولار أمريكي")
        self.assertEqual(
            tafqeet("175968796845674", "IQD"),
            "مئة وخمسة وسبعون تريليوناً وتسعمئة وثمانية وستون ملياراً "
            "وسبعمئة وستة وتسعون مليوناً وثمانمئة وخمسة وأربعون ألفاً "
            "وستمئة وأربعة وسبعون ديناراً عراقياً فقط لا غير.",
        )
        self.assertEqual(
            tafqeet("1300808080", "IQD"),
            "مليار وثلاثمئة مليون وثمانمئة وثمانية آلاف وثمانون "
            "ديناراً عراقياً فقط لا غير.",
        )
        self.assertEqual(number_to_arabic_words(100), "مئة")
        self.assertEqual(number_to_arabic_words(300), "ثلاثمئة")
        self.assertEqual(number_to_arabic_words(800), "ثمانمئة")
        self.assertEqual(
            number_to_arabic_words(999_999_999_999_999),
            "تسعمئة وتسعة وتسعون تريليوناً وتسعمئة وتسعة وتسعون ملياراً "
            "وتسعمئة وتسعة وتسعون مليوناً وتسعمئة وتسعة وتسعون ألفاً "
            "وتسعمئة وتسعة وتسعون",
        )
        with self.assertRaisesRegex(ValueError, "الحد الأقصى"):
            tafqeet("1000000000000000", "IQD")

    def test_invalid_input(self):
        """فحص رفض المدخلات غير الرقمية"""
        with self.assertRaises(ValueError):
            tafqeet("12a5", "IQD")
        with self.assertRaises(ValueError):
            tafqeet("-12", "IQD")
        with self.assertRaises(ValueError):
            tafqeet("1e3", "IQD")
        with self.assertRaises(ValueError):
            tafqeet("1", "XXX")

if __name__ == "__main__":
    unittest.main()