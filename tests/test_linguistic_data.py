# -*- coding: utf-8 -*-
"""اختبارات طبقة البيانات اللغوية: إعراب، مضاف، بدائل احتمالية، شمول الأعداد."""
import unittest

import linguistic_data as ld
from tafqeet_engine import number_to_arabic_words, tafqeet, tafqeet_with_variants


class TestLinguisticData(unittest.TestCase):
    def test_data_integrity(self):
        ld.validate_data()  # مجموع الاحتمالات = 1، أطوال الجداول، مثنى سليم

    def test_nominative_duals(self):
        self.assertEqual(number_to_arabic_words(2), "اثنان")
        self.assertEqual(number_to_arabic_words(12), "اثنا عشر")
        self.assertEqual(number_to_arabic_words(20), "عشرون")
        self.assertEqual(number_to_arabic_words(22), "اثنان وعشرون")
        self.assertEqual(number_to_arabic_words(200), "مئتان")
        self.assertEqual(number_to_arabic_words(2000), "ألفان")
        self.assertEqual(number_to_arabic_words(2000000), "مليونان")

    def test_oblique_duals(self):
        self.assertEqual(number_to_arabic_words(2, grammatical_case="oblique"), "اثنين")
        self.assertEqual(number_to_arabic_words(12, grammatical_case="oblique"), "اثني عشر")
        self.assertEqual(number_to_arabic_words(12, feminine_count=True, grammatical_case="oblique"), "اثنتي عشرة")
        self.assertEqual(number_to_arabic_words(20, grammatical_case="oblique"), "عشرين")
        self.assertEqual(number_to_arabic_words(22, grammatical_case="oblique"), "اثنين وعشرين")
        self.assertEqual(number_to_arabic_words(200, grammatical_case="oblique"), "مئتين")
        self.assertEqual(number_to_arabic_words(2000, grammatical_case="oblique"), "ألفين")
        self.assertEqual(number_to_arabic_words(2000000, grammatical_case="oblique"), "مليونين")

    def test_mudaf_dual_200_thousand(self):
        # 200,000: المثنى يحذف النون قبل المضاف إليه في الحالتين
        self.assertEqual(number_to_arabic_words(200000), "مائتا ألف")
        self.assertEqual(number_to_arabic_words(200000, grammatical_case="oblique"), "مائتا ألف")
        self.assertIn("مائتا ألف", tafqeet("200000", "IQD", add_affix=False))

    def test_oblique_currency_dual(self):
        self.assertEqual(tafqeet("2", "IQD", add_affix=False), "ديناران عراقيان")
        self.assertEqual(tafqeet("2", "IQD", add_affix=False, grammatical_case="oblique"), "دينارين عراقيين")
        self.assertTrue(tafqeet("200", "IQD", add_affix=False, grammatical_case="oblique").startswith("مئتين"))

    def test_spelling_variants_with_probabilities(self):
        out = tafqeet_with_variants("200", "IQD", add_affix=False)
        self.assertEqual(out["result"], "مئتان دينار عراقي")
        probs = {v["result"]: v["probability"] for v in out["variants"]}
        self.assertEqual(probs["مائتان دينار عراقي"], 0.30)
        # لا بديل عندما لا توجد كلمة ذات رسمين (88 من سكرينشوت المستخدم)
        self.assertEqual(tafqeet_with_variants("88", "IQD", add_affix=False)["variants"], [])
        out300 = tafqeet_with_variants("300", "IQD", add_affix=False)
        self.assertEqual(out300["variants"][0]["probability"], 0.15)
        self.assertIn("ثلاثمائة", out300["variants"][0]["result"])

    def test_modern_spelling_style(self):
        self.assertEqual(tafqeet("100", "IQD", add_affix=False, spelling_style="modern"), "مائة دينار عراقي")
        self.assertEqual(tafqeet("100", "IQD", add_affix=False), "مئة دينار عراقي")

    def test_exhaustive_small_numbers_both_cases(self):
        for case in ("nominative", "oblique"):
            for n in range(0, 2500):
                words = number_to_arabic_words(n, grammatical_case=case)
                self.assertTrue(words.strip(), f"{n}/{case}")
                self.assertNotIn("  ", words)
        for n in (9999, 200200, 202020, 999999999999999):
            for case in ("nominative", "oblique"):
                self.assertTrue(number_to_arabic_words(n, grammatical_case=case).strip())


if __name__ == "__main__":
    unittest.main()
