# -*- coding: utf-8 -*-
"""
Tafqeet Service adapter:
يوحّد العملات الأساسية من tafqeet_engine.py والعملات المخصصة من CurrencyManager.
الحالة الإعرابية (مئتان/مئتين، عشرون/عشرين، ألفان/ألفين، مائتا ألف...) تُحسب
داخل المحرك نفسه من linguistic_data.py — لا استبدالات نصية هشّة هنا بعد الآن.
"""

from currencies.currency_manager import CurrencyManager
import tafqeet_engine


class TafqeetService:
    """Service wrapper combining base tafqeet engine and custom currency definitions."""

    def __init__(self, currency_manager: CurrencyManager):
        self.currency_manager = currency_manager

    def tafqeet(
        self,
        amount_str: str,
        currency_code: str = "IQD",
        lang: str = "ar",
        add_affix: bool = True,
        include_currency: bool = True,
        include_subunit: bool = True,
        grammatical_case: str = "nominative",
    ) -> str:
        if grammatical_case not in ("nominative", "oblique"):
            raise ValueError("الحالة الإعرابية غير مدعومة.")
        currency_code = currency_code.upper()
        amount_str = str(amount_str).strip()
        negative = amount_str.startswith("-") or (amount_str.startswith("(") and amount_str.endswith(")"))
        if negative:
            amount_str = amount_str[1:-1] if amount_str.startswith("(") else amount_str[1:]
            amount_str = amount_str.strip()

        # تسجيل العملة المخصصة في المحرك مؤقتاً إن لزم (يبقى مسجلاً للنداءات اللاحقة)
        all_curr = self.currency_manager.get_all_currencies()
        if currency_code not in tafqeet_engine.CURRENCY_DATA:
            if currency_code not in all_curr:
                raise ValueError(f"العملة {currency_code} غير مدعومة.")
            tafqeet_engine.CURRENCY_DATA[currency_code] = all_curr[currency_code]

        result = tafqeet_engine.tafqeet(
            amount_str=amount_str,
            currency_code=currency_code,
            lang=lang,
            add_affix=add_affix,
            include_currency=include_currency,
            include_subunit=include_subunit,
            grammatical_case=grammatical_case,
        )
        return (("سالب " if lang == "ar" else "Minus ") if negative else "") + result

    def tafqeet_with_variants(self, amount_str: str, **kwargs) -> dict:
        """النتيجة الأساسية + البدائل الإملائية المحتملة مع احتمالاتها (عبر الجسر)."""
        grammatical_case = kwargs.get("grammatical_case", "nominative")
        result_str = self.tafqeet(amount_str, **kwargs)
        # البدائل تُبنى من النص النهائي (بعد «سالب» إن وُجد) بنفس احتمال المحرك
        import linguistic_data as ld
        negative_prefix = result_str[:5] if result_str.startswith("سالب ") else ""
        core = result_str[len(negative_prefix):]
        variants = [{"result": negative_prefix + v["result"], "probability": v["probability"]}
                    for v in ld.spelling_alternatives(core)] if kwargs.get("lang", "ar") == "ar" else []
        return {"result": result_str, "probability": 1.0, "variants": variants,
                "grammatical_case": grammatical_case}
