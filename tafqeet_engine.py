# -*- coding: utf-8 -*-
"""محرك محلي لتحويل الأعداد والمبالغ إلى كلمات عربية أو إنجليزية."""

import re

try:
    import linguistic_data as _LD
except ImportError:  # تشغيل من مجلد آخر (bridge)
    import os as _os, sys as _sys
    _sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
    import linguistic_data as _LD


CURRENCY_DATA = {
    "IQD": {
        "decimals": 3,
        "ar": {
            "singular": "دينار عراقي", "dual": "ديناران عراقيان",
            "plural": "دنانير عراقية", "accusative": "ديناراً عراقياً",
            "sub_singular": "فلس", "sub_dual": "فلسان",
            "sub_plural": "أفلاس", "sub_accusative": "فلساً",
        },
        "en": {
            "singular": "Iraqi Dinar", "plural": "Iraqi Dinars",
            "sub_singular": "Fils", "sub_plural": "Fils",
        },
    },
    "USD": {
        "decimals": 2,
        "ar": {
            "singular": "دولار أمريكي", "dual": "دولاران أمريكيان",
            "plural": "دولارات أمريكية", "accusative": "دولاراً أمريكياً",
            "sub_singular": "سنت", "sub_dual": "سنتان",
            "sub_plural": "سنتات", "sub_accusative": "سنتاً",
        },
        "en": {
            "singular": "US Dollar", "plural": "US Dollars",
            "sub_singular": "Cent", "sub_plural": "Cents",
        },
    },
    "EUR": {
        "decimals": 2,
        "ar": {
            "singular": "يورو", "dual": "يوروان",
            "plural": "يورو", "accusative": "يورو",
            "sub_singular": "سنت", "sub_dual": "سنتان",
            "sub_plural": "سنتات", "sub_accusative": "سنتاً",
        },
        "en": {
            "singular": "Euro", "plural": "Euros",
            "sub_singular": "Cent", "sub_plural": "Cents",
        },
    },
    "SAR": {
        "decimals": 2,
        "subunit_feminine": True,
        "ar": {
            "singular": "ريال سعودي", "dual": "ريالان سعوديان",
            "plural": "ريالات سعودية", "accusative": "ريالاً سعودياً",
            "sub_singular": "هللة", "sub_dual": "هللتان",
            "sub_plural": "هللات", "sub_accusative": "هللةً",
        },
        "en": {
            "singular": "Saudi Riyal", "plural": "Saudi Riyals",
            "sub_singular": "Halala", "sub_plural": "Halalas",
        },
    },
    "AED": {
        "decimals": 2,
        "ar": {
            "singular": "درهم إماراتي", "dual": "درهمان إماراتيان",
            "plural": "دراهم إماراتية", "accusative": "درهماً إماراتياً",
            "sub_singular": "فلس", "sub_dual": "فلسان",
            "sub_plural": "فلوس", "sub_accusative": "فلساً",
        },
        "en": {
            "singular": "UAE Dirham", "plural": "UAE Dirhams",
            "sub_singular": "Fils", "sub_plural": "Fils",
        },
    },
    "KWD": {
        "decimals": 3,
        "ar": {
            "singular": "دينار كويتي", "dual": "ديناران كويتيان",
            "plural": "دنانير كويتية", "accusative": "ديناراً كويتياً",
            "sub_singular": "فلس", "sub_dual": "فلسان",
            "sub_plural": "أفلاس", "sub_accusative": "فلساً",
        },
        "en": {
            "singular": "Kuwaiti Dinar", "plural": "Kuwaiti Dinars",
            "sub_singular": "Fils", "sub_plural": "Fils",
        },
    },
    "EGP": {
        "decimals": 2,
        "ar": {
            "singular": "جنيه مصري", "dual": "جنيهان مصريان",
            "plural": "جنيهات مصرية", "accusative": "جنيهاً مصرياً",
            "sub_singular": "قرش", "sub_dual": "قرشان",
            "sub_plural": "قروش", "sub_accusative": "قرشاً",
        },
        "en": {
            "singular": "Egyptian Pound", "plural": "Egyptian Pounds",
            "sub_singular": "Piaster", "sub_plural": "Piasters",
        },
    },
}

# الجداول اللغوية مصدرها الوحيد linguistic_data.py (مرفع/منصوب/مضاف/بدائل احتمالية).
AR_ONES = _LD.ONES
AR_ONES_FEMININE = _LD.ONES_FEMININE
AR_TENS_ONES_FEMININE = _LD.TENS_ONES_FEMININE
AR_TENS = _LD.TENS
AR_TEENS = _LD.TEENS
AR_TEENS_FEMININE = _LD.TEENS_FEMININE
AR_HUNDREDS = _LD.HUNDREDS
AR_SCALES = _LD.SCALES  # (مفرد, مثنى رفع, مثنى نصب/جر, جمع, تمييز منصوب)

EN_ONES = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine"]
EN_TEENS = ["Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"]
EN_TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]
EN_SCALES = ["", "Thousand", "Million", "Billion", "Trillion"]


def _translate_input_digits(text: str) -> str:
    mapping = str.maketrans({
        "٠": "0", "١": "1", "٢": "2", "٣": "3", "٤": "4",
        "٥": "5", "٦": "6", "٧": "7", "٨": "8", "٩": "9",
        "۰": "0", "۱": "1", "۲": "2", "۳": "3", "۴": "4",
        "۵": "5", "۶": "6", "۷": "7", "۸": "8", "۹": "9",
        "٫": ".", "٬": ",", "،": ",",
    })
    return text.translate(mapping)


def normalize_input_digits(text: str) -> str:
    """توحيد الأرقام العربية والفارسية والفواصل إلى صيغة قياسية."""
    return "".join(_translate_input_digits(text).split()).replace(",", "")


def format_amount_input(text: str, eastern: bool = False) -> str:
    """تنسيق قيمة الإدخال بفواصل آلاف مع الحفاظ على الكسور أثناء الكتابة."""
    translated = _translate_input_digits(text)
    compact = "".join(translated.split())
    if not compact:
        return ""

    sign = ""
    if compact[0] in "+-":
        sign, compact = compact[0], compact[1:]
    if compact.count(".") > 1 or not re.fullmatch(r"[\d,.]*", compact):
        return text

    integer, decimal_point, fraction = compact.partition(".")
    integer = integer.replace(",", "")
    if not integer and not decimal_point and not sign:
        return ""
    if not integer and sign:
        return sign
    if fraction and not fraction.isdigit():
        return text

    grouped = f"{int(integer):,}" if integer else "0"
    formatted = sign + grouped
    if decimal_point:
        formatted += f".{fraction}"
    if eastern:
        formatted = formatted.translate(
            str.maketrans("0123456789,.", "٠١٢٣٤٥٦٧٨٩٬٫")
        )
    return formatted


def _parse_amount(text: str, precision: int) -> tuple[int, int]:
    normalized = re.sub(r"\s+", ",", _translate_input_digits(text.strip()))
    if normalized.startswith("+"):
        normalized = normalized[1:]
    if not normalized or normalized.startswith("-"):
        raise ValueError("أدخل مبلغاً موجباً أو صفراً.")
    if normalized.count(".") > 1:
        raise ValueError("استخدم فاصلاً عشرياً واحداً فقط.")

    integer_text, separator, fraction_text = normalized.partition(".")
    if not integer_text:
        integer_text = "0"
    if not re.fullmatch(r"(?:\d+|\d{1,3}(?:,\d{3})+)", integer_text):
        raise ValueError("صيغة الرقم غير صحيحة؛ تحقق من فواصل الآلاف.")
    if separator and fraction_text and not fraction_text.isdigit():
        raise ValueError("الخانات بعد الفاصلة العشرية يجب أن تكون أرقاماً.")
    if separator and not fraction_text:
        raise ValueError("أدخل أرقاماً بعد الفاصلة العشرية.")

    integer_digits = integer_text.replace(",", "")
    integer_part = int(integer_digits)
    if integer_part > 999_999_999_999_999:
        raise ValueError("الحد الأقصى المدعوم هو 999,999,999,999,999.")
    if len(fraction_text) > precision and any(char != "0" for char in fraction_text[precision:]):
        raise ValueError(f"هذه العملة تدعم حتى {precision} خانات عشرية فقط.")
    fraction_part = int(fraction_text[:precision].ljust(precision, "0") or "0")
    return integer_part, fraction_part


def _arabic_group_to_words(number: int, feminine_count: bool = False,
                             grammatical_case: str = "nominative", mudaf: bool = False) -> str:
    """كلمات مجموعة 0-999 مع مراعاة الحالة الإعرابية وصيغة المضاف للمثنى."""
    oblique = grammatical_case == "oblique"
    words = []
    hundreds, remainder = divmod(number, 100)
    if hundreds:
        if hundreds == 2 and mudaf:
            words.append(_LD.HUNDREDS_MUDAF[2])  # مائتا ألفٍ...
        elif hundreds == 2 and oblique:
            words.append(_LD.HUNDREDS_OBLIQUE[2])  # مئتين
        else:
            words.append(AR_HUNDREDS[hundreds])
    if remainder:
        if remainder < 10:
            table = (_LD.ONES_FEMININE_OBLIQUE if oblique else _LD.ONES_FEMININE) if feminine_count \
                else (_LD.ONES_OBLIQUE if oblique else AR_ONES)
            words.append(table[remainder])
        elif remainder < 20:
            table = (_LD.TEENS_FEMININE_OBLIQUE if oblique else AR_TEENS_FEMININE) if feminine_count \
                else (_LD.TEENS_OBLIQUE if oblique else AR_TEENS)
            words.append(table[remainder - 10])
        else:
            tens, ones = divmod(remainder, 10)
            tens_table = _LD.TENS_OBLIQUE if oblique else AR_TENS
            if ones:
                table = (_LD.TENS_ONES_FEMININE_OBLIQUE if oblique else AR_TENS_ONES_FEMININE) if feminine_count \
                    else (_LD.ONES_OBLIQUE if oblique else AR_ONES)
                words.append(f"{table[ones]} و{tens_table[tens]}")
            else:
                words.append(tens_table[tens])
    return " و".join(words)


def number_to_arabic_words(number: int, feminine_count: bool = False,
                           grammatical_case: str = "nominative") -> str:
    """
    تحويل عدد صحيح حتى 999,999,999,999,999 إلى كلمات عربية.
    grammatical_case: 'nominative' (رفع) أو 'oblique' (نصب/جرّ).
    ملاحظة المضاف: 200,000 تُقال «مائتا ألفاً» لا «مئتان ألفاً» لأن المثنى
    يحذف نونه قبل المضاف إليه — تُعالج هنا آلياً بـ mudaf=True للعدد 200 بالضبط.
    """
    if grammatical_case not in ("nominative", "oblique"):
        raise ValueError("الحالة الإعرابية يجب أن تكون nominative أو oblique.")
    oblique = grammatical_case == "oblique"
    if number == 0:
        return "صفر"
    if number < 0 or number > 999_999_999_999_999:
        raise ValueError("العدد خارج النطاق المدعوم.")

    parts = []
    scale_index = 0
    while number:
        chunk = number % 1000
        if chunk:
            chunk_text = _arabic_group_to_words(
                chunk, feminine_count=feminine_count and scale_index == 0,
                grammatical_case=grammatical_case,
                mudaf=(scale_index > 0 and chunk == 200),
            )
            scale = AR_SCALES[scale_index]
            if scale_index == 0:
                parts.append(chunk_text)
            elif chunk == 1:
                parts.append(scale[0])
            elif chunk == 2:
                parts.append(scale[2] if oblique else scale[1])  # ألفان/ألفين
            elif 3 <= chunk % 100 <= 10:
                parts.append(f"{chunk_text} {scale[3]}")
            elif chunk % 100 == 0:
                # مئة/مائتا + مفرد المقياس (مئة ألف، مائتا ألف) — اصطلاح المحرك الحالي
                parts.append(f"{chunk_text} {scale[0]}")
            else:
                parts.append(f"{chunk_text} {scale[4]}")
        number //= 1000
        scale_index += 1
    return " و".join(reversed(parts))


def _english_group_to_words(number: int) -> str:
    words = []
    hundreds, remainder = divmod(number, 100)
    if hundreds:
        words.append(f"{EN_ONES[hundreds]} Hundred")
    if remainder:
        if remainder < 10:
            words.append(EN_ONES[remainder])
        elif remainder < 20:
            words.append(EN_TEENS[remainder - 10])
        else:
            tens, ones = divmod(remainder, 10)
            words.append(f"{EN_TENS[tens]}-{EN_ONES[ones]}" if ones else EN_TENS[tens])
    return " ".join(words)


def number_to_english_words(number: int) -> str:
    """تحويل عدد صحيح حتى 999,999,999,999,999 إلى كلمات إنجليزية."""
    if number == 0:
        return "Zero"
    if number < 0 or number > 999_999_999_999_999:
        raise ValueError("Number is outside the supported range.")
    parts = []
    scale_index = 0
    while number:
        chunk = number % 1000
        if chunk:
            group = _english_group_to_words(chunk)
            scale = EN_SCALES[scale_index]
            parts.append(f"{group} {scale}".strip())
        number //= 1000
        scale_index += 1
    return " ".join(reversed(parts))


def _arabic_currency_unit(amount: int, currency: dict, is_subunit: bool,
                          grammatical_case: str = "nominative") -> str:
    key = "sub_" if is_subunit else ""
    forms = currency["ar"]
    if amount == 2:
        dual = forms.get(f"{key}dual", forms[f"{key}singular"])
        # ديناران عراقيان (رفع) -> دينارين عراقيين (نصب/جرّ)
        return _LD.oblique_dual_phrase(dual) if grammatical_case == "oblique" else dual
    if 3 <= amount % 100 <= 10:
        return forms[f"{key}plural"]
    if 11 <= amount % 100 <= 99:
        return forms[f"{key}accusative"]
    return forms[f"{key}singular"]


def tafqeet(
    amount_str: str,
    currency_code: str = "IQD",
    lang: str = "ar",
    add_affix: bool = True,
    include_currency: bool = True,
    include_subunit: bool = True,
    grammatical_case: str = "nominative",
    spelling_style: str = "standard",
) -> str:
    """
    تفقيط مبلغ محلياً، مع تحقق دقيق من الصيغة والدقة العشرية للعملة.
    grammatical_case: 'nominative' (مئتان/عشرون/ألفان) أو 'oblique' (مئتين/عشرين/ألفين)
    spelling_style: 'standard' (مئة/مئتان — الافتراضي) أو 'modern' (مائة/مائتان)
    """
    if grammatical_case not in ("nominative", "oblique"):
        raise ValueError("الحالة الإعرابية يجب أن تكون nominative أو oblique.")
    if spelling_style not in ("standard", "modern"):
        raise ValueError("أسلوب الرسم يجب أن يكون standard أو modern.")
    if not isinstance(amount_str, str):
        raise ValueError("أدخل المبلغ كنص رقمي.")
    if not amount_str.strip():
        return ""

    currency_code = currency_code.upper()
    currency = CURRENCY_DATA.get(currency_code)
    if currency is None:
        raise ValueError(f"العملة {currency_code} غير مدعومة.")
    if lang not in ("ar", "en"):
        raise ValueError("اللغة المختارة غير مدعومة (اختر 'ar' أو 'en').")

    integer_part, fraction_part = _parse_amount(amount_str, currency["decimals"])
    subunit_enabled = include_subunit and fraction_part > 0
    show_major = integer_part > 0 or not subunit_enabled
    result_parts = []

    if lang == "ar":
        for value, is_subunit in ((integer_part, False), (fraction_part, True)):
            if is_subunit and not subunit_enabled:
                continue
            if not is_subunit and integer_part == 0 and subunit_enabled:
                continue
            if value == 0 and is_subunit:
                continue
            words = number_to_arabic_words(
                value,
                feminine_count=is_subunit and currency.get("subunit_feminine", False),
                grammatical_case=grammatical_case,
            )
            unit = (_arabic_currency_unit(value, currency, is_subunit, grammatical_case)
                    if include_currency else "")
            if value in (1, 2) and unit:
                result_parts.append(unit)
            else:
                result_parts.append(" ".join(part for part in (words, unit) if part))
        if not show_major and not result_parts:
            result_parts.append("صفر")
        result = " و".join(result_parts)
        if spelling_style == "modern":
            for word, variants in _LD.SPELLING_VARIANTS.items():
                if len(variants) > 1:
                    result = result.replace(word, variants[1][0])
        return f"{result} فقط لا غير." if add_affix else result

    english_currency = currency["en"]
    for value, is_subunit in ((integer_part, False), (fraction_part, True)):
        if is_subunit and not subunit_enabled:
            continue
        if not is_subunit and integer_part == 0 and subunit_enabled:
            continue
        if value == 0 and is_subunit:
            continue
        words = number_to_english_words(value)
        if include_currency:
            key = "sub_" if is_subunit else ""
            unit = english_currency[f"{key}singular" if value == 1 else f"{key}plural"]
            words = f"{words} {unit}"
        result_parts.append(words)
    if not show_major and not result_parts:
        result_parts.append("Zero")
    result = " and ".join(result_parts)
    return f"{result} only." if add_affix else result


def tafqeet_with_variants(amount_str: str, currency_code: str = "IQD", lang: str = "ar",
                          add_affix: bool = True, include_currency: bool = True,
                          include_subunit: bool = True, grammatical_case: str = "nominative") -> dict:
    """
    التفقيط الأساسي + البدائل الإملائية المحتملة (مائة/مائتان...) مع احتمالاتها.
    يعيد: {"result": str, "probability": 1.0, "variants": [{"result":..., "probability":...}]}
    البدائل تظهر فقط عندما يوجد رسم بديل صحيح فعلاً في النتيجة.
    """
    result = tafqeet(amount_str, currency_code, lang=lang, add_affix=add_affix,
                     include_currency=include_currency, include_subunit=include_subunit,
                     grammatical_case=grammatical_case)
    variants = _LD.spelling_alternatives(result) if lang == "ar" and result else []
    return {"result": result, "probability": 1.0, "variants": variants}


def format_digits(text: str, eastern: bool = False) -> str:
    """تنسيق الأرقام في نص العرض دون تغيير ترتيب أي خانة."""
    if not eastern:
        return text
    return text.translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))
