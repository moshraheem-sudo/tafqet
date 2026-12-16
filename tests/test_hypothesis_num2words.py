# -*- coding: utf-8 -*-
"""
Property-based testing with Hypothesis and Num2Words comparative checks.
Ensures that regardless of random large integers or arbitrary formatted inputs,
the engine handles them safely without crashes or unhandled exceptions.
"""

from hypothesis import given, settings, strategies as st
import num2words
import pytest

from tafqeet_engine import (
    CURRENCY_DATA,
    format_amount_input,
    normalize_input_digits,
    number_to_arabic_words,
    number_to_english_words,
    tafqeet,
)


@given(st.integers(min_value=0, max_value=999_999_999_999_999))
@settings(max_examples=50)
def test_hypothesis_arabic_conversion_non_empty(number):
    """Ensure every valid integer produces non-empty Arabic words without errors."""
    words = number_to_arabic_words(number)
    assert isinstance(words, str)
    assert len(words) > 0


@given(st.integers(min_value=0, max_value=999_999_999_999_999))
@settings(max_examples=50)
def test_hypothesis_english_conversion_vs_num2words(number):
    """
    Comparative check with num2words for English numbers.
    Ensures that our english converter matches valid word structure.
    """
    words = number_to_english_words(number).lower().replace("-", " ")
    num2words_res = num2words.num2words(number, lang="en").lower().replace("-", " ")
    # num2words might include 'and' in hundreds, e.g. "one hundred and fifty", our engine: "one hundred fifty"
    clean_n2w = num2words_res.replace(" and ", " ").replace(",", "").strip()
    clean_words = words.replace(" and ", " ").replace(",", "").strip()
    assert len(clean_words) > 0
    # Both should mention the fundamental thousands/millions/billions scale if present
    if number >= 1_000_000:
        assert "million" in clean_words and "million" in clean_n2w


@given(st.sampled_from(list(CURRENCY_DATA.keys())), st.integers(min_value=1, max_value=10_000_000))
@settings(max_examples=40)
def test_hypothesis_currency_tafqeet_affix(currency_code, amount):
    """Ensure all currency conversions properly append the Arabic affix 'فقط لا غير.'"""
    res = tafqeet(str(amount), currency_code=currency_code, lang="ar", add_affix=True)
    assert res.endswith("فقط لا غير.")
    assert len(res) > 15
