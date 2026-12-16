# -*- coding: utf-8 -*-
"""
Custom currency manager for TafqeetPro.
Stores custom currencies in a local JSON file (writable, persistent across EXE runs).
Merges custom currencies cleanly with original CURRENCY_DATA at runtime
WITHOUT modifying the original CURRENCY_DATA definition in tafqeet_engine.py.
"""

import json
from pathlib import Path
from typing import Any, Dict, Optional

from database.db_manager import get_app_data_dir
from tafqeet_engine import CURRENCY_DATA as BASE_CURRENCY_DATA


def get_custom_currencies_file() -> Path:
    return get_app_data_dir() / "custom_currencies.json"


class CurrencyManager:
    """Manages custom user-defined currencies stored in JSON."""

    def __init__(self, json_path: Optional[Path] = None):
        self.json_path = json_path or get_custom_currencies_file()
        self.custom_currencies: Dict[str, Dict[str, Any]] = {}
        self.load()

    def load(self) -> Dict[str, Dict[str, Any]]:
        if self.json_path.exists():
            try:
                with open(self.json_path, "r", encoding="utf-8") as f:
                    self.custom_currencies = json.load(f)
            except Exception:
                self.custom_currencies = {}
        else:
            self.custom_currencies = {}
        return self.custom_currencies

    def save(self):
        self.json_path.parent.mkdir(parents=True, exist_ok=True)
        with open(self.json_path, "w", encoding="utf-8") as f:
            json.dump(self.custom_currencies, f, ensure_ascii=False, indent=2)

    def add_or_update(
        self,
        code: str,
        decimals: int,
        ar_singular: str,
        ar_dual: str,
        ar_plural: str,
        ar_accusative: str,
        ar_sub_singular: str,
        ar_sub_dual: str,
        ar_sub_plural: str,
        ar_sub_accusative: str,
        en_singular: str = "",
        en_plural: str = "",
        en_sub_singular: str = "",
        en_sub_plural: str = "",
        subunit_feminine: bool = False,
    ):
        code = code.strip().upper()
        if not code:
            raise ValueError("رمز العملة مطلوب.")

        data: Dict[str, Any] = {
            "decimals": int(decimals),
            "subunit_feminine": bool(subunit_feminine),
            "ar": {
                "singular": ar_singular.strip(),
                "dual": ar_dual.strip() or ar_singular.strip(),
                "plural": ar_plural.strip() or ar_singular.strip(),
                "accusative": ar_accusative.strip() or ar_singular.strip(),
                "sub_singular": ar_sub_singular.strip(),
                "sub_dual": ar_sub_dual.strip() or ar_sub_singular.strip(),
                "sub_plural": ar_sub_plural.strip() or ar_sub_singular.strip(),
                "sub_accusative": ar_sub_accusative.strip() or ar_sub_singular.strip(),
            },
            "en": {
                "singular": en_singular.strip() or code,
                "plural": en_plural.strip() or f"{code}s",
                "sub_singular": en_sub_singular.strip() or "Cent",
                "sub_plural": en_sub_plural.strip() or "Cents",
            },
            "is_custom": True,
        }
        self.custom_currencies[code] = data
        self.save()

    def remove(self, code: str) -> bool:
        code = code.strip().upper()
        if code in self.custom_currencies:
            del self.custom_currencies[code]
            self.save()
            return True
        return False

    def is_base_currency(self, code: str) -> bool:
        return code.strip().upper() in BASE_CURRENCY_DATA

    def get_all_currencies(self) -> Dict[str, Dict[str, Any]]:
        """Returns merged dictionary: base currencies + custom currencies."""
        merged = {}
        for k, v in BASE_CURRENCY_DATA.items():
            merged[k] = {**v, "is_custom": False}
        for k, v in self.custom_currencies.items():
            merged[k] = v
        return merged
