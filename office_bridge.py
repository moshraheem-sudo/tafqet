# -*- coding: utf-8 -*-
"""
Python Bridge for TafqeetPro Office Add-ins.
Standard input/output JSON protocol with UTF-8 encoding.
"""

import io
import json
import os
import sys
from pathlib import Path

# Force stdout/stdin to UTF-8
sys.stdin = io.TextIOWrapper(sys.stdin.buffer, encoding="utf-8", errors="replace")
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace", line_buffering=True)

PROJECT_ROOT = Path(__file__).resolve().parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from currencies.currency_manager import CurrencyManager
from modules.tafqeet_service import TafqeetService
import tafqeet_engine


def main():
    currency_mgr = CurrencyManager()
    service = TafqeetService(currency_mgr)

    # Initial ready handshake
    print(json.dumps({"status": "ready", "version": "2.0"}, ensure_ascii=False), flush=True)

    while True:
        try:
            line = sys.stdin.readline()
            if not line:
                break
            line = line.strip()
            if not line:
                continue

            request = json.loads(line)
            action = request.get("action", "tafqeet")

            if action == "ping":
                response = {"status": "ok", "message": "pong"}

            elif action == "tafqeet":
                amount_str = str(request.get("amount", "")).strip()
                currency_code = str(request.get("currency", "IQD")).strip().upper()
                lang = str(request.get("lang", "ar")).strip()
                add_affix = bool(request.get("add_affix", True))
                include_currency = bool(request.get("include_currency", True))
                include_subunit = bool(request.get("include_subunit", True))
                grammatical_case = str(request.get("grammatical_case", "nominative"))

                try:
                    # النتيجة + بدائل إملائية محتملة (مائة/مائتان...) مع احتمالاتها
                    detailed = service.tafqeet_with_variants(
                        amount_str,
                        currency_code=currency_code,
                        lang=lang,
                        add_affix=add_affix,
                        include_currency=include_currency,
                        include_subunit=include_subunit,
                        grammatical_case=grammatical_case,
                    )
                    response = {
                        "status": "success",
                        "amount": amount_str,
                        "currency": currency_code,
                        "lang": lang,
                        "result": detailed["result"],
                        "variants": detailed["variants"],
                    }
                except Exception as ex:
                    response = {
                        "status": "error",
                        "amount": amount_str,
                        "error": str(ex),
                    }

            elif action == "batch":
                items = request.get("items", [])
                results = []
                for item in items:
                    amount_str = str(item.get("amount", "")).strip()
                    currency_code = str(item.get("currency", request.get("currency", "IQD"))).strip().upper()
                    lang = str(item.get("lang", request.get("lang", "ar"))).strip()
                    add_affix = bool(item.get("add_affix", request.get("add_affix", True)))
                    try:
                        res = service.tafqeet(
                            amount_str=amount_str,
                            currency_code=currency_code,
                            lang=lang,
                            add_affix=add_affix,
                        )
                        results.append({"status": "success", "amount": amount_str, "result": res})
                    except Exception as ex:
                        results.append({"status": "error", "amount": amount_str, "error": str(ex)})
                response = {"status": "success", "batch": results}

            elif action == "get_currencies":
                all_currencies = currency_mgr.get_all_currencies()
                curr_list = []
                for code, data in all_currencies.items():
                    ar_name = data.get("ar", {}).get("singular", code)
                    curr_list.append({"code": code, "name": ar_name, "decimals": data.get("decimals", 2)})
                response = {"status": "success", "currencies": curr_list}

            elif action == "exit":
                break

            else:
                response = {"status": "error", "error": f"Unknown action: {action}"}

            print(json.dumps(response, ensure_ascii=False), flush=True)

        except Exception as e:
            print(json.dumps({"status": "error", "error": str(e)}, ensure_ascii=False), flush=True)


if __name__ == "__main__":
    main()
