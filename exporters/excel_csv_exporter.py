# -*- coding: utf-8 -*-
"""
Excel (openpyxl) and CSV exporters & importers for TafqeetPro batch processing.
Supports full Arabic UTF-8 encoding with BOM for flawless Excel CSV opening.
"""

import csv
import re
from itertools import chain
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from docx import Document
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


class ExcelCSVExporter:
    """Handles Excel and CSV import and export for single and batch records."""

    @staticmethod
    def export_excel(
        output_path: str or Path,
        records: List[Dict[str, Any]],
        sheet_title: str = "Tafqeet Report",
    ) -> bool:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet_title
        ws.sheet_view.rightToLeft = True

        headers = ["ت", "المبلغ رقماً", "العملة", "المبلغ كتابة (فقط لا غير)", "ملاحظات / التاريخ"]
        ws.append(headers)

        header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
        header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
        center_align = Alignment(horizontal="center", vertical="center")
        right_align = Alignment(horizontal="right", vertical="center")

        thin_border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1"),
        )

        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center_align

        for idx, rec in enumerate(records, start=1):
            amount_val = rec.get("formatted_amount") or rec.get("raw_amount", "")
            curr = rec.get("currency_code", "")
            tafqeet_text = rec.get("result_text", "")
            notes = rec.get("notes") or rec.get("created_at", "")

            row_data = [idx, amount_val, curr, tafqeet_text, notes]
            ws.append(row_data)

            row_idx = idx + 1
            for col_idx in range(1, len(row_data) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = Font(name="Segoe UI", size=10)
                cell.border = thin_border
                cell.alignment = right_align if col_idx == 4 else center_align

        # Auto fit column widths
        col_widths = {1: 8, 2: 20, 3: 12, 4: 55, 5: 25}
        for col_idx, width in col_widths.items():
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

        wb.save(str(output_path))
        return True

    @staticmethod
    def export_csv(
        output_path: str or Path,
        records: List[Dict[str, Any]],
    ) -> bool:
        # Use utf-8-sig so Excel on Windows recognizes Arabic characters immediately
        with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["ت", "المبلغ رقماً", "العملة", "المبلغ كتابة", "ملاحظات"])
            for idx, rec in enumerate(records, start=1):
                amount_val = rec.get("formatted_amount") or rec.get("raw_amount", "")
                curr = rec.get("currency_code", "")
                tafqeet_text = rec.get("result_text", "")
                notes = rec.get("notes") or rec.get("created_at", "")
                writer.writerow([idx, amount_val, curr, tafqeet_text, notes])
        return True

    @staticmethod
    def import_file(file_path: str or Path) -> List[Tuple[str, str, str]]:
        """Read every monetary value from spreadsheet cells or Word text."""
        path = Path(file_path)
        ext = path.suffix.lower()
        results: List[Tuple[str, str, str]] = []
        number = re.compile(r"(?<![\w\d])[+\-]?[0-9٠-٩۰-۹]+(?:[,٬][0-9٠-٩۰-۹]{3})*(?:[.٫][0-9٠-٩۰-۹]+)?(?![\w\d])")
        codes = re.compile(r"\b(?:IQD|USD|EUR|SAR|AED|KWD|EGP|GBP|TRY)\b", re.I)
        currency_names = (
            ("دولار", "USD"), ("dollar", "USD"), ("$", "USD"),
            ("يورو", "EUR"), ("euro", "EUR"), ("€", "EUR"),
            ("ريال سعودي", "SAR"), ("درهم", "AED"),
            ("دينار كويتي", "KWD"), ("جنيه مصري", "EGP"),
            ("دينار", "IQD"), ("د.ع", "IQD"),
        )

        def values(value):
            if isinstance(value, bool) or value is None:
                return []
            if isinstance(value, (int, float, Decimal)):
                return [str(value)]
            text = str(value).strip()
            return [m.group() for m in number.finditer(text)]

        def currency(text):
            match = codes.search(str(text))
            if match:
                return match.group().upper()
            lowered = str(text).lower()
            return next((code for label, code in currency_names if label in lowered), "")

        if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
            wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
            try:
                for ws in wb.worksheets:
                    rows = ws.iter_rows(values_only=True)
                    first = next(rows, None)
                    if not first:
                        continue
                    headings = [str(v or "").strip().lower() for v in first]
                    amount_cols = [i for i, h in enumerate(headings) if any(k in h for k in ("مبلغ", "سعر", "قيمة", "amount", "price", "total"))]
                    data_rows = enumerate(rows, 2) if amount_cols else enumerate(chain((first,), rows), 1)
                    for row_number, row in data_rows:
                        if not row:
                            continue
                        curr = next((currency(v) for v in row if currency(v)), "")
                        columns = amount_cols or range(len(row))
                        for col in columns:
                            if col >= len(row):
                                continue
                            if not amount_cols and col == 0 and len(row) > 1 and str(row[0]) == str(row_number - 1) and any(values(v) for v in row[1:]):
                                continue
                            for amount in values(row[col]):
                                results.append((amount, curr, f"{ws.title}!{openpyxl.utils.get_column_letter(col + 1)}{row_number}"))
            finally:
                wb.close()
        elif ext in (".csv", ".txt"):
            rows = []
            for enc in ("utf-8-sig", "windows-1256", "latin-1"):
                try:
                    with open(path, "r", encoding=enc) as f:
                        rows = list(csv.reader(f))
                    break
                except UnicodeDecodeError:
                    continue
            if not rows:
                return []
            headings = [v.strip().lower() for v in rows[0]]
            amount_cols = [i for i, h in enumerate(headings) if any(k in h for k in ("مبلغ", "سعر", "قيمة", "amount", "price", "total"))]
            for row_number, row in enumerate(rows[1:] if amount_cols else rows, 2 if amount_cols else 1):
                curr = next((currency(v) for v in row if currency(v)), "")
                for col in (amount_cols or range(len(row))):
                    if col >= len(row):
                        continue
                    if not amount_cols and col == 0 and len(row) > 1 and row[0] == str(row_number - 1) and any(values(v) for v in row[1:]):
                        continue
                    for amount in values(row[col]):
                        results.append((amount, curr, f"CSV:{row_number}:{col + 1}"))
        elif ext == ".docx":
            doc = Document(str(path))
            texts = [p.text for p in doc.paragraphs]
            for table in doc.tables:
                texts.extend(cell.text for row in table.rows for cell in row.cells)
            for index, content in enumerate(texts, 1):
                curr = currency(content)
                for amount in values(content):
                    results.append((amount, curr, f"Word:{index}"))
        else:
            raise ValueError("صيغة الملف غير مدعومة؛ استخدم DOCX أو XLSX أو CSV.")
        return results
