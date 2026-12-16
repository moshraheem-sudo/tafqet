from pathlib import Path

from docx import Document
from openpyxl import Workbook

from exporters.excel_csv_exporter import ExcelCSVExporter
from currencies.currency_manager import CurrencyManager
from modules.tafqeet_service import TafqeetService


def test_imports_prices_from_all_sheets_and_word(tmp_path: Path):
    book = Workbook()
    first = book.active
    first.append(["ت", "السعر", "العملة"])
    first.append([1, 1500.25, "USD"])
    second = book.create_sheet("عقد")
    second.append(["قيمة", "ملاحظات"])
    second.append(["٢٬٥٠٠٫٥٠", "دفعة"])
    xlsx = tmp_path / "prices.xlsx"
    book.save(xlsx)

    rows = ExcelCSVExporter.import_file(xlsx)
    assert [(amount, curr) for amount, curr, _ in rows] == [("1500.25", "USD"), ("٢٬٥٠٠٫٥٠", "")]

    document = Document()
    document.add_paragraph("القيمة 1,500.50 USD والضريبة 25")
    docx = tmp_path / "prices.docx"
    document.save(docx)
    rows = ExcelCSVExporter.import_file(docx)
    assert [amount for amount, _, _ in rows] == ["1,500.50", "25"]


def test_negative_accounting_price(tmp_path: Path):
    service = TafqeetService(CurrencyManager(tmp_path / "currencies.json"))
    assert service.tafqeet("(1,500.25)", "IQD").startswith("سالب ألف وخمسمئة")
