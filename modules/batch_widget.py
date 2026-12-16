# -*- coding: utf-8 -*-
"""
Batch Tafqeet (التفقيط الجماعي) UI Module for TafqeetPro.
Features:
- Import Excel and CSV files containing batches of numbers.
- Manual entry/paste of multiple amounts.
- Process batch with custom or base currencies.
- Displays numeric amount, currency, result text, and error indicators per row.
- Export batch results to Excel (.xlsx) and CSV with proper Arabic encoding.
- Export formal report to PDF and Word DOCX templates.
"""

from datetime import date
from pathlib import Path
from typing import Callable, List

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from exporters.docx_exporter import DocxExporter
from exporters.excel_csv_exporter import ExcelCSVExporter
from exporters.pdf_exporter import PDFExporter


class BatchTafqeetWidget(QWidget):
    """Batch processing widget for bulk amounts tafqeet."""

    def __init__(self, tafqeet_func: Callable, parent=None):
        super().__init__(parent)
        self.tafqeet_func = tafqeet_func
        self.batch_rows = []
        self._build_ui()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # Control card
        ctrl_card = QFrame()
        ctrl_card.setObjectName("card")
        c_layout = QVBoxLayout(ctrl_card)
        c_layout.setContentsMargins(14, 12, 14, 12)
        c_layout.setSpacing(8)

        title = QLabel("التفقيط الجماعي للمبالغ المالية")
        title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        c_layout.addWidget(title)

        row1 = QHBoxLayout()
        row1.setSpacing(8)

        self.btn_import_excel = QPushButton("📥 استيراد Word / Excel / CSV")
        self.btn_import_excel.setObjectName("secondary")
        self.btn_import_excel.clicked.connect(self._import_file)
        row1.addWidget(self.btn_import_excel)

        self.btn_add_row = QPushButton("➕ إضافة صف")
        self.btn_add_row.setObjectName("secondary")
        self.btn_add_row.clicked.connect(self._add_empty_row)
        row1.addWidget(self.btn_add_row)

        self.btn_clear_table = QPushButton("مسح الكل")
        self.btn_clear_table.setObjectName("danger")
        self.btn_clear_table.clicked.connect(self._clear_all)
        row1.addWidget(self.btn_clear_table)

        row1.addStretch()

        row1.addWidget(QLabel("العملة الافتراضية:"))
        self.combo_default_currency = QComboBox()
        row1.addWidget(self.combo_default_currency)

        row1.addWidget(QLabel("اللغة:"))
        self.combo_batch_lang = QComboBox()
        self.combo_batch_lang.addItem("العربية", "ar")
        self.combo_batch_lang.addItem("English", "en")
        row1.addWidget(self.combo_batch_lang)

        self.btn_process = QPushButton("⚡ تفقيط الدفعة الآن")
        self.btn_process.setObjectName("success")
        self.btn_process.clicked.connect(self._process_batch)
        row1.addWidget(self.btn_process)

        c_layout.addLayout(row1)

        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setFixedHeight(8)
        c_layout.addWidget(self.progress_bar)

        layout.addWidget(ctrl_card)

        # Table Card
        t_card = QFrame()
        t_card.setObjectName("card")
        t_layout = QVBoxLayout(t_card)
        t_layout.setContentsMargins(14, 12, 14, 12)
        t_layout.setSpacing(8)

        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels([
            "ت", "المبلغ رقماً", "العملة", "نتيجة التفقيط", "الحالة / خطأ"
        ])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        self.table.setColumnWidth(1, 160)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        self.table.setAlternatingRowColors(True)
        t_layout.addWidget(self.table)

        # Bottom Export Actions
        b_row = QHBoxLayout()
        b_row.setSpacing(8)

        self.lbl_batch_stats = QLabel("عدد الصفوف: 0 | المفقط بنجاح: 0 | أخطاء: 0")
        self.lbl_batch_stats.setObjectName("muted")
        b_row.addWidget(self.lbl_batch_stats)

        b_row.addStretch()

        b_row.addWidget(QLabel("تصدير الدفعة:"))
        self.btn_export_excel = QPushButton("تصدير Excel")
        self.btn_export_excel.setObjectName("secondary")
        self.btn_export_excel.clicked.connect(self._export_excel)
        b_row.addWidget(self.btn_export_excel)

        self.btn_export_csv = QPushButton("تصدير CSV")
        self.btn_export_csv.setObjectName("secondary")
        self.btn_export_csv.clicked.connect(self._export_csv)
        b_row.addWidget(self.btn_export_csv)

        self.btn_export_pdf = QPushButton("تصدير PDF")
        self.btn_export_pdf.setObjectName("secondary")
        self.btn_export_pdf.clicked.connect(self._export_pdf)
        b_row.addWidget(self.btn_export_pdf)

        self.btn_export_docx = QPushButton("تصدير Word")
        self.btn_export_docx.setObjectName("secondary")
        self.btn_export_docx.clicked.connect(self._export_docx)
        b_row.addWidget(self.btn_export_docx)

        t_layout.addLayout(b_row)
        layout.addWidget(t_card)

    def set_currencies(self, currencies: list):
        self.combo_default_currency.clear()
        for curr in currencies:
            self.combo_default_currency.addItem(curr, curr)
        if "IQD" in currencies:
            self.combo_default_currency.setCurrentText("IQD")

    def _add_empty_row(self):
        row_idx = self.table.rowCount()
        self.table.insertRow(row_idx)

        item_seq = QTableWidgetItem(str(row_idx + 1))
        item_seq.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        item_seq.setFlags(item_seq.flags() & ~Qt.ItemFlag.ItemIsEditable)
        self.table.setItem(row_idx, 0, item_seq)

        item_amt = QTableWidgetItem("")
        item_amt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.table.setItem(row_idx, 1, item_amt)

        item_curr = QTableWidgetItem(self.combo_default_currency.currentText())
        item_curr.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.table.setItem(row_idx, 2, item_curr)

        item_res = QTableWidgetItem("")
        item_res.setFlags(item_res.flags() & ~Qt.ItemFlag.ItemIsEditable)
        self.table.setItem(row_idx, 3, item_res)

        item_stat = QTableWidgetItem("بانتظار التفقيط")
        item_stat.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        item_stat.setFlags(item_stat.flags() & ~Qt.ItemFlag.ItemIsEditable)
        self.table.setItem(row_idx, 4, item_stat)

        self._update_stats()

    def _clear_all(self):
        self.table.setRowCount(0)
        self._update_stats()

    def _import_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "استيراد ملف أرقام",
            "",
            "ملفات مدعومة (*.docx *.xlsx *.csv);;Word (*.docx);;Excel (*.xlsx);;CSV (*.csv)",
        )
        if not path:
            return

        try:
            records = ExcelCSVExporter.import_file(path)
            if not records:
                QMessageBox.warning(self, "تنبيه", "لم يتم العثور على أرقام صالحة في الملف.")
                return

            self.table.setRowCount(0)
            default_curr = self.combo_default_currency.currentText()

            for idx, (amt, curr, note) in enumerate(records, start=1):
                row_idx = self.table.rowCount()
                self.table.insertRow(row_idx)

                item_seq = QTableWidgetItem(str(idx))
                item_seq.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item_seq.setFlags(item_seq.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.table.setItem(row_idx, 0, item_seq)

                item_amt = QTableWidgetItem(amt)
                item_amt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(row_idx, 1, item_amt)

                item_curr = QTableWidgetItem(curr or default_curr)
                item_curr.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(row_idx, 2, item_curr)

                item_res = QTableWidgetItem("")
                item_res.setFlags(item_res.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.table.setItem(row_idx, 3, item_res)

                item_stat = QTableWidgetItem("جاهز")
                item_stat.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item_stat.setFlags(item_stat.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.table.setItem(row_idx, 4, item_stat)

            self._update_stats()
            self._process_batch(show_message=False)
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"فشل استيراد الملف: {e}")

    def _process_batch(self, show_message=True):
        row_count = self.table.rowCount()
        if row_count == 0:
            QMessageBox.warning(self, "تنبيه", "الجدول فارغ؛ يرجى استيراد ملف أو إضافة صفوف.")
            return

        lang = self.combo_batch_lang.currentData()
        self.progress_bar.setVisible(True)
        self.progress_bar.setMaximum(row_count)
        self.progress_bar.setValue(0)

        success_count = 0
        error_count = 0

        for row in range(row_count):
            item_amt = self.table.item(row, 1)
            raw_amt = item_amt.text().strip() if item_amt else ""

            item_curr = self.table.item(row, 2)
            curr = item_curr.text().strip() if item_curr else self.combo_default_currency.currentText()

            if not raw_amt:
                continue

            try:
                res = self.tafqeet_func(
                    raw_amt,
                    currency_code=curr,
                    lang=lang,
                    add_affix=True,
                    include_currency=True,
                    include_subunit=True,
                )
                self.table.setItem(row, 3, QTableWidgetItem(res))
                stat_item = QTableWidgetItem("✓ ناجح")
                stat_item.setForeground(Qt.GlobalColor.darkGreen)
                stat_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(row, 4, stat_item)
                success_count += 1
            except Exception as e:
                self.table.setItem(row, 3, QTableWidgetItem(""))
                stat_item = QTableWidgetItem(f"✗ خطأ: {e}")
                stat_item.setForeground(Qt.GlobalColor.red)
                stat_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(row, 4, stat_item)
                error_count += 1

            self.progress_bar.setValue(row + 1)

        self.progress_bar.setVisible(False)
        self._update_stats(success_count, error_count)
        if show_message:
            QMessageBox.information(
                self,
                "اكتملت المعالجة",
                f"تم تفقيط الدفعة بنجاح!\nالناجحة: {success_count}\nالأخطاء: {error_count}",
            )

    def _update_stats(self, success=None, error=None):
        total = self.table.rowCount()
        if success is None:
            # Count from table
            success = 0
            error = 0
            for r in range(total):
                st = self.table.item(r, 4)
                if st:
                    if "✓" in st.text():
                        success += 1
                    elif "✗" in st.text():
                        error += 1
        self.lbl_batch_stats.setText(f"عدد الصفوف: {total} | المفقط بنجاح: {success} | أخطاء: {error}")

    def _get_exportable_records(self) -> List[dict]:
        records = []
        for r in range(self.table.rowCount()):
            amt = self.table.item(r, 1).text() if self.table.item(r, 1) else ""
            curr = self.table.item(r, 2).text() if self.table.item(r, 2) else ""
            res = self.table.item(r, 3).text() if self.table.item(r, 3) else ""
            stat = self.table.item(r, 4).text() if self.table.item(r, 4) else ""
            if amt:
                records.append({
                    "raw_amount": amt,
                    "formatted_amount": amt,
                    "currency_code": curr,
                    "result_text": res,
                    "notes": stat,
                })
        return records

    def _export_excel(self):
        records = self._get_exportable_records()
        if not records:
            QMessageBox.warning(self, "تنبيه", "لا توجد بيانات لتصديرها.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ ملف Excel", "Batch_Tafqeet.xlsx", "Excel Files (*.xlsx)"
        )
        if path:
            try:
                ExcelCSVExporter.export_excel(path, records, "التفقيط الجماعي")
                QMessageBox.information(self, "نجاح", f"تم التصدير بنجاح إلى:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل التصدير: {e}")

    def _export_csv(self):
        records = self._get_exportable_records()
        if not records:
            QMessageBox.warning(self, "تنبيه", "لا توجد بيانات لتصديرها.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ ملف CSV", "Batch_Tafqeet.csv", "CSV Files (*.csv)"
        )
        if path:
            try:
                ExcelCSVExporter.export_csv(path, records)
                QMessageBox.information(self, "نجاح", f"تم التصدير بنجاح إلى:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل التصدير: {e}")

    def _export_pdf(self):
        records = self._get_exportable_records()
        if not records:
            QMessageBox.warning(self, "تنبيه", "لا توجد بيانات لتصديرها.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ تقرير PDF", "Batch_Tafqeet.pdf", "PDF Files (*.pdf)"
        )
        if path:
            try:
                pdf = PDFExporter()
                pdf.export_report(
                    path,
                    title="كشف التفقيط الجماعي للمبالغ",
                    subtitle=f"تاريخ التقرير: {date.today()} — TafqeetPro",
                    records=records,
                )
                QMessageBox.information(self, "نجاح", f"تم إنشاء تقرير PDF بنجاح:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل التصدير: {e}")

    def _export_docx(self):
        records = self._get_exportable_records()
        if not records:
            QMessageBox.warning(self, "تنبيه", "لا توجد بيانات لتصديرها.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ مستند Word", "Batch_Tafqeet.docx", "Word Documents (*.docx)"
        )
        if path:
            try:
                DocxExporter.export_report(
                    path,
                    title="كشف تفقيط الدفعة المالية",
                    subtitle=f"تاريخ الإصدار: {date.today()} — TafqeetPro",
                    records=records,
                    template_type="statement",
                )
                QMessageBox.information(self, "نجاح", f"تم إنشاء مستند Word بنجاح:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل التصدير: {e}")
