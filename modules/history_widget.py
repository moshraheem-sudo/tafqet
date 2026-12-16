# -*- coding: utf-8 -*-
"""
Advanced History & Favorites UI Module for TafqeetPro.
Features:
- Full SQLite persistence across restarts
- Filter by currency, date range, and free search
- Restore record back to main window input
- Delete individual records or clear all
- Export filtered history to Excel, CSV, PDF, or Word
- Backup & restore the SQLite database
"""

from datetime import date
from pathlib import Path

from PyQt6.QtCore import QDate, Qt, pyqtSignal
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (
    QComboBox,
    QDateEdit,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from database.db_manager import DatabaseManager
from exporters.docx_exporter import DocxExporter
from exporters.excel_csv_exporter import ExcelCSVExporter
from exporters.pdf_exporter import PDFExporter


class HistoryModuleWidget(QWidget):
    """Interactive SQLite history and favorites management widget."""

    restore_requested = pyqtSignal(str, str, str)  # amount, currency, lang

    def __init__(self, db_manager: DatabaseManager, parent=None):
        super().__init__(parent)
        self.db = db_manager
        self._build_ui()
        self.load_data()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # Filters Card
        filter_card = QFrame()
        filter_card.setObjectName("card")
        f_layout = QVBoxLayout(filter_card)
        f_layout.setContentsMargins(14, 12, 14, 12)
        f_layout.setSpacing(8)

        f_title = QLabel("البحث والتصفية في سجل العمليات")
        f_title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        f_layout.addWidget(f_title)

        row1 = QHBoxLayout()
        row1.setSpacing(8)

        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText("بحث بالمبلغ، النتيجة النصية، أو الملاحظات...")
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.textChanged.connect(self.load_data)
        row1.addWidget(self.txt_search, stretch=2)

        self.combo_currency_filter = QComboBox()
        self.combo_currency_filter.addItem("جميع العملات", "ALL")
        self.combo_currency_filter.currentIndexChanged.connect(self.load_data)
        row1.addWidget(self.combo_currency_filter, stretch=1)

        self.btn_refresh = QPushButton("تحديث")
        self.btn_refresh.setObjectName("secondary")
        self.btn_refresh.clicked.connect(self.load_data)
        row1.addWidget(self.btn_refresh)

        f_layout.addLayout(row1)

        # Date filter row
        row2 = QHBoxLayout()
        row2.setSpacing(8)

        row2.addWidget(QLabel("من تاريخ:"))
        self.date_from = QDateEdit()
        self.date_from.setCalendarPopup(True)
        self.date_from.setDate(QDate.currentDate().addMonths(-1))
        self.date_from.dateChanged.connect(self.load_data)
        row2.addWidget(self.date_from)

        row2.addWidget(QLabel("إلى تاريخ:"))
        self.date_to = QDateEdit()
        self.date_to.setCalendarPopup(True)
        self.date_to.setDate(QDate.currentDate())
        self.date_to.dateChanged.connect(self.load_data)
        row2.addWidget(self.date_to)

        self.chk_all_dates = QPushButton("عرض كل التواريخ")
        self.chk_all_dates.setObjectName("secondary")
        self.chk_all_dates.setCheckable(True)
        self.chk_all_dates.toggled.connect(self._toggle_date_filter)
        row2.addWidget(self.chk_all_dates)

        row2.addStretch()
        f_layout.addLayout(row2)
        layout.addWidget(filter_card)

        # Table Card
        table_card = QFrame()
        table_card.setObjectName("card")
        t_layout = QVBoxLayout(table_card)
        t_layout.setContentsMargins(14, 12, 14, 12)
        t_layout.setSpacing(8)

        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels([
            "م", "المبلغ رقماً", "العملة", "نتيجة التفقيط", "التاريخ والوقت", "ملاحظات"
        ])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        t_layout.addWidget(self.table)

        # Table Action Buttons
        act_row = QHBoxLayout()
        act_row.setSpacing(8)

        self.btn_restore = QPushButton("↶ استعادة المبلغ للواجهة")
        self.btn_restore.setObjectName("success")
        self.btn_restore.clicked.connect(self._restore_selected)
        act_row.addWidget(self.btn_restore)

        self.btn_delete_item = QPushButton("حذف المحدد")
        self.btn_delete_item.setObjectName("danger")
        self.btn_delete_item.clicked.connect(self._delete_selected)
        act_row.addWidget(self.btn_delete_item)

        self.btn_clear_all = QPushButton("مسح السجل بالكامل")
        self.btn_clear_all.setObjectName("danger")
        self.btn_clear_all.clicked.connect(self._clear_all)
        act_row.addWidget(self.btn_clear_all)

        act_row.addStretch()

        # Export group
        export_label = QLabel("تصدير السجل:")
        export_label.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
        act_row.addWidget(export_label)

        self.btn_export_excel = QPushButton("Excel")
        self.btn_export_excel.setObjectName("secondary")
        self.btn_export_excel.clicked.connect(self._export_excel)
        act_row.addWidget(self.btn_export_excel)

        self.btn_export_pdf = QPushButton("PDF")
        self.btn_export_pdf.setObjectName("secondary")
        self.btn_export_pdf.clicked.connect(self._export_pdf)
        act_row.addWidget(self.btn_export_pdf)

        self.btn_export_docx = QPushButton("Word")
        self.btn_export_docx.setObjectName("secondary")
        self.btn_export_docx.clicked.connect(self._export_docx)
        act_row.addWidget(self.btn_export_docx)

        t_layout.addLayout(act_row)

        # Backup & Restore Row
        db_act_row = QHBoxLayout()
        db_act_row.setSpacing(8)

        self.lbl_stats = QLabel("عدد العمليات: 0")
        self.lbl_stats.setObjectName("muted")
        db_act_row.addWidget(self.lbl_stats)

        db_act_row.addStretch()

        self.btn_backup = QPushButton("💾 إنشاء نسخة احتياطية لقاعدة البيانات")
        self.btn_backup.setObjectName("secondary")
        self.btn_backup.clicked.connect(self._backup_db)
        db_act_row.addWidget(self.btn_backup)

        self.btn_restore_db = QPushButton("📂 استعادة نسخة احتياطية")
        self.btn_restore_db.setObjectName("secondary")
        self.btn_restore_db.clicked.connect(self._restore_db)
        db_act_row.addWidget(self.btn_restore_db)

        t_layout.addLayout(db_act_row)
        layout.addWidget(table_card)

        self._records = []

    def update_currency_list(self, currencies: list):
        current = self.combo_currency_filter.currentData()
        self.combo_currency_filter.blockSignals(True)
        self.combo_currency_filter.clear()
        self.combo_currency_filter.addItem("جميع العملات", "ALL")
        for curr in currencies:
            self.combo_currency_filter.addItem(curr, curr)
        idx = self.combo_currency_filter.findData(current)
        if idx >= 0:
            self.combo_currency_filter.setCurrentIndex(idx)
        self.combo_currency_filter.blockSignals(False)

    def _toggle_date_filter(self, checked: bool):
        self.date_from.setEnabled(not checked)
        self.date_to.setEnabled(not checked)
        self.load_data()

    def load_data(self):
        query = self.txt_search.text().strip() or None
        curr = self.combo_currency_filter.currentData()
        if curr == "ALL":
            curr = None

        if self.chk_all_dates.isChecked():
            d_from = None
            d_to = None
        else:
            d_from = self.date_from.date().toString("yyyy-MM-dd")
            d_to = self.date_to.date().toString("yyyy-MM-dd")

        self._records = self.db.get_history(
            search_query=query,
            currency_code=curr,
            date_from=d_from,
            date_to=d_to,
            limit=500,
        )

        self.table.setRowCount(len(self._records))
        for row_idx, rec in enumerate(self._records):
            item_id = QTableWidgetItem(str(rec["id"]))
            item_id.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 0, item_id)

            amt = rec["formatted_amount"] or rec["raw_amount"]
            item_amt = QTableWidgetItem(amt)
            item_amt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 1, item_amt)

            curr_item = QTableWidgetItem(rec["currency_code"])
            curr_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 2, curr_item)

            res_item = QTableWidgetItem(rec["result_text"])
            self.table.setItem(row_idx, 3, res_item)

            date_item = QTableWidgetItem(rec["created_at"] or "")
            date_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 4, date_item)

            notes_item = QTableWidgetItem(rec["notes"] or "")
            self.table.setItem(row_idx, 5, notes_item)

        self.lbl_stats.setText(f"إجمالي العمليات المعروضة: {len(self._records)}")

    def _get_selected_record(self):
        row = self.table.currentRow()
        if row >= 0 and row < len(self._records):
            return self._records[row]
        return None

    def _restore_selected(self):
        rec = self._get_selected_record()
        if not rec:
            QMessageBox.information(self, "تنبيه", "يرجى تحديد عملية من الجدول لاستعادتها.")
            return
        self.restore_requested.emit(rec["raw_amount"], rec["currency_code"], rec.get("lang", "ar"))

    def _delete_selected(self):
        rec = self._get_selected_record()
        if not rec:
            QMessageBox.information(self, "تنبيه", "يرجى تحديد عملية لحذفها.")
            return
        confirm = QMessageBox.question(
            self,
            "تأكيد الحذف",
            f"هل أنت متأكد من حذف العملية رقم {rec['id']}؟",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if confirm == QMessageBox.StandardButton.Yes:
            self.db.delete_history_item(rec["id"])
            self.load_data()

    def _clear_all(self):
        confirm = QMessageBox.warning(
            self,
            "تأكيد مسح السجل",
            "هل أنت متأكد من رغبتك في مسح سجل العمليات كاملاً؟ لا يمكن التراجع عن هذا الإجراء.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if confirm == QMessageBox.StandardButton.Yes:
            self.db.clear_all_history()
            self.load_data()

    def _export_excel(self):
        if not self._records:
            QMessageBox.warning(self, "تنبيه", "لا توجد بيانات لتصديرها.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ ملف Excel", "Tafqeet_History.xlsx", "Excel Files (*.xlsx)"
        )
        if path:
            try:
                ExcelCSVExporter.export_excel(path, self._records, "سجل التفقيط")
                QMessageBox.information(self, "نجاح", f"تم تصدير ملف Excel بنجاح:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل تصدير Excel: {e}")

    def _export_pdf(self):
        if not self._records:
            QMessageBox.warning(self, "تنبيه", "لا توجد بيانات لتصديرها.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ تقرير PDF", "Tafqeet_History.pdf", "PDF Files (*.pdf)"
        )
        if path:
            try:
                pdf = PDFExporter()
                pdf.export_report(
                    path,
                    title="سجل العمليات المالية المفقطة",
                    subtitle=f"تاريخ التقرير: {date.today()} — TafqeetPro",
                    records=self._records,
                )
                QMessageBox.information(self, "نجاح", f"تم إنشاء تقرير PDF بنجاح:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل إنشاء تقرير PDF: {e}")

    def _export_docx(self):
        if not self._records:
            QMessageBox.warning(self, "تنبيه", "لا توجد بيانات لتصديرها.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ مستند Word", "Tafqeet_History.docx", "Word Documents (*.docx)"
        )
        if path:
            try:
                DocxExporter.export_report(
                    path,
                    title="كشف العمليات المالية المفقطة",
                    subtitle=f"تاريخ الاستخراج: {date.today()} — TafqeetPro",
                    records=self._records,
                    template_type="statement",
                )
                QMessageBox.information(self, "نجاح", f"تم إنشاء مستند Word بنجاح:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل إنشاء مستند Word: {e}")

    def _backup_db(self):
        default_name = f"tafqeet_backup_{date.today().strftime('%Y%m%d')}.db"
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ النسخة الاحتياطية", default_name, "SQLite Database (*.db)"
        )
        if path:
            try:
                self.db.backup_database(path)
                QMessageBox.information(self, "نجاح", f"تم حفظ النسخة الاحتياطية بنجاح في:\n{path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل إنشاء النسخة الاحتياطية: {e}")

    def _restore_db(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "اختيار ملف النسخة الاحتياطية", "", "SQLite Database (*.db)"
        )
        if path:
            confirm = QMessageBox.warning(
                self,
                "تأكيد الاستعادة",
                "استعادة النسخة الاحتياطية ستستبدل السجل الحالي بالكامل. هل تريد المتابعة؟",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if confirm == QMessageBox.StandardButton.Yes:
                try:
                    self.db.restore_database(path)
                    self.load_data()
                    QMessageBox.information(self, "نجاح", "تمت استعادة قاعدة البيانات بنجاح.")
                except Exception as e:
                    QMessageBox.critical(self, "خطأ", f"فشلت استعادة قاعدة البيانات: {e}")
