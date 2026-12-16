# -*- coding: utf-8 -*-
"""
Custom Currency Management UI Module for TafqeetPro.
Allows adding, modifying, and deleting user-defined currencies.
Saves securely into local JSON without touching base engine definitions.
"""

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (
    QCheckBox,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from currencies.currency_manager import CurrencyManager


class CurrencyManagerWidget(QWidget):
    """UI for managing custom currencies in JSON."""

    currencies_updated = pyqtSignal()

    def __init__(self, currency_manager: CurrencyManager, parent=None):
        super().__init__(parent)
        self.mgr = currency_manager
        self._build_ui()
        self.load_table()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # Form Card
        form_card = QFrame()
        form_card.setObjectName("card")
        f_layout = QVBoxLayout(form_card)
        f_layout.setContentsMargins(14, 12, 14, 12)
        f_layout.setSpacing(8)

        title = QLabel("إضافة أو تعديل عملة مخصصة")
        title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        f_layout.addWidget(title)

        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)

        # Row 0: Code & Decimals
        grid.addWidget(QLabel("رمز العملة (مثال: TRY):"), 0, 0)
        self.txt_code = QLineEdit()
        self.txt_code.setPlaceholderText("TRY")
        grid.addWidget(self.txt_code, 0, 1)

        grid.addWidget(QLabel("الخانات العشرية (0-4):"), 0, 2)
        self.spin_decimals = QSpinBox()
        self.spin_decimals.setRange(0, 4)
        self.spin_decimals.setValue(2)
        grid.addWidget(self.spin_decimals, 0, 3)

        self.chk_sub_fem = QCheckBox("تأنيث الجزء النقدي (مثل هللة)")
        grid.addWidget(self.chk_sub_fem, 0, 4)

        # Row 1: Arabic Major Unit (مفرد، مثنى، جمع، منصوب)
        grid.addWidget(QLabel("العملة الرئيسية (مفرد):"), 1, 0)
        self.txt_ar_sing = QLineEdit()
        self.txt_ar_sing.setPlaceholderText("ليرة تركية")
        grid.addWidget(self.txt_ar_sing, 1, 1)

        grid.addWidget(QLabel("مثنى:"), 1, 2)
        self.txt_ar_dual = QLineEdit()
        self.txt_ar_dual.setPlaceholderText("ليرتان تركيتان")
        grid.addWidget(self.txt_ar_dual, 1, 3)

        grid.addWidget(QLabel("جمع:"), 1, 4)
        self.txt_ar_plur = QLineEdit()
        self.txt_ar_plur.setPlaceholderText("ليرات تركية")
        grid.addWidget(self.txt_ar_plur, 1, 5)

        # Row 2: Accusative & Subunit
        grid.addWidget(QLabel("تمييز منصوب:"), 2, 0)
        self.txt_ar_acc = QLineEdit()
        self.txt_ar_acc.setPlaceholderText("ليرةً تركيةً")
        grid.addWidget(self.txt_ar_acc, 2, 1)

        grid.addWidget(QLabel("الجزء النقدي (مفرد):"), 2, 2)
        self.txt_sub_sing = QLineEdit()
        self.txt_sub_sing.setPlaceholderText("قرش")
        grid.addWidget(self.txt_sub_sing, 2, 3)

        grid.addWidget(QLabel("مثنى الجزء:"), 2, 4)
        self.txt_sub_dual = QLineEdit()
        self.txt_sub_dual.setPlaceholderText("قرشان")
        grid.addWidget(self.txt_sub_dual, 2, 5)

        # Row 3: Subunit Plural & Accusative
        grid.addWidget(QLabel("جمع الجزء:"), 3, 0)
        self.txt_sub_plur = QLineEdit()
        self.txt_sub_plur.setPlaceholderText("قروش")
        grid.addWidget(self.txt_sub_plur, 3, 1)

        grid.addWidget(QLabel("منصوب الجزء:"), 3, 2)
        self.txt_sub_acc = QLineEdit()
        self.txt_sub_acc.setPlaceholderText("قرشاً")
        grid.addWidget(self.txt_sub_acc, 3, 3)

        # English row
        grid.addWidget(QLabel("English Name (Singular):"), 3, 4)
        self.txt_en_sing = QLineEdit()
        self.txt_en_sing.setPlaceholderText("Turkish Lira")
        grid.addWidget(self.txt_en_sing, 3, 5)

        f_layout.addLayout(grid)

        # Action Buttons
        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)

        self.btn_save = QPushButton("💾 حفظ العملة")
        self.btn_save.setObjectName("success")
        self.btn_save.clicked.connect(self._save_currency)
        btn_row.addWidget(self.btn_save)

        self.btn_clear_form = QPushButton("تفريغ الحقول")
        self.btn_clear_form.setObjectName("secondary")
        self.btn_clear_form.clicked.connect(self._clear_form)
        btn_row.addWidget(self.btn_clear_form)

        btn_row.addStretch()
        f_layout.addLayout(btn_row)
        layout.addWidget(form_card)

        # List Card
        list_card = QFrame()
        list_card.setObjectName("card")
        l_layout = QVBoxLayout(list_card)
        l_layout.setContentsMargins(14, 12, 14, 12)
        l_layout.setSpacing(8)

        l_title = QLabel("قائمة العملات المتاحة بالتطبيق (الأساسية والمخصصة)")
        l_title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        l_layout.addWidget(l_title)

        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels([
            "الرمز", "الاسم العربي", "الجزء النقدي", "الخانات", "النوع", "إجراء"
        ])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        l_layout.addWidget(self.table)

        btn_row2 = QHBoxLayout()
        self.btn_delete_curr = QPushButton("حذف العملة المحددة")
        self.btn_delete_curr.setObjectName("danger")
        self.btn_delete_curr.clicked.connect(self._delete_currency)
        btn_row2.addWidget(self.btn_delete_curr)
        btn_row2.addStretch()
        l_layout.addLayout(btn_row2)

        layout.addWidget(list_card)

    def load_table(self):
        currencies = self.mgr.get_all_currencies()
        self.table.setRowCount(len(currencies))
        for row_idx, (code, data) in enumerate(currencies.items()):
            is_custom = data.get("is_custom", False)

            item_code = QTableWidgetItem(code)
            item_code.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 0, item_code)

            ar_data = data.get("ar", {})
            item_name = QTableWidgetItem(ar_data.get("singular", ""))
            self.table.setItem(row_idx, 1, item_name)

            item_sub = QTableWidgetItem(ar_data.get("sub_singular", ""))
            item_sub.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 2, item_sub)

            item_dec = QTableWidgetItem(str(data.get("decimals", 2)))
            item_dec.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 3, item_dec)

            type_str = "مخصصة (JSON)" if is_custom else "أساسية (النظام)"
            item_type = QTableWidgetItem(type_str)
            item_type.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            if is_custom:
                item_type.setForeground(Qt.GlobalColor.darkBlue)
            self.table.setItem(row_idx, 4, item_type)

            action_str = "تعديل / حذف" if is_custom else "مثبتة"
            item_act = QTableWidgetItem(action_str)
            item_act.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(row_idx, 5, item_act)

    def _clear_form(self):
        self.txt_code.clear()
        self.spin_decimals.setValue(2)
        self.chk_sub_fem.setChecked(False)
        self.txt_ar_sing.clear()
        self.txt_ar_dual.clear()
        self.txt_ar_plur.clear()
        self.txt_ar_acc.clear()
        self.txt_sub_sing.clear()
        self.txt_sub_dual.clear()
        self.txt_sub_plur.clear()
        self.txt_sub_acc.clear()
        self.txt_en_sing.clear()

    def _save_currency(self):
        code = self.txt_code.text().strip().upper()
        if not code:
            QMessageBox.warning(self, "خطأ", "يرجى إدخال رمز العملة.")
            return

        if self.mgr.is_base_currency(code):
            QMessageBox.warning(
                self,
                "محمية",
                f"العملة {code} عملة أساسية مدمجة في النظام ولا يمكن تعديلها للحفاظ على سلامة المحرك.",
            )
            return

        sing = self.txt_ar_sing.text().strip()
        if not sing:
            QMessageBox.warning(self, "خطأ", "يرجى إدخال اسم العملة المفرد بالعربية.")
            return

        try:
            self.mgr.add_or_update(
                code=code,
                decimals=self.spin_decimals.value(),
                ar_singular=sing,
                ar_dual=self.txt_ar_dual.text().strip(),
                ar_plural=self.txt_ar_plur.text().strip(),
                ar_accusative=self.txt_ar_acc.text().strip(),
                ar_sub_singular=self.txt_sub_sing.text().strip(),
                ar_sub_dual=self.txt_sub_dual.text().strip(),
                ar_sub_plural=self.txt_sub_plur.text().strip(),
                ar_sub_accusative=self.txt_sub_acc.text().strip(),
                en_singular=self.txt_en_sing.text().strip(),
                subunit_feminine=self.chk_sub_fem.isChecked(),
            )
            self.load_table()
            self._clear_form()
            self.currencies_updated.emit()
            QMessageBox.information(self, "نجاح", f"تم حفظ العملة {code} بنجاح في ملف JSON المخصص.")
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"فشل حفظ العملة: {e}")

    def _delete_currency(self):
        row = self.table.currentRow()
        if row < 0:
            QMessageBox.information(self, "تنبيه", "يرجى تحديد عملة من الجدول.")
            return

        item_code = self.table.item(row, 0)
        code = item_code.text().strip().upper() if item_code else ""

        if self.mgr.is_base_currency(code):
            QMessageBox.warning(self, "تنبيه", "لا يمكن حذف العملات الأساسية للنظام.")
            return

        confirm = QMessageBox.question(
            self,
            "تأكيد الحذف",
            f"هل أنت متأكد من حذف العملة المخصصة {code}؟",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if confirm == QMessageBox.StandardButton.Yes:
            self.mgr.remove(code)
            self.load_table()
            self.currencies_updated.emit()
            QMessageBox.information(self, "نجاح", f"تم حذف العملة {code}.")
