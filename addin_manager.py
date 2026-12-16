# -*- coding: utf-8 -*-
"""
Standalone GUI & CLI Manager for TafqeetPro Office Add-ins.
Allows installing, repairing, enabling, disabling, and checking status
of Word and Excel Add-ins.
"""

import os
import sys
import winreg
from pathlib import Path
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QFont, QIcon
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

import register_office_addins


class AddinManagerWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("مدير إضافات TafqeetPro لـ Word و Excel")
        self.resize(580, 480)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self._build_ui()
        self.refresh_status()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        # Header card
        card_header = QFrame()
        card_header.setStyleSheet("background: #22252d; border-radius: 10px; padding: 12px;")
        h_layout = QVBoxLayout(card_header)
        title = QLabel("إدارة إضافات Microsoft Office المدمجة")
        title.setFont(QFont("Segoe UI", 13, QFont.Weight.Bold))
        title.setStyleSheet("color: #ffffff;")
        h_layout.addWidget(title)

        subtitle = QLabel("تكامل ذكي ومباشر مع Microsoft Word و Microsoft Excel دون وسائط خارجية")
        subtitle.setFont(QFont("Segoe UI", 10))
        subtitle.setStyleSheet("color: #aab1c0;")
        h_layout.addWidget(subtitle)
        layout.addWidget(card_header)

        # Status Card
        card_status = QFrame()
        card_status.setStyleSheet("background: #171a21; border: 1px solid #303540; border-radius: 10px; padding: 12px;")
        s_layout = QVBoxLayout(card_status)

        self.lbl_word_status = QLabel("إضافة Microsoft Word: جاري الفحص...")
        self.lbl_word_status.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        s_layout.addWidget(self.lbl_word_status)

        self.lbl_excel_status = QLabel("إضافة Microsoft Excel: جاري الفحص...")
        self.lbl_excel_status.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        s_layout.addWidget(self.lbl_excel_status)

        layout.addWidget(card_status)

        # Actions Row
        act_row = QHBoxLayout()
        act_row.setSpacing(10)

        self.btn_install = QPushButton("⚡ تثبيت وتفعيل الإضافات")
        self.btn_install.setStyleSheet("background: #21845b; color: white; padding: 10px 16px; font-weight: bold; border-radius: 8px;")
        self.btn_install.clicked.connect(self.install_addins)
        act_row.addWidget(self.btn_install)

        self.btn_uninstall = QPushButton("تعطيل وإلغاء التثبيت")
        self.btn_uninstall.setStyleSheet("background: #9f3e46; color: white; padding: 10px 16px; font-weight: bold; border-radius: 8px;")
        self.btn_uninstall.clicked.connect(self.uninstall_addins)
        act_row.addWidget(self.btn_uninstall)

        self.btn_refresh = QPushButton("تحديث الحالة")
        self.btn_refresh.setStyleSheet("background: #343945; color: white; padding: 10px 16px; border-radius: 8px;")
        self.btn_refresh.clicked.connect(self.refresh_status)
        act_row.addWidget(self.btn_refresh)

        layout.addLayout(act_row)

        # Log view
        layout.addWidget(QLabel("سجل الأحداث والعمليات:"))
        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setStyleSheet("background: #171a21; color: #b7c5ff; border: 1px solid #303540; border-radius: 8px; font-family: Consolas;")
        layout.addWidget(self.txt_log)

    def is_addin_installed(self, app_name, prog_id):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"Software\Microsoft\Office\{app_name}\Addins\{prog_id}") as k:
                val, _ = winreg.QueryValueEx(k, "LoadBehavior")
                return val == 3
        except OSError:
            return False

    def refresh_status(self):
        word_ok = self.is_addin_installed("Word", register_office_addins.WORD_PROGID)
        excel_ok = self.is_addin_installed("Excel", register_office_addins.EXCEL_PROGID)

        if word_ok:
            self.lbl_word_status.setText("✓ إضافة Microsoft Word: مثبتة ونشطة (تعمل تلقائياً عند التحديد)")
            self.lbl_word_status.setStyleSheet("color: #2eae75;")
        else:
            self.lbl_word_status.setText("✗ إضافة Microsoft Word: غير مثبتة")
            self.lbl_word_status.setStyleSheet("color: #e56d73;")

        if excel_ok:
            self.lbl_excel_status.setText("✓ إضافة Microsoft Excel: مثبتة ونشطة (تعمل تلقائياً عند تحديد الخلايا)")
            self.lbl_excel_status.setStyleSheet("color: #2eae75;")
        else:
            self.lbl_excel_status.setText("✗ إضافة Microsoft Excel: غير مثبتة")
            self.lbl_excel_status.setStyleSheet("color: #e56d73;")

        self.txt_log.append(f"[{sys.platform}] حالة الإضافات: Word={word_ok}, Excel={excel_ok}")

    def install_addins(self):
        try:
            register_office_addins.register_all()
            self.txt_log.append("تم تسجيل وتفعيل إضافات Word و Excel بنجاح في سجل النظام.")
            self.refresh_status()
            QMessageBox.information(
                self,
                "نجاح التثبيت",
                "تم تثبيت وتفعيل إضافات TafqeetPro لبرنامجي Word و Excel بنجاح!\n"
                "عند تحديد أي مبلغ رقمي داخل Word أو تحديد خلية في Excel، ستظهر أيقونة التفقيط فوراً بجوار التحديد."
            )
        except Exception as ex:
            self.txt_log.append(f"خطأ أثناء التثبيت: {ex}")
            QMessageBox.critical(self, "خطأ", f"فشل تثبيت الإضافة: {ex}")

    def uninstall_addins(self):
        try:
            register_office_addins.unregister_all()
            self.txt_log.append("تم إلغاء تسجيل الإضافات من Microsoft Office.")
            self.refresh_status()
            QMessageBox.information(self, "نجاح", "تم إلغاء تفعيل وتثبيت الإضافات من Office.")
        except Exception as ex:
            self.txt_log.append(f"خطأ أثناء إلغاء التثبيت: {ex}")
            QMessageBox.critical(self, "خطأ", f"فشل إلغاء التثبيت: {ex}")


def main():
    app = QApplication(sys.argv)
    win = AddinManagerWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
