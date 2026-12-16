# -*- coding: utf-8 -*-
"""
Office Integration UI Module for TafqeetPro.
Provides status, controls, and direct links to test and manage
Microsoft Word and Microsoft Excel Add-ins.
"""

import sys
import winreg
from pathlib import Path
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

import register_office_addins


class OfficeIntegrationWidget(QWidget):
    """UI Widget inside TafqeetPro app to manage Word & Excel Addins."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._build_ui()
        self.refresh_status()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(12)

        # Overview Card
        top_card = QFrame()
        top_card.setObjectName("card")
        top_layout = QVBoxLayout(top_card)
        top_layout.setContentsMargins(16, 14, 16, 14)
        top_layout.setSpacing(8)

        title = QLabel("إضافات Microsoft Office المدمجة (Word وExcel وPowerPoint)")
        title.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        top_layout.addWidget(title)

        desc = QLabel(
            "تتيح لك هذه الميزة تفقيط المبالغ المالية فوراً أثناء العمل داخل Microsoft Word أو Excel.\n"
            "• في Word: عند تحديد أي مبلغ رقمي، تظهر أيقونة التفقيط فوراً بجوار التحديد لنسخه أو إدراجه بعد النص أو استبداله.\n"
            "• في Excel: عند تحديد خلية رقمية، تظهر الأيقونة قربها لنسخ التفقيط أو إدراجه في الخلية المجاورة.\n"
            "• في PowerPoint: عند تحديد رقم داخل مربع نص، تظهر أيقونة التفقيط قرب المؤشر."
        )
        desc.setObjectName("muted")
        desc.setWordWrap(True)
        top_layout.addWidget(desc)
        layout.addWidget(top_card)

        # Status Card
        stat_card = QFrame()
        stat_card.setObjectName("card")
        s_layout = QVBoxLayout(stat_card)
        s_layout.setContentsMargins(16, 14, 16, 14)
        s_layout.setSpacing(10)

        stat_title = QLabel("حالة التكامل مع البرامج:")
        stat_title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        s_layout.addWidget(stat_title)

        self.lbl_word = QLabel("Microsoft Word Add-in: جاري الفحص...")
        self.lbl_word.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        s_layout.addWidget(self.lbl_word)

        self.lbl_excel = QLabel("Microsoft Excel Add-in: جاري الفحص...")
        self.lbl_excel.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        s_layout.addWidget(self.lbl_excel)

        self.lbl_powerpoint = QLabel("Microsoft PowerPoint Add-in: جاري الفحص...")
        self.lbl_powerpoint.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        s_layout.addWidget(self.lbl_powerpoint)

        # Buttons
        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)

        self.btn_install = QPushButton("⚡ تثبيت وتفعيل الإضافات الآن")
        self.btn_install.setObjectName("success")
        self.btn_install.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_install.clicked.connect(self._install_addins)
        btn_row.addWidget(self.btn_install)

        self.btn_uninstall = QPushButton("تعطيل الإضافات")
        self.btn_uninstall.setObjectName("danger")
        self.btn_uninstall.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_uninstall.clicked.connect(self._uninstall_addins)
        btn_row.addWidget(self.btn_uninstall)

        self.btn_refresh = QPushButton("تحديث الحالة")
        self.btn_refresh.setObjectName("secondary")
        self.btn_refresh.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_refresh.clicked.connect(self.refresh_status)
        btn_row.addWidget(self.btn_refresh)

        btn_row.addStretch()
        s_layout.addLayout(btn_row)
        layout.addWidget(stat_card)

        # Instruction Card
        info_card = QFrame()
        info_card.setObjectName("card")
        i_layout = QVBoxLayout(info_card)
        i_layout.setContentsMargins(16, 14, 16, 14)

        i_title = QLabel("كيفية الاستخدام:")
        i_title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        i_layout.addWidget(i_title)

        steps = QLabel(
            "1. بعد الضغط على 'تثبيت وتفعيل الإضافات الآن'، افتح أي ملف في Word أو Excel.\n"
            "2. حدد رقماً مثل: 1,500,000 أو ١٬٥٠٠٬٠٠٠٫٥٠ أو حدد الخلية في Excel.\n"
            "3. ستظهر أيقونة دائرية زرقاء صغيرة (ت) بجوار النص أو الخلية مباشرة دون سرقة التركيز.\n"
            "4. اضغط على الأيقونة لتفتح نافذة التفقيط الصغيرة وتختار العملة وتنسخ أو تدرج النتيجة."
        )
        steps.setObjectName("muted")
        steps.setWordWrap(True)
        i_layout.addWidget(steps)
        layout.addWidget(info_card)

        layout.addStretch()

    def is_addin_installed(self, app_name, prog_id):
        clsid = register_office_addins.WORD_CLSID if app_name == "Word" else register_office_addins.EXCEL_CLSID
        return register_office_addins.addin_status(app_name, prog_id, clsid)

    def refresh_status(self):
        word_ok, word_detail = self.is_addin_installed("Word", register_office_addins.WORD_PROGID)
        excel_ok, excel_detail = self.is_addin_installed("Excel", register_office_addins.EXCEL_PROGID)
        powerpoint_ok, powerpoint_detail = register_office_addins.addin_status("PowerPoint", register_office_addins.POWERPOINT_PROGID, register_office_addins.POWERPOINT_CLSID)

        if word_ok:
            self.lbl_word.setText(f"✓ إضافة Microsoft Word: {word_detail}")
            self.lbl_word.setStyleSheet("color: #2eae75;")
        else:
            self.lbl_word.setText(f"✗ إضافة Microsoft Word: {word_detail}")
            self.lbl_word.setStyleSheet("color: #e56d73;")

        if excel_ok:
            self.lbl_excel.setText(f"✓ إضافة Microsoft Excel: {excel_detail}")
            self.lbl_excel.setStyleSheet("color: #2eae75;")
        else:
            self.lbl_excel.setText(f"✗ إضافة Microsoft Excel: {excel_detail}")
            self.lbl_excel.setStyleSheet("color: #e56d73;")

        self.lbl_powerpoint.setText(f"{'✓' if powerpoint_ok else '✗'} إضافة Microsoft PowerPoint: {powerpoint_detail}")
        self.lbl_powerpoint.setStyleSheet("color: #2eae75;" if powerpoint_ok else "color: #e56d73;")

    def _install_addins(self):
        try:
            register_office_addins.register_all()
            self.refresh_status()
            QMessageBox.information(
                self,
                "تم بنجاح",
                "سُجلت إضافات Word وExcel وPowerPoint. أعد فتح برامج Office لتحميلها، ثم حدد رقماً لإظهار العلامة العائمة."
            )
        except Exception as ex:
            QMessageBox.critical(self, "خطأ", f"حدث خطأ أثناء التثبيت: {ex}")

    def _uninstall_addins(self):
        try:
            register_office_addins.unregister_all()
            self.refresh_status()
            QMessageBox.information(self, "تم بنجاح", "تم إلغاء تسجيل إضافات Office. أعد فتح البرامج لتطبيق التغيير.")
        except Exception as ex:
            QMessageBox.critical(self, "خطأ", f"حدث خطأ أثناء إلغاء التفعيل: {ex}")
