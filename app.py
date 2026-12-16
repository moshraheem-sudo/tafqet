# -*- coding: utf-8 -*-
"""واجهة تطبيق التفقيط المكتبي — TafqeetPro (النسخة المطورة والاحترافية)."""

import sys
import re
from datetime import datetime
from pathlib import Path

from PyQt6.QtCore import QSettings, Qt, QTimer
from PyQt6.QtGui import QFont, QIcon, QKeySequence, QShortcut, QAction, QCursor
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QPlainTextEdit,
    QScrollArea,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
    QSystemTrayIcon,
    QMenu,
    QDialog,
)

from currencies.currency_manager import CurrencyManager
from database.db_manager import DatabaseManager
from exporters.docx_exporter import DocxExporter
from exporters.excel_csv_exporter import ExcelCSVExporter
from exporters.pdf_exporter import PDFExporter
from modules.batch_widget import BatchTafqeetWidget
from modules.currency_widget import CurrencyManagerWidget
from modules.history_widget import HistoryModuleWidget
from modules.office_widget import OfficeIntegrationWidget
from modules.tafqeet_service import TafqeetService
from modules.quick_capture import QuickCapture
from tafqeet_engine import (
    CURRENCY_DATA,
    format_amount_input,
    format_digits,
    normalize_input_digits,
    tafqeet,
)

DEVELOPER_NAME = "م.محمد شهيد رحيم الاعاجيبي"


def _resource_path(filename: str) -> Path:
    bundle_directory = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return bundle_directory / filename


DARK_STYLE = """
QWidget { background: #17191f; color: #edf0f7; font-family: "Segoe UI", Tahoma; font-size: 14px; }
QFrame#card { background: #22252d; border: 1px solid #303540; border-radius: 14px; }
QLabel#muted { color: #aab1c0; }
QLabel#resultLabel { color: #b7c5ff; font-size: 13px; font-weight: 600; }
QLineEdit, QPlainTextEdit, QTextEdit, QComboBox, QDateEdit, QSpinBox {
    background: #171a21; border: 1px solid #3b414e; border-radius: 8px;
    padding: 8px 10px; color: #f6f7fb; selection-background-color: #5865f2;
}
QLineEdit:focus, QPlainTextEdit:focus, QTextEdit:focus, QComboBox:focus, QDateEdit:focus, QSpinBox:focus {
    border: 1px solid #8290ff;
}
QPushButton {
    background: #5865f2; color: white; border: 0; border-radius: 8px;
    padding: 8px 14px; font-weight: 600;
}
QPushButton:hover { background: #6e79ff; }
QPushButton#secondary { background: #343945; color: #f1f3f8; }
QPushButton#secondary:hover { background: #414755; }
QPushButton#danger { background: #9f3e46; }
QPushButton#danger:hover { background: #b34a54; }
QPushButton#success { background: #21845b; }
QPushButton#success:hover { background: #279a69; }
QCheckBox { spacing: 8px; }
QCheckBox::indicator { width: 17px; height: 17px; }
QComboBox QAbstractItemView { background: #22252d; selection-background-color: #5865f2; }
QScrollArea { border: 0; }
QTabWidget::pane { border: 1px solid #303540; background: #17191f; border-radius: 8px; }
QTabBar::tab {
    background: #22252d; color: #aab1c0; padding: 10px 18px;
    border-top-left-radius: 8px; border-top-right-radius: 8px;
    margin-left: 2px; font-weight: 600;
}
QTabBar::tab:selected { background: #5865f2; color: #ffffff; }
QTableWidget {
    background: #171a21; alternate-background-color: #1e222b;
    border: 1px solid #303540; gridline-color: #303540; border-radius: 8px;
}
QHeaderView::section {
    background: #22252d; color: #edf0f7; padding: 6px;
    border: 1px solid #303540; font-weight: 600;
}
QProgressBar {
    border: 1px solid #303540; border-radius: 4px; text-align: center; background: #171a21;
}
QProgressBar::chunk { background: #5865f2; border-radius: 4px; }
"""

LIGHT_STYLE = """
QWidget { background: #f3f5f9; color: #202534; font-family: "Segoe UI", Tahoma; font-size: 14px; }
QFrame#card { background: #ffffff; border: 1px solid #e0e4ec; border-radius: 14px; }
QLabel#muted { color: #657087; }
QLabel#resultLabel { color: #3e51c8; font-size: 13px; font-weight: 600; }
QLineEdit, QPlainTextEdit, QTextEdit, QComboBox, QDateEdit, QSpinBox {
    background: #fbfcfe; border: 1px solid #cbd2df; border-radius: 8px;
    padding: 8px 10px; color: #202534; selection-background-color: #5865f2;
}
QLineEdit:focus, QPlainTextEdit:focus, QTextEdit:focus, QComboBox:focus, QDateEdit:focus, QSpinBox:focus {
    border: 1px solid #5865f2;
}
QPushButton {
    background: #4d5ce6; color: white; border: 0; border-radius: 8px;
    padding: 8px 14px; font-weight: 600;
}
QPushButton:hover { background: #3f4ecb; }
QPushButton#secondary { background: #e8ebf2; color: #242a38; }
QPushButton#secondary:hover { background: #d9deea; }
QPushButton#danger { background: #c9434d; }
QPushButton#danger:hover { background: #ad303a; }
QPushButton#success { background: #1f935f; }
QPushButton#success:hover { background: #18784d; }
QCheckBox { spacing: 8px; }
QCheckBox::indicator { width: 17px; height: 17px; }
QComboBox QAbstractItemView { background: #ffffff; selection-background-color: #5865f2; }
QScrollArea { border: 0; }
QTabWidget::pane { border: 1px solid #cbd2df; background: #ffffff; border-radius: 8px; }
QTabBar::tab {
    background: #e8ebf2; color: #657087; padding: 10px 18px;
    border-top-left-radius: 8px; border-top-right-radius: 8px;
    margin-left: 2px; font-weight: 600;
}
QTabBar::tab:selected { background: #4d5ce6; color: #ffffff; }
QTableWidget {
    background: #ffffff; alternate-background-color: #f8fafc;
    border: 1px solid #cbd2df; gridline-color: #e2e8f0; border-radius: 8px;
}
QHeaderView::section {
    background: #e8ebf2; color: #202534; padding: 6px;
    border: 1px solid #cbd2df; font-weight: 600;
}
QProgressBar {
    border: 1px solid #cbd2df; border-radius: 4px; text-align: center; background: #ffffff;
}
QProgressBar::chunk { background: #4d5ce6; border-radius: 4px; }
"""


class TafqeetProApp(QMainWindow):
    def __init__(self, settings: QSettings):
        super().__init__()
        self.settings = settings
        self.is_dark = settings.value("dark_mode", True, type=bool)
        self._last_history_entry = None
        self._pending_history_entry = None

        # Managers initialization
        self.db_manager = DatabaseManager()
        self.currency_manager = CurrencyManager()
        self.service = TafqeetService(self.currency_manager)

        self.setWindowTitle("التفقيط المالي الاحترافي — Tafqeet Pro")
        self.setWindowIcon(QIcon(str(_resource_path("TafqeetProicon.ico"))))
        screen = QApplication.primaryScreen()
        if screen:
            available = screen.availableGeometry()
            self.setMinimumSize(min(600, available.width()), min(520, available.height()))
            self.resize(
                min(900, max(680, int(available.width() * 0.85))),
                min(750, max(560, int(available.height() * 0.85))),
            )
        else:
            self.resize(880, 720)
            self.setMinimumSize(600, 520)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        self.history_timer = QTimer(self)
        self.history_timer.setSingleShot(True)
        self.history_timer.timeout.connect(self._record_history)

        self._build_ui()
        self._setup_shortcuts()
        self._load_settings()
        self._refresh_currencies()
        self._connect_signals()
        self.apply_theme()
        self.process_tafqeet()
        self._setup_tray()
        self._quick_capture = QuickCapture(self._show_selected_number)
        QApplication.clipboard().dataChanged.connect(self._on_clipboard_changed)

    def _setup_tray(self):
        self.tray = QSystemTrayIcon(self.windowIcon(), self)
        self.tray.setToolTip("Tafqeet Pro — التفقيط السريع")
        menu = QMenu(self)
        open_action = menu.addAction("فتح التطبيق")
        open_action.triggered.connect(self.show_from_tray)
        quick_action = menu.addAction("تفقيط سريع من الحافظة")
        quick_action.triggered.connect(self.show_quick_converter)
        self.watch_clipboard_action = menu.addAction("إظهار التفقيط عند نسخ رقم")
        self.watch_clipboard_action.setCheckable(True)
        self.watch_clipboard_action.setChecked(True)
        menu.addSeparator()
        exit_action = menu.addAction("خروج")
        exit_action.triggered.connect(self.exit_app)
        self.tray.setContextMenu(menu)
        self.tray.activated.connect(lambda reason: self.show_from_tray() if reason == QSystemTrayIcon.ActivationReason.DoubleClick else None)
        self.tray.show()
        self._exit_requested = False

    def show_from_tray(self):
        self.showNormal()
        self.raise_()
        self.activateWindow()

    def show_quick_converter(self):
        self._show_quick_dialog(QApplication.clipboard().text().strip())

    def _on_clipboard_changed(self):
        if self.watch_clipboard_action.isChecked():
            self._show_selected_number(QApplication.clipboard().text().strip())

    def _show_selected_number(self, value):
        if not re.fullmatch(r"[+\-]?[0-9٠-٩۰-۹][0-9٠-٩۰-۹,\.،٫٬\s]{0,34}", value):
            return False
        self._show_quick_dialog(value)
        return True

    def _show_quick_dialog(self, value):
        if not hasattr(self, "quick_dialog"):
            self.quick_dialog = QDialog(self)
            self.quick_dialog.setWindowTitle("تفقيط سريع — Tafqeet Pro")
            self.quick_dialog.setWindowFlags(Qt.WindowType.Tool | Qt.WindowType.WindowStaysOnTopHint)
            self.quick_dialog.setMinimumSize(490, 290)
            self.quick_dialog.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
            layout = QVBoxLayout(self.quick_dialog)
            layout.addWidget(QLabel("المبلغ بالأرقام"))
            self.quick_amount = QLineEdit()
            self.quick_amount.setPlaceholderText("اكتب أو انسخ رقماً")
            layout.addWidget(self.quick_amount)
            row = QHBoxLayout()
            self.quick_currency = QComboBox()
            for code in self.currency_manager.get_all_currencies():
                self.quick_currency.addItem(code)
            self.quick_currency.setCurrentText("IQD")
            row.addWidget(QLabel("العملة"))
            row.addWidget(self.quick_currency)
            row.addStretch()
            layout.addLayout(row)
            self.quick_result = QPlainTextEdit()
            self.quick_result.setReadOnly(True)
            layout.addWidget(self.quick_result)
            copy_button = QPushButton("نسخ التفقيط")
            copy_button.clicked.connect(lambda: QApplication.clipboard().setText(self.quick_result.toPlainText()) if self.quick_result.toPlainText() else None)
            layout.addWidget(copy_button)
            self.quick_amount.textChanged.connect(self._update_quick_result)
            self.quick_currency.currentTextChanged.connect(self._update_quick_result)
        if value:
            self.quick_amount.setText(value)
        self._update_quick_result()
        pos = QCursor.pos()
        screen = QApplication.screenAt(pos) or QApplication.primaryScreen()
        bounds = screen.availableGeometry()
        self.quick_dialog.move(min(max(pos.x() + 15, bounds.left()), bounds.right() - self.quick_dialog.width()),
                               min(max(pos.y() + 15, bounds.top()), bounds.bottom() - self.quick_dialog.height()))
        self.quick_dialog.show()
        self.quick_dialog.raise_()
        self.quick_amount.setFocus()

    def _update_quick_result(self):
        try:
            result = self.service.tafqeet(self.quick_amount.text().strip(), self.quick_currency.currentText())
        except ValueError as error:
            result = str(error)
        self.quick_result.setPlainText(result)

    def exit_app(self):
        self._exit_requested = True
        self._quick_capture.close()
        self.tray.hide()
        QApplication.instance().quit()

    def closeEvent(self, event):
        if self.tray.isVisible() and not self._exit_requested:
            event.ignore()
            self.hide()
            self.tray.showMessage("Tafqeet Pro", "التطبيق يعمل قرب الساعة. افتحه بالنقر المزدوج على الأيقونة.", QSystemTrayIcon.MessageIcon.Information, 3000)
        else:
            event.accept()

    def _build_ui(self):
        root_widget = QWidget()
        self.setCentralWidget(root_widget)
        main_layout = QVBoxLayout(root_widget)
        main_layout.setContentsMargins(14, 12, 14, 12)
        main_layout.setSpacing(10)

        # Header Card
        header = QFrame()
        header.setObjectName("card")
        header_layout = QHBoxLayout(header)
        header_layout.setContentsMargins(16, 10, 16, 10)

        title_stack = QVBoxLayout()
        title = QLabel("التفقيط المالي الذكي — TafqeetPro")
        title.setFont(QFont("Segoe UI", 16, QFont.Weight.Bold))
        subtitle = QLabel("تحويل دقيق للأعداد والمبالغ • سجل دائم • تفقيط جماعي وتصدير تقارير")
        subtitle.setObjectName("muted")
        title_stack.addWidget(title)
        title_stack.addWidget(subtitle)
        header_layout.addLayout(title_stack)
        header_layout.addStretch()

        self.btn_theme = QPushButton()
        self.btn_theme.setObjectName("secondary")
        self.btn_theme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_theme.clicked.connect(self.toggle_theme)
        header_layout.addWidget(self.btn_theme)
        main_layout.addWidget(header)

        # Tab Widget
        self.tabs = QTabWidget()
        self.tabs.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))

        # Tab 1: Single Tafqeet
        single_tab = self._build_single_tafqeet_tab()
        self.tabs.addTab(single_tab, "  التفقيط المباشر  ")

        # Tab 2: Batch Tafqeet
        self.batch_widget = BatchTafqeetWidget(self.service.tafqeet)
        self.tabs.addTab(self.batch_widget, "  التفقيط الجماعي (Excel/CSV)  ")

        # Tab 3: Advanced History
        self.history_widget = HistoryModuleWidget(self.db_manager)
        self.history_widget.restore_requested.connect(self._restore_from_history)
        self.tabs.addTab(self.history_widget, "  سجل العمليات الدائم  ")

        # Tab 4: Currencies Manager
        self.currency_widget = CurrencyManagerWidget(self.currency_manager)
        self.currency_widget.currencies_updated.connect(self._refresh_currencies)
        self.tabs.addTab(self.currency_widget, "  إدارة العملات  ")

        # Tab 5: Office Addins (Word & Excel)
        self.office_widget = OfficeIntegrationWidget()
        self.tabs.addTab(self.office_widget, "  إضافات Office  ")

        main_layout.addWidget(self.tabs, stretch=1)

        # Footer
        footer = QLabel(
            "معالجة محلية 100% بدون إنترنت  •  اختصارات: Ctrl+C (نسخ)، Ctrl+Shift+C (نسخ مزدوج)، Ctrl+Del (مسح)"
            f"   |   المطوّر: {DEVELOPER_NAME}"
        )
        footer.setObjectName("muted")
        footer.setAlignment(Qt.AlignmentFlag.AlignCenter)
        footer.setWordWrap(True)
        main_layout.addWidget(footer)

    def _build_single_tafqeet_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        page = QWidget()
        scroll.setWidget(page)

        content = QVBoxLayout(page)
        content.setContentsMargins(12, 12, 12, 12)
        content.setSpacing(9)

        card = QFrame()
        card.setObjectName("card")
        c_layout = QVBoxLayout(card)
        c_layout.setContentsMargins(16, 14, 16, 14)
        c_layout.setSpacing(9)

        input_title = QLabel("المبلغ بالأرقام")
        input_title.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        c_layout.addWidget(input_title)

        input_row = QHBoxLayout()
        input_row.setSpacing(9)
        self.entry_amount = QLineEdit()
        self.entry_amount.setClearButtonEnabled(True)
        self.entry_amount.setPlaceholderText("مثال: ١٬٥٦٠٬٠٠٠٫٢٥ أو 1,560,000.25")
        self.entry_amount.setMinimumHeight(40)
        self.entry_amount.setFont(QFont("Segoe UI", 14))
        input_row.addWidget(self.entry_amount, stretch=1)

        self.btn_paste = QPushButton("لصق")
        self.btn_paste.setObjectName("secondary")
        self.btn_paste.setCursor(Qt.CursorShape.PointingHandCursor)
        input_row.addWidget(self.btn_paste)

        self.btn_clear = QPushButton("مسح")
        self.btn_clear.setObjectName("danger")
        self.btn_clear.setCursor(Qt.CursorShape.PointingHandCursor)
        input_row.addWidget(self.btn_clear)
        c_layout.addLayout(input_row)

        self.lbl_numeric_preview = QLabel("")
        self.lbl_numeric_preview.setObjectName("muted")
        self.lbl_numeric_preview.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        c_layout.addWidget(self.lbl_numeric_preview)

        options_title = QLabel("إعدادات التفقيط")
        options_title.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        c_layout.addWidget(options_title)

        options_row = QHBoxLayout()
        options_row.setSpacing(12)
        self.combo_currency = QComboBox()
        self.combo_language = QComboBox()
        self.combo_language.addItem("العربية", "ar")
        self.combo_language.addItem("English", "en")
        self.combo_digits = QComboBox()
        self.combo_digits.addItem("مشرقية ١٢٣", True)
        self.combo_digits.addItem("غربية 123", False)

        for label_text, widget in (
            ("العملة", self.combo_currency),
            ("لغة التفقيط", self.combo_language),
            ("شكل الأرقام", self.combo_digits),
        ):
            field = QVBoxLayout()
            label = QLabel(label_text)
            label.setObjectName("muted")
            field.addWidget(label)
            field.addWidget(widget)
            options_row.addLayout(field, stretch=1)
        c_layout.addLayout(options_row)

        check_row = QHBoxLayout()
        self.chk_affix = QCheckBox("إضافة «فقط لا غير»")
        self.chk_currency = QCheckBox("إظهار اسم العملة")
        self.chk_subunit = QCheckBox("إظهار الجزء النقدي")
        for checkbox in (self.chk_affix, self.chk_currency, self.chk_subunit):
            check_row.addWidget(checkbox)
        check_row.addStretch()
        c_layout.addLayout(check_row)

        result_header = QHBoxLayout()
        result_label = QLabel("نتيجة التفقيط")
        result_label.setObjectName("resultLabel")
        result_header.addWidget(result_label)
        result_header.addStretch()
        self.lbl_status = QLabel("")
        self.lbl_status.setObjectName("muted")
        result_header.addWidget(self.lbl_status)
        c_layout.addLayout(result_header)

        self.txt_output = QTextEdit()
        self.txt_output.setReadOnly(True)
        self.txt_output.setMinimumHeight(76)
        self.txt_output.setMaximumHeight(110)
        self.txt_output.setFont(QFont("Segoe UI", 14))
        self.txt_output.setPlaceholderText("ستظهر نتيجة التفقيط هنا فور إدخال المبلغ")
        c_layout.addWidget(self.txt_output)

        actions = QHBoxLayout()
        actions.setSpacing(8)
        self.btn_copy = QPushButton("📋 نسخ النتيجة")
        self.btn_copy.setObjectName("success")
        self.btn_copy.setCursor(Qt.CursorShape.PointingHandCursor)
        actions.addWidget(self.btn_copy)

        self.btn_copy_dual = QPushButton("📄 نسخ المبلغ والنص معاً")
        self.btn_copy_dual.setObjectName("secondary")
        self.btn_copy_dual.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_copy_dual.clicked.connect(self.copy_dual_amount_and_text)
        actions.addWidget(self.btn_copy_dual)

        self.btn_add_favorite = QPushButton("⭐ إضافة للمفضلة")
        self.btn_add_favorite.setObjectName("secondary")
        self.btn_add_favorite.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_add_favorite.clicked.connect(self._add_to_favorites)
        actions.addWidget(self.btn_add_favorite)

        actions.addStretch()

        # Single Export options
        self.btn_export_single_doc = QPushButton("تصدير مستند رسمي (Word/PDF)")
        self.btn_export_single_doc.setObjectName("secondary")
        self.btn_export_single_doc.clicked.connect(self._export_single_doc)
        actions.addWidget(self.btn_export_single_doc)

        c_layout.addLayout(actions)

        # Quick preview of recent operations
        history_header = QHBoxLayout()
        history_title = QLabel("آخر العمليات المنفذة")
        history_title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        history_header.addWidget(history_title)
        history_header.addStretch()
        self.btn_view_full_history = QPushButton("فتح السجل الدائم المتقدم ⮞")
        self.btn_view_full_history.setObjectName("secondary")
        self.btn_view_full_history.clicked.connect(lambda: self.tabs.setCurrentIndex(2))
        history_header.addWidget(self.btn_view_full_history)
        c_layout.addLayout(history_header)

        self.txt_history = QPlainTextEdit()
        self.txt_history.setReadOnly(True)
        self.txt_history.setMaximumBlockCount(30)
        self.txt_history.setMinimumHeight(80)
        self.txt_history.setFont(QFont("Segoe UI", 10))
        c_layout.addWidget(self.txt_history)

        content.addWidget(card)
        return scroll

    def _setup_shortcuts(self):
        """Keyboard shortcuts: Copy result, Copy dual, Clear, etc."""
        QShortcut(QKeySequence("Ctrl+Shift+C"), self, self.copy_dual_amount_and_text)
        QShortcut(QKeySequence("Ctrl+Del"), self, self.clear_input)
        QShortcut(QKeySequence("F5"), self, self.process_tafqeet)

    def _refresh_currencies(self):
        all_curr = self.currency_manager.get_all_currencies()
        curr_keys = list(all_curr.keys())

        # Update combo in single tab
        current_sel = self.combo_currency.currentText()
        self.combo_currency.blockSignals(True)
        self.combo_currency.clear()
        self.combo_currency.addItems(curr_keys)
        if current_sel in curr_keys:
            self.combo_currency.setCurrentText(current_sel)
        elif "IQD" in curr_keys:
            self.combo_currency.setCurrentText("IQD")
        self.combo_currency.blockSignals(False)

        # Update batch widget currencies
        self.batch_widget.set_currencies(curr_keys)
        # Update history filter currencies
        self.history_widget.update_currency_list(curr_keys)

    def _load_settings(self):
        currency = self.settings.value("currency", "IQD", type=str)
        language = self.settings.value("language", "ar", type=str)
        self.combo_currency.setCurrentText(currency if currency in self.currency_manager.get_all_currencies() else "IQD")
        language_index = self.combo_language.findData(language)
        self.combo_language.setCurrentIndex(language_index if language_index >= 0 else 0)
        eastern = self.settings.value("eastern_digits", True, type=bool)
        digits_index = self.combo_digits.findData(eastern)
        self.combo_digits.setCurrentIndex(digits_index if digits_index >= 0 else 0)
        self.chk_affix.setChecked(self.settings.value("add_affix", True, type=bool))
        self.chk_currency.setChecked(self.settings.value("include_currency", True, type=bool))
        self.chk_subunit.setChecked(self.settings.value("include_subunit", True, type=bool))

    def _connect_signals(self):
        self.entry_amount.textChanged.connect(self._handle_amount_input)
        self.btn_paste.clicked.connect(self.paste_input)
        self.btn_clear.clicked.connect(self.clear_input)
        self.btn_copy.clicked.connect(self.copy_result)
        self.combo_currency.currentIndexChanged.connect(self._settings_changed)
        self.combo_language.currentIndexChanged.connect(self._settings_changed)
        self.combo_digits.currentIndexChanged.connect(self._settings_changed)
        self.chk_affix.stateChanged.connect(self._settings_changed)
        self.chk_currency.stateChanged.connect(self._settings_changed)
        self.chk_subunit.stateChanged.connect(self._settings_changed)

    def apply_theme(self):
        self.setStyleSheet(DARK_STYLE if self.is_dark else LIGHT_STYLE)
        self.btn_theme.setText("☀  الوضع الفاتح" if self.is_dark else "☾  الوضع الداكن")

    def toggle_theme(self):
        self.is_dark = not self.is_dark
        self.settings.setValue("dark_mode", self.is_dark)
        self.apply_theme()

    def _settings_changed(self):
        self.settings.setValue("currency", self.combo_currency.currentText())
        self.settings.setValue("language", self.combo_language.currentData())
        self.settings.setValue("eastern_digits", self.combo_digits.currentData())
        self.settings.setValue("add_affix", self.chk_affix.isChecked())
        self.settings.setValue("include_currency", self.chk_currency.isChecked())
        self.settings.setValue("include_subunit", self.chk_subunit.isChecked())
        formatted = format_amount_input(
            self.entry_amount.text(),
            eastern=bool(self.combo_digits.currentData()),
        )
        if formatted != self.entry_amount.text():
            self.entry_amount.setText(formatted)
        else:
            self.process_tafqeet()

    def _handle_amount_input(self, raw_value: str):
        cursor = self.entry_amount.cursorPosition()
        prefix = raw_value[:cursor]
        normalized_prefix = normalize_input_digits(prefix)
        digits_before_cursor = sum(character.isdigit() for character in prefix)
        decimal_before_cursor = "." in normalized_prefix
        fraction_digits_before_cursor = (
            sum(character.isdigit() for character in normalized_prefix.split(".", 1)[1])
            if decimal_before_cursor else 0
        )
        formatted = format_amount_input(
            raw_value,
            eastern=bool(self.combo_digits.currentData()),
        )
        if formatted != raw_value:
            self.entry_amount.blockSignals(True)
            try:
                self.entry_amount.setText(formatted)
                cursor_position = self._formatted_cursor_position(
                    formatted,
                    digits_before_cursor,
                    decimal_before_cursor,
                    fraction_digits_before_cursor,
                )
                self.entry_amount.setCursorPosition(cursor_position)
            finally:
                self.entry_amount.blockSignals(False)
        self.process_tafqeet()

    @staticmethod
    def _formatted_cursor_position(
        formatted: str,
        digits_before_cursor: int,
        decimal_before_cursor: bool,
        fraction_digits_before_cursor: int,
    ) -> int:
        decimal_index = max(formatted.find("."), formatted.find("٫"))
        if decimal_before_cursor and decimal_index >= 0:
            return min(
                decimal_index + 1 + fraction_digits_before_cursor,
                len(formatted),
            )
        if digits_before_cursor == 0:
            return 1 if formatted.startswith(("+", "-")) else 0
        digit_count = 0
        for index, character in enumerate(formatted):
            if character.isdigit():
                digit_count += 1
                if digit_count == digits_before_cursor:
                    return index + 1
        return len(formatted)

    def _format_amount_preview(self, raw_value: str) -> str:
        normalized = normalize_input_digits(raw_value)
        if not normalized:
            return ""
        integer_text, separator, fraction_text = normalized.partition(".")
        if not integer_text:
            integer_text = "0"
        if integer_text.isdigit():
            integer_text = f"{int(integer_text):,}"
        preview = integer_text + (f".{fraction_text}" if separator else "")
        eastern = bool(self.combo_digits.currentData())
        if eastern:
            preview = preview.replace(",", "٬").replace(".", "٫")
        return format_digits(preview, eastern)

    def paste_input(self):
        self.entry_amount.setText(QApplication.clipboard().text())
        self.entry_amount.setFocus()

    def clear_input(self):
        self.history_timer.stop()
        self.entry_amount.clear()
        self.txt_output.clear()
        self.lbl_status.clear()
        self.lbl_numeric_preview.clear()

    def copy_result(self):
        result = self.txt_output.toPlainText().strip()
        if result:
            QApplication.clipboard().setText(result)
            self.lbl_status.setText("تم نسخ النتيجة")
            self.lbl_status.setStyleSheet("color: #2eae75; font-weight: 600;")
        else:
            self.lbl_status.setText("لا توجد نتيجة لنسخها")
            self.lbl_status.setStyleSheet("color: #d69b39;")

    def copy_dual_amount_and_text(self):
        """Copies both the formatted number and textual result together."""
        amount = self.entry_amount.text().strip()
        result = self.txt_output.toPlainText().strip()
        currency = self.combo_currency.currentText()
        if amount and result:
            combined = f"{amount} {currency} ({result})"
            QApplication.clipboard().setText(combined)
            self.lbl_status.setText("تم نسخ المبلغ والنص معاً")
            self.lbl_status.setStyleSheet("color: #2eae75; font-weight: 600;")
        else:
            self.lbl_status.setText("لا توجد بيانات كافية للنسخ المزدوج")
            self.lbl_status.setStyleSheet("color: #d69b39;")

    def _add_to_favorites(self):
        raw_val = self.entry_amount.text().strip()
        result = self.txt_output.toPlainText().strip()
        curr = self.combo_currency.currentText()
        lang = self.combo_language.currentData()
        if not raw_val or not result:
            QMessageBox.warning(self, "تنبيه", "يرجى تفقيط مبلغ أولاً لإضافته إلى المفضلة.")
            return

        title, ok = QInputDialog.getText(
            self, "إضافة للمفضلة", "أدخل اسماً أو وصفاً لهذا القالب/المبلغ:", text=f"مبلغ {raw_val} {curr}"
        )
        if ok and title.strip():
            self.db_manager.add_favorite(title.strip(), raw_val, curr, lang, result)
            QMessageBox.information(self, "نجاح", "تمت إضافة العملية إلى القوالب والمفضلة بنجاح.")

    def _restore_from_history(self, amount: str, currency: str, lang: str):
        self.tabs.setCurrentIndex(0)
        if currency in self.currency_manager.get_all_currencies():
            self.combo_currency.setCurrentText(currency)
        l_idx = self.combo_language.findData(lang)
        if l_idx >= 0:
            self.combo_language.setCurrentIndex(l_idx)
        self.entry_amount.setText(amount)

    def _export_single_doc(self):
        raw_val = self.entry_amount.text().strip()
        result = self.txt_output.toPlainText().strip()
        curr = self.combo_currency.currentText()
        if not raw_val or not result:
            QMessageBox.warning(self, "تنبيه", "يرجى إدخال مبلغ وتفقيطه قبل استخراج المستند.")
            return

        items = ["مستند Word (.docx) - كشف مالي", "مستند Word (.docx) - سند رسمي / عقد", "تقرير PDF (.pdf) - رسمي"]
        choice, ok = QInputDialog.getItem(self, "اختيار نوع المستند", "حدد نوع القالب المراد استخراجه:", items, 0, False)
        if not ok:
            return

        rec = [{
            "raw_amount": raw_val,
            "formatted_amount": self._format_amount_preview(raw_val),
            "currency_code": curr,
            "result_text": result,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "notes": "معاملة معتمدة",
        }]

        if "PDF" in choice:
            path, _ = QFileDialog.getSaveFileName(self, "حفظ مستند PDF", f"Tafqeet_{raw_val}.pdf", "PDF Files (*.pdf)")
            if path:
                try:
                    pdf = PDFExporter()
                    pdf.export_report(
                        path,
                        title="إشعار مالي معتمد بالتفقيط",
                        subtitle=f"تاريخ الإصدار: {datetime.now().strftime('%Y-%m-%d')} — TafqeetPro",
                        records=rec,
                    )
                    QMessageBox.information(self, "نجاح", f"تم إنشاء تقرير PDF بنجاح:\n{path}")
                except Exception as e:
                    QMessageBox.critical(self, "خطأ", f"فشل تصدير PDF: {e}")
        else:
            tpl = "contract" if "عقد" in choice else "statement"
            path, _ = QFileDialog.getSaveFileName(self, "حفظ مستند Word", f"Tafqeet_{raw_val}.docx", "Word Documents (*.docx)")
            if path:
                try:
                    DocxExporter.export_report(
                        path,
                        title="مستند إثبات مالي معتمد",
                        subtitle=f"تاريخ التوثيق: {datetime.now().strftime('%Y-%m-%d')} — TafqeetPro",
                        records=rec,
                        template_type=tpl,
                    )
                    QMessageBox.information(self, "نجاح", f"تم إنشاء مستند Word بنجاح:\n{path}")
                except Exception as e:
                    QMessageBox.critical(self, "خطأ", f"فشل تصدير Word: {e}")

    def process_tafqeet(self):
        raw_value = self.entry_amount.text().strip()
        self.history_timer.stop()
        if not raw_value:
            self.txt_output.clear()
            self.lbl_status.clear()
            self.lbl_numeric_preview.clear()
            return

        language = self.combo_language.currentData()
        currency = self.combo_currency.currentText()
        eastern = bool(self.combo_digits.currentData())
        is_arabic = language == "ar"
        direction = (
            Qt.LayoutDirection.RightToLeft if is_arabic
            else Qt.LayoutDirection.LeftToRight
        )
        alignment = (
            Qt.AlignmentFlag.AlignRight if is_arabic
            else Qt.AlignmentFlag.AlignLeft
        )
        self.entry_amount.setLayoutDirection(direction)
        self.entry_amount.setAlignment(alignment)
        self.txt_output.setLayoutDirection(direction)
        self.txt_output.setAlignment(alignment)
        try:
            self.lbl_numeric_preview.setText(
                f"المبلغ بالأرقام: \u2066{self._format_amount_preview(raw_value)}\u2069"
            )
            result = self.service.tafqeet(
                raw_value,
                currency_code=currency,
                lang=language,
                add_affix=self.chk_affix.isChecked(),
                include_currency=self.chk_currency.isChecked(),
                include_subunit=self.chk_subunit.isChecked(),
            )
            self.txt_output.setPlainText(result)
            self.lbl_status.setText("تم التفقيط")
            self.lbl_status.setStyleSheet("color: #2eae75; font-weight: 600;")
            self._pending_history_entry = (
                raw_value, currency, result, eastern, language
            )
            if self._pending_history_entry != self._last_history_entry:
                self.history_timer.start(650)
        except ValueError as error:
            self.txt_output.clear()
            self.lbl_status.setText(str(error))
            self.lbl_status.setStyleSheet("color: #e56d73;")

    def _record_history(self):
        entry = self._pending_history_entry
        if not entry or entry == self._last_history_entry:
            return
        raw_value, currency, result, eastern, language = entry
        amount = self._format_amount_preview(raw_value)
        amount = format_digits(amount, eastern)
        timestamp = datetime.now().strftime("%H:%M:%S")

        # In-memory quick preview
        self.txt_history.appendPlainText(
            f"\u2066[{timestamp}]\u2069  \u2066{amount} {currency}\u2069  ←  {result}"
        )
        self._last_history_entry = entry

        # SQLite persistent database storage
        try:
            self.db_manager.add_history(
                raw_amount=raw_value,
                formatted_amount=amount,
                currency_code=currency,
                lang=language,
                result_text=result,
            )
            # Notify history tab widget to reload data if open
            self.history_widget.load_data()
        except Exception:
            pass


def main():
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    app.setOrganizationName("TafqeetPro")
    app.setApplicationName("Tafqeet")
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    app.setWindowIcon(QIcon(str(_resource_path("TafqeetProicon.ico"))))
    window = TafqeetProApp(QSettings())
    if "--background" not in sys.argv:
        window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    if "--office-bridge" in sys.argv:
        from office_bridge import main as bridge_main
        bridge_main()
    elif "--register-addins" in sys.argv:
        import register_office_addins
        register_office_addins.register_all()
    elif "--unregister-addins" in sys.argv:
        import register_office_addins
        register_office_addins.unregister_all()
    else:
        main()
