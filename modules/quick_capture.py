"""Windows global Ctrl+T shortcut, with selected text copied from the active app."""

import ctypes
from ctypes import wintypes

from PyQt6.QtCore import QAbstractNativeEventFilter, QTimer
from PyQt6.QtWidgets import QApplication


class _Point(ctypes.Structure):
    _fields_ = [("x", wintypes.LONG), ("y", wintypes.LONG)]


class _Msg(ctypes.Structure):
    _fields_ = [("hwnd", wintypes.HWND), ("message", wintypes.UINT),
                ("wParam", wintypes.WPARAM), ("lParam", wintypes.LPARAM),
                ("time", wintypes.DWORD), ("pt", _Point), ("lPrivate", wintypes.DWORD)]


class QuickCapture(QAbstractNativeEventFilter):
    HOTKEY_ID = 0x5446

    def __init__(self, on_number):
        super().__init__()
        self.on_number = on_number
        self.user32 = ctypes.windll.user32
        self.active = bool(self.user32.RegisterHotKey(None, self.HOTKEY_ID, 0x0002 | 0x4000, ord("T")))
        if self.active:
            QApplication.instance().installNativeEventFilter(self)

    def nativeEventFilter(self, event_type, message):
        if event_type == b"windows_generic_MSG":
            msg = _Msg.from_address(int(message))
            if msg.message == 0x0312 and msg.wParam == self.HOTKEY_ID:
                QTimer.singleShot(0, self._capture)
                return True, 0
        return False, 0

    def _keys(self, letter):
        self.user32.keybd_event(0x11, 0, 0, 0)
        self.user32.keybd_event(ord(letter), 0, 0, 0)
        self.user32.keybd_event(ord(letter), 0, 2, 0)
        self.user32.keybd_event(0x11, 0, 2, 0)

    def _capture(self):
        clipboard = QApplication.clipboard()
        previous = {}
        mime = clipboard.mimeData()
        for fmt in mime.formats():
            previous[fmt] = mime.data(fmt)
        clipboard.clear()
        self._keys("C")

        def finish():
            selected = clipboard.text().strip()
            from PyQt6.QtCore import QMimeData
            restored = QMimeData()
            for fmt, data in previous.items():
                restored.setData(fmt, data)
            clipboard.setMimeData(restored)
            if not self.on_number(selected):
                self.user32.UnregisterHotKey(None, self.HOTKEY_ID)
                self._keys("T")
                QTimer.singleShot(350, self._register)

        QTimer.singleShot(180, finish)

    def _register(self):
        self.active = bool(self.user32.RegisterHotKey(None, self.HOTKEY_ID, 0x0002 | 0x4000, ord("T")))

    def close(self):
        if self.active:
            self.user32.UnregisterHotKey(None, self.HOTKEY_ID)
