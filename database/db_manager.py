# -*- coding: utf-8 -*-
"""
Database manager for TafqeetPro.
Stores operations history, favorites/templates, and custom currency definitions.
Works with SQLite in safe user-writable local paths (not _MEIPASS).
"""

import os
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def get_app_data_dir() -> Path:
    """
    Returns a persistent, user-writable directory for TafqeetPro data.
    Ensures safe operation under PyInstaller onefile / frozen EXE.
    """
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        base_dir = Path(local_app_data) / "TafqeetPro"
    else:
        base_dir = Path.home() / ".tafqeetpro"
    base_dir.mkdir(parents=True, exist_ok=True)
    return base_dir


def get_default_db_path() -> Path:
    return get_app_data_dir() / "tafqeet_history.db"


class DatabaseManager:
    """Manages SQLite database for Tafqeet operations and favorites."""

    def __init__(self, db_path: Optional[str or Path] = None):
        self.db_path = Path(db_path) if db_path else get_default_db_path()
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _get_connection(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self):
        conn = self._get_connection()
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS history (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        raw_amount TEXT NOT NULL,
                        formatted_amount TEXT NOT NULL,
                        currency_code TEXT NOT NULL,
                        lang TEXT NOT NULL DEFAULT 'ar',
                        result_text TEXT NOT NULL,
                        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                        notes TEXT DEFAULT ''
                    )
                    """
                )
                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS favorites (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        title TEXT NOT NULL,
                        raw_amount TEXT NOT NULL,
                        currency_code TEXT NOT NULL,
                        lang TEXT NOT NULL DEFAULT 'ar',
                        result_text TEXT NOT NULL,
                        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                    )
                    """
                )
                cursor.execute("CREATE INDEX IF NOT EXISTS idx_history_date ON history(created_at)")
                cursor.execute("CREATE INDEX IF NOT EXISTS idx_history_currency ON history(currency_code)")
        finally:
            conn.close()

    def add_history(
        self,
        raw_amount: str,
        formatted_amount: str,
        currency_code: str,
        lang: str,
        result_text: str,
        notes: str = "",
    ) -> int:
        conn = self._get_connection()
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    """
                    INSERT INTO history (raw_amount, formatted_amount, currency_code, lang, result_text, notes)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (raw_amount, formatted_amount, currency_code, lang, result_text, notes),
                )
                return cursor.lastrowid
        finally:
            conn.close()

    def get_history(
        self,
        search_query: Optional[str] = None,
        currency_code: Optional[str] = None,
        date_from: Optional[str] = None,
        date_to: Optional[str] = None,
        limit: int = 200,
    ) -> List[Dict[str, Any]]:
        query = "SELECT * FROM history WHERE 1=1"
        params: List[Any] = []

        if currency_code and currency_code != "ALL":
            query += " AND currency_code = ?"
            params.append(currency_code)

        if date_from:
            query += " AND created_at >= ?"
            params.append(f"{date_from} 00:00:00")

        if date_to:
            query += " AND created_at <= ?"
            params.append(f"{date_to} 23:59:59")

        if search_query:
            query += " AND (raw_amount LIKE ? OR formatted_amount LIKE ? OR result_text LIKE ? OR notes LIKE ?)"
            wildcard = f"%{search_query.strip()}%"
            params.extend([wildcard, wildcard, wildcard, wildcard])

        query += " ORDER BY id DESC LIMIT ?"
        params.append(limit)

        conn = self._get_connection()
        try:
            cursor = conn.cursor()
            cursor.execute(query, params)
            rows = cursor.fetchall()
            return [dict(row) for row in rows]
        finally:
            conn.close()

    def delete_history_item(self, record_id: int) -> bool:
        conn = self._get_connection()
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute("DELETE FROM history WHERE id = ?", (record_id,))
                return cursor.rowcount > 0
        finally:
            conn.close()

    def clear_all_history(self):
        conn = self._get_connection()
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute("DELETE FROM history")
        finally:
            conn.close()

    # Favorites management
    def add_favorite(
        self,
        title: str,
        raw_amount: str,
        currency_code: str,
        lang: str,
        result_text: str,
    ) -> int:
        conn = self._get_connection()
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    """
                    INSERT INTO favorites (title, raw_amount, currency_code, lang, result_text)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (title, raw_amount, currency_code, lang, result_text),
                )
                return cursor.lastrowid
        finally:
            conn.close()

    def get_favorites(self) -> List[Dict[str, Any]]:
        conn = self._get_connection()
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT * FROM favorites ORDER BY id DESC")
            return [dict(row) for row in cursor.fetchall()]
        finally:
            conn.close()

    def delete_favorite(self, fav_id: int) -> bool:
        conn = self._get_connection()
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute("DELETE FROM favorites WHERE id = ?", (fav_id,))
                return cursor.rowcount > 0
        finally:
            conn.close()

    # Backup & Restore
    def backup_database(self, destination_path: str or Path) -> bool:
        dest = Path(destination_path)
        dest.parent.mkdir(parents=True, exist_ok=True)
        conn = self._get_connection()
        try:
            backup_conn = sqlite3.connect(str(dest))
            with backup_conn:
                conn.backup(backup_conn)
            backup_conn.close()
            return True
        finally:
            conn.close()

    def restore_database(self, source_path: str or Path) -> bool:
        src = Path(source_path)
        if not src.exists():
            raise FileNotFoundError(f"ملف النسخة الاحتياطية غير موجود: {src}")
        test_conn = sqlite3.connect(str(src))
        try:
            cur = test_conn.cursor()
            cur.execute("SELECT count(*) FROM sqlite_master")
            cur.fetchone()
        finally:
            test_conn.close()

        shutil.copy2(str(src), str(self.db_path))
        self._init_db()
        return True
