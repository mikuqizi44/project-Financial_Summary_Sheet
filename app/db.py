"""SQLite 持久化层：所有状态都落本地库，刷新页面不丢失。"""
import sqlite3
from contextlib import contextmanager
from datetime import datetime

from .config import DB_PATH, STORAGE_DIR, UPLOAD_DIR


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def init_db():
    STORAGE_DIR.mkdir(parents=True, exist_ok=True)
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    with connect() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS settings (
                key   TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS import_files (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                rel_path    TEXT NOT NULL UNIQUE,
                file_name   TEXT NOT NULL,
                category    TEXT,
                month       INTEGER,
                selected    INTEGER NOT NULL DEFAULT 1,
                read_status TEXT NOT NULL DEFAULT '待解析',
                note        TEXT NOT NULL DEFAULT '',
                uploaded_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS details (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                batch_id    TEXT,
                year        INTEGER,
                month       INTEGER,
                period      TEXT,
                category    TEXT,
                subject     TEXT,
                amount      REAL NOT NULL DEFAULT 0,
                source_file TEXT,
                status      TEXT NOT NULL DEFAULT 'pending',
                class_name  TEXT,
                major       TEXT,
                created_at  TEXT
            );
            CREATE TABLE IF NOT EXISTS mappings (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                subject    TEXT NOT NULL UNIQUE,
                class_name TEXT NOT NULL,
                major      TEXT NOT NULL DEFAULT '',
                source     TEXT NOT NULL DEFAULT 'manual',
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS preset_mappings (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                subject    TEXT NOT NULL UNIQUE,
                class_name TEXT NOT NULL,
                major      TEXT NOT NULL DEFAULT '',
                saved_at   TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_details_status ON details(status);
            CREATE INDEX IF NOT EXISTS idx_mappings_subject ON mappings(subject);
            """
        )
        conn.execute("INSERT OR IGNORE INTO settings(key,value) VALUES('year','')")


@contextmanager
def connect():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def get_setting(key, default=""):
    with connect() as conn:
        row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return row["value"] if row else default


def set_setting(key, value):
    with connect() as conn:
        conn.execute(
            "INSERT INTO settings(key,value) VALUES(?,?) "
            "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (key, str(value)),
        )
