from __future__ import annotations

import json
import sqlite3
from pathlib import Path
from typing import Any, Iterable

from .utils import now_iso

SCHEMA = """
PRAGMA journal_mode=WAL;
PRAGMA foreign_keys=ON;

CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE NOT NULL,
    password_hash TEXT NOT NULL,
    role TEXT NOT NULL DEFAULT 'user',
    active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS clients (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    ragione_sociale TEXT NOT NULL,
    piva TEXT,
    cf TEXT,
    sede TEXT,
    amministratore TEXT,
    ateco TEXT,
    capitale_sociale TEXT,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    UNIQUE(piva)
);

CREATE TABLE IF NOT EXISTS documents (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sha256 TEXT UNIQUE NOT NULL,
    original_filename TEXT NOT NULL,
    stored_path TEXT NOT NULL,
    client_id INTEGER,
    ragione_sociale TEXT,
    piva TEXT,
    cf TEXT,
    doc_type TEXT NOT NULL,
    doc_date TEXT,
    amount_total REAL,
    confidence REAL NOT NULL DEFAULT 0,
    status TEXT NOT NULL DEFAULT 'archiviato',
    extracted_text TEXT,
    metadata_json TEXT,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    FOREIGN KEY(client_id) REFERENCES clients(id)
);

CREATE TABLE IF NOT EXISTS training_examples (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    text_signature TEXT NOT NULL,
    keywords_json TEXT,
    doc_type TEXT,
    client_id INTEGER,
    piva TEXT,
    ragione_sociale TEXT,
    confidence REAL NOT NULL DEFAULT 0.0,
    source TEXT NOT NULL DEFAULT 'manual',
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS corrections (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    document_id INTEGER,
    corrected_client_id INTEGER,
    corrected_doc_type TEXT,
    notes TEXT,
    created_at TEXT NOT NULL,
    FOREIGN KEY(document_id) REFERENCES documents(id),
    FOREIGN KEY(corrected_client_id) REFERENCES clients(id)
);

CREATE TABLE IF NOT EXISTS activity_log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    level TEXT NOT NULL DEFAULT 'INFO',
    action TEXT NOT NULL,
    message TEXT,
    data_json TEXT,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT,
    updated_at TEXT NOT NULL
);
"""

FTS_SCHEMA = """
CREATE VIRTUAL TABLE IF NOT EXISTS document_fts
USING fts5(document_id UNINDEXED, title, body, metadata);
"""

def connect(db_path: str | Path) -> sqlite3.Connection:
    conn = sqlite3.connect(str(db_path), check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys=ON;")
    return conn

def init_db(db_path: str | Path) -> None:
    conn = connect(db_path)
    try:
        conn.executescript(SCHEMA)
        try:
            conn.executescript(FTS_SCHEMA)
        except sqlite3.OperationalError:
            pass
        conn.commit()
    finally:
        conn.close()

def row_to_dict(row) -> dict:
    return dict(row) if row is not None else {}

def execute(db_path: str | Path, sql: str, params: tuple | list = ()) -> int:
    conn = connect(db_path)
    try:
        cur = conn.execute(sql, params)
        conn.commit()
        return int(cur.lastrowid or 0)
    finally:
        conn.close()

def query_all(db_path: str | Path, sql: str, params: tuple | list = ()) -> list[dict]:
    conn = connect(db_path)
    try:
        return [dict(r) for r in conn.execute(sql, params).fetchall()]
    finally:
        conn.close()

def query_one(db_path: str | Path, sql: str, params: tuple | list = ()) -> dict | None:
    conn = connect(db_path)
    try:
        row = conn.execute(sql, params).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()

def log_event(db_path: str | Path, action: str, message: str = "", level: str = "INFO", data: dict | None = None) -> None:
    execute(
        db_path,
        "INSERT INTO activity_log(level, action, message, data_json, created_at) VALUES(?,?,?,?,?)",
        (level, action, message, json.dumps(data or {}, ensure_ascii=False), now_iso())
    )

def get_setting(db_path: str | Path, key: str, default: str | None = None) -> str | None:
    row = query_one(db_path, "SELECT value FROM settings WHERE key=?", (key,))
    return row["value"] if row else default

def set_setting(db_path: str | Path, key: str, value: str) -> None:
    execute(
        db_path,
        "INSERT INTO settings(key,value,updated_at) VALUES(?,?,?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at",
        (key, value, now_iso())
    )
