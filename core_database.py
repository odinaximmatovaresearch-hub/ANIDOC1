from __future__ import annotations

import sqlite3
import shutil
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterator

from core.exceptions import DatabaseError


@contextmanager
def connect(database: str) -> Iterator[sqlite3.Connection]:
    path = Path(database)
    if path.parent != Path("."):
        path.parent.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(str(path), timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")

    try:
        yield conn
        conn.commit()
    except Exception as exc:
        conn.rollback()
        raise DatabaseError(str(exc)) from exc
    finally:
        conn.close()


def migrate(database: str, backup_dir: str = "backups") -> None:
    path = Path(database)
    backup_path = Path(backup_dir)
    backup_path.mkdir(parents=True, exist_ok=True)

    if path.exists():
        stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        backup_file = backup_path / f"{path.stem}-{stamp}{path.suffix}"
        if backup_file != path:
            shutil.copy2(path, backup_file)

    with connect(database) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS datasets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                project_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                content_json TEXT NOT NULL,
                checksum TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS analyses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                project_id INTEGER NOT NOT NULL,
                dataset_id INTEGER,
                module TEXT NOT NULL,
                method TEXT NOT NULL,
                status TEXT NOT NULL,
                full_result_json TEXT NOT NULL,
                validation_status TEXT NOT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                action TEXT NOT NULL,
                resource_type TEXT NOT NULL,
                resource_id TEXT NOT NULL,
                details TEXT,
                created_at TEXT NOT NULL
            )
            """
        )
