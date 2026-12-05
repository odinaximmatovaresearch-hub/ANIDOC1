from __future__ import annotations

import os
import sqlite3
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator

from core.exceptions import DatabaseError


@contextmanager
def connect(database: str) -> Iterator[sqlite3.Connection]:
    path = Path(database)

    if path.parent != Path("."):
        path.parent.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(str(path), timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")

    try:
        yield connection
        connection.commit()
    except Exception as exc:
        connection.rollback()
        raise DatabaseError(str(exc)) from exc
    finally:
        connection.close()


def migrate(database: str, backup_dir: str = "backups") -> None:
    """Base migration entry point.

    The repository's app-level SCHEMA remains the source of truth until dedicated
    migrations are implemented.
    """
    path = Path(database)
    backup_path = Path(backup_dir)
    backup_path.mkdir(parents=True, exist_ok=True)

    if path.exists():
        backup_name = f"{path.stem}-pre-migration-{database_timestamp()}{path.suffix}"
        backup_file = backup_path / backup_name
        if backup_file != path:
            import shutil
            shutil.copy2(path, backup_file)

    with connect(database) as conn:
        conn.execute("SELECT 1")


def database_timestamp() -> str:
    from datetime import datetime, timezone
    return datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")