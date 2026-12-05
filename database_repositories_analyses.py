from __future__ import annotations

import json
import sqlite3
from typing import Any


class DatasetRepository:
    def add(
        self,
        user_id: int,
        project_id: int,
        name: str,
        content: dict[str, Any],
    ) -> tuple[int, bool]:
        cursor = self.conn.execute(
            """
            INSERT INTO datasets(
                user_id, project_id, name, content_json, checksum, created_at
            )
            VALUES (?, ?, ?, ?, ?, datetime('now'))
            """,
            (
                user_id,
                project_id,
                name,
                json.dumps(content, ensure_ascii=False),
                "",
            ),
        )
        return int(cursor.lastrowid), True

    def get(self, user_id: int, dataset_id: int) -> dict[str, Any] | None:
        row = self.conn.execute(
            """
            SELECT * FROM datasets
            WHERE id = ? AND user_id = ?
            """,
            (dataset_id, user_id),
        ).fetchone()
        if not row:
            return None
        return {
            "id": row["id"],
            "content": json.loads(row["content_json"]),
        }

    def __init__(self, conn: sqlite3.Connection):
        self.conn = conn


class AnalysisRepository:
    def __init__(self, conn: sqlite3.Connection):
        self.conn = conn

    def save(
        self,
        user_id: int,
        project_id: int,
        result: Any,
        dataset_id: int,
    ) -> int:
        payload = result.to_dict()
        cursor = self.conn.execute(
            """
            INSERT INTO analyses(
                user_id, project_id, dataset_id, module, method,
                status, full_result_json, validation_status, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, 'not_validated', datetime('now'))
            """,
            (
                user_id,
                project_id,
                dataset_id,
                payload["module"],
                payload["method"],
                payload["status"],
                json.dumps(payload, ensure_ascii=False),
            ),
        )
        return int(cursor.lastrowid)

    def list(self, user_id: int, project_id: int) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            """
            SELECT id, created_at, module, method, status, validation_status
            FROM analyses
            WHERE user_id = ? AND project_id = ?
            ORDER BY id DESC
            """,
            (user_id, project_id),
        ).fetchall()
        return [dict(row) for row in rows]

    def get(self, user_id: int, analysis_id: int) -> dict[str, Any] | None:
        row = self.conn.execute(
            """
            SELECT *
            FROM analyses
            WHERE id = ? AND user_id = ?
            """,
            (analysis_id, user_id),
        ).fetchone()
        if not row:
            return None
        result = dict(row)
        result["full_result"] = json.loads(result["full_result_json"])
        return result


class AuditRepository:
    def __init__(self, conn: sqlite3.Connection):
        self.conn = conn

    def log(
        self,
        user_id: int,
        action: str,
        resource_type: str,
        resource_id: str,
        details: str,
    ) -> None:
        self.conn.execute(
            """
            INSERT INTO audit_log(
                user_id, action, resource_type, resource_id, details, created_at
            )
            VALUES (?, ?, ?, ?, ?, datetime('now'))
            """,
            (
                user_id,
                action,
                resource_type,
                resource_id,
                details,
            ),
        )