"""Local database of parts and revisions checked ready for production release."""

from __future__ import annotations

import os
import sqlite3
from datetime import datetime
from pathlib import Path

RECENT_LIMIT = 50


def db_path() -> Path:
    override = (os.environ.get("EE_PRODUCTION_CHECKED_DB") or "").strip()
    if override:
        path = Path(override)
        path.parent.mkdir(parents=True, exist_ok=True)
        return path
    root = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    folder = Path(root) / "ElectronicsEngineeringAssistant"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / "production_release_checked.sqlite"


def _connect() -> sqlite3.Connection:
    conn = sqlite3.connect(db_path(), timeout=10)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS production_release_checked (
            workspace TEXT NOT NULL,
            part_number TEXT NOT NULL COLLATE NOCASE,
            revision TEXT NOT NULL COLLATE NOCASE,
            checked_at TEXT NOT NULL,
            bypassed INTEGER NOT NULL DEFAULT 0,
            PRIMARY KEY (workspace, part_number, revision)
        )
        """
    )
    return conn


def _row(row: sqlite3.Row) -> dict:
    return {
        "part_number": row["part_number"],
        "revision": row["revision"],
        "checked_at": row["checked_at"],
        "bypassed": bool(row["bypassed"]),
    }


def list_recent(workspace: str, limit: int = RECENT_LIMIT) -> list[dict]:
    conn = _connect()
    try:
        rows = conn.execute(
            """
            SELECT part_number, revision, checked_at, bypassed
            FROM production_release_checked
            WHERE workspace = ?
            ORDER BY checked_at DESC, rowid DESC
            LIMIT ?
            """,
            (workspace, limit),
        ).fetchall()
    finally:
        conn.close()
    return [_row(row) for row in rows]


def upsert(
    workspace: str,
    part_number: str,
    revision: str,
    bypassed: bool,
) -> list[dict]:
    checked_at = datetime.now().astimezone().isoformat(timespec="microseconds")
    conn = _connect()
    try:
        conn.execute(
            """
            INSERT INTO production_release_checked
                (workspace, part_number, revision, checked_at, bypassed)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(workspace, part_number, revision) DO UPDATE SET
                checked_at = excluded.checked_at,
                bypassed = excluded.bypassed,
                part_number = excluded.part_number,
                revision = excluded.revision
            """,
            (workspace, part_number.strip(), revision.strip(), checked_at, 1 if bypassed else 0),
        )
        conn.commit()
    finally:
        conn.close()
    return list_recent(workspace)
