from __future__ import annotations

import sqlite3
from datetime import datetime, timezone
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATABASE_PATH = PROJECT_ROOT / "data" / "mvp.sqlite3"

SOURCE_DWG = (
    PROJECT_ROOT
    / "dwg"
    / "source"
    / "DOCXXX_Drawing_00.1_Station_LT_Chassis_VX.dwg"
)


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def get_connection() -> sqlite3.Connection:
    DATABASE_PATH.parent.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(DATABASE_PATH, timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA busy_timeout = 30000")
    return connection


def initialize_database() -> None:
    with get_connection() as connection:
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS test_inputs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                project_name TEXT NOT NULL,
                drawing_number TEXT NOT NULL,
                description TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS drawing_jobs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                input_id INTEGER NOT NULL,
                status TEXT NOT NULL DEFAULT 'PENDING'
                    CHECK (
                        status IN (
                            'PENDING',
                            'PROCESSING',
                            'COMPLETED',
                            'FAILED'
                        )
                    ),
                source_path TEXT NOT NULL,
                output_path TEXT,
                error_message TEXT,
                created_at TEXT NOT NULL,
                started_at TEXT,
                completed_at TEXT,
                FOREIGN KEY (input_id) REFERENCES test_inputs(id)
            );
            """
        )


def create_input_and_job(
    project_name: str,
    drawing_number: str,
    description: str,
) -> tuple[int, int]:
    created_at = utc_now()

    with get_connection() as connection:
        input_cursor = connection.execute(
            """
            INSERT INTO test_inputs (
                project_name,
                drawing_number,
                description,
                created_at
            )
            VALUES (?, ?, ?, ?)
            """,
            (
                project_name.strip(),
                drawing_number.strip(),
                description.strip(),
                created_at,
            ),
        )

        input_id = int(input_cursor.lastrowid)

        job_cursor = connection.execute(
            """
            INSERT INTO drawing_jobs (
                input_id,
                status,
                source_path,
                created_at
            )
            VALUES (?, 'PENDING', ?, ?)
            """,
            (
                input_id,
                str(SOURCE_DWG),
                created_at,
            ),
        )

        return input_id, int(job_cursor.lastrowid)


def list_test_inputs() -> list[dict]:
    with get_connection() as connection:
        rows = connection.execute(
            """
            SELECT
                id,
                project_name,
                drawing_number,
                description,
                created_at
            FROM test_inputs
            ORDER BY id DESC
            """
        ).fetchall()

    return [dict(row) for row in rows]


def list_drawing_jobs() -> list[dict]:
    with get_connection() as connection:
        rows = connection.execute(
            """
            SELECT
                drawing_jobs.id,
                drawing_jobs.status,
                test_inputs.project_name,
                test_inputs.drawing_number,
                drawing_jobs.source_path,
                drawing_jobs.output_path,
                drawing_jobs.error_message,
                drawing_jobs.created_at,
                drawing_jobs.started_at,
                drawing_jobs.completed_at
            FROM drawing_jobs
            JOIN test_inputs
                ON test_inputs.id = drawing_jobs.input_id
            ORDER BY drawing_jobs.id DESC
            """
        ).fetchall()

    return [dict(row) for row in rows]
