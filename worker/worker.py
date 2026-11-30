from __future__ import annotations

import shutil
import sqlite3
import sys
import traceback
from datetime import datetime, timezone
from pathlib import Path

import pythoncom
import win32com.client


PROJECT_ROOT = Path(__file__).resolve().parent.parent
APP_DIRECTORY = PROJECT_ROOT / "app"
DATABASE_PATH = PROJECT_ROOT / "data" / "mvp.sqlite3"
WORKING_DIRECTORY = PROJECT_ROOT / "dwg" / "working"

OUTPUT_DIRECTORY = Path(
    r"C:\Users\556910\Desktop\Chassis_Automation\5.Waste"
)

BLOCK_NAME = "MCB"
ATTRIBUTE_TAG = "MCB_NAME"
DRAFTSIGHT_PROG_ID = "DraftSight.Application"


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def get_connection() -> sqlite3.Connection:
    connection = sqlite3.connect(DATABASE_PATH, timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA busy_timeout = 30000")
    return connection


def claim_next_job() -> dict | None:
    with get_connection() as connection:
        connection.execute("BEGIN IMMEDIATE")

        row = connection.execute(
            """
            SELECT
                drawing_jobs.id AS job_id,
                drawing_jobs.input_id,
                drawing_jobs.source_path,
                test_inputs.project_name,
                test_inputs.drawing_number,
                test_inputs.description
            FROM drawing_jobs
            JOIN test_inputs
                ON test_inputs.id = drawing_jobs.input_id
            WHERE drawing_jobs.status = 'PENDING'
            ORDER BY drawing_jobs.id
            LIMIT 1
            """
        ).fetchone()

        if row is None:
            connection.commit()
            return None

        connection.execute(
            """
            UPDATE drawing_jobs
            SET
                status = 'PROCESSING',
                started_at = ?,
                error_message = NULL
            WHERE id = ?
              AND status = 'PENDING'
            """,
            (
                utc_now(),
                row["job_id"],
            ),
        )

        connection.commit()
        return dict(row)


def mark_completed(job_id: int, output_path: Path) -> None:
    with get_connection() as connection:
        connection.execute(
            """
            UPDATE drawing_jobs
            SET
                status = 'COMPLETED',
                output_path = ?,
                error_message = NULL,
                completed_at = ?
            WHERE id = ?
            """,
            (
                str(output_path),
                utc_now(),
                job_id,
            ),
        )


def mark_failed(job_id: int, error_message: str) -> None:
    with get_connection() as connection:
        connection.execute(
            """
            UPDATE drawing_jobs
            SET
                status = 'FAILED',
                error_message = ?,
                completed_at = ?
            WHERE id = ?
            """,
            (
                error_message[:4000],
                utc_now(),
                job_id,
            ),
        )


def as_list(com_result) -> list:
    if com_result is None:
        return []

    try:
        return list(com_result)
    except TypeError:
        return [com_result]


def prepare_working_copy(job: dict) -> Path:
    source_path = Path(job["source_path"])

    if not source_path.is_file():
        raise FileNotFoundError(
            f"Kaynak DWG bulunamadı: {source_path}"
        )

    WORKING_DIRECTORY.mkdir(parents=True, exist_ok=True)

    working_path = (
        WORKING_DIRECTORY
        / f"JOB-{job['job_id']:04d}_{source_path.name}"
    )

    if working_path.exists():
        raise FileExistsError(
            f"Çalışma kopyası zaten mevcut: {working_path}"
        )

    shutil.copy2(source_path, working_path)

    # Kaynak salt okunur olsa bile çalışma kopyası yazılabilir olmalı.
    working_path.chmod(working_path.stat().st_mode | 0o200)

    return working_path


def open_working_document(app, working_path: Path):
    normalized_path = str(working_path.resolve())

    app.Visible = True
    app.AbortRunningCommand()

    document = app.OpenDocument2(
        normalized_path,
        win32com.client.constants.dsDocumentOpen_Default,
        win32com.client.constants.dsEncoding_Default,
    )

    if document is None:
        raise RuntimeError(
            "DraftSight çalışma DWG'sini açamadı: "
            f"{working_path}"
        )

    opened_path = str(document.GetPathName())

    if Path(opened_path).resolve() != working_path.resolve():
        raise RuntimeError(
            "DraftSight tarafından açılan belge beklenen "
            "çalışma kopyası değil. "
            f"Beklenen: {working_path}; Açılan: {opened_path}"
        )

    return document


def update_attributes(document, drawing_number: str) -> int:
    if not document.HasBlockDefinition(BLOCK_NAME):
        raise RuntimeError(
            f"Block definition bulunamadı: {BLOCK_NAME}"
        )

    block_definition = document.GetBlockDefinition(BLOCK_NAME)
    block_instances = as_list(
        block_definition.GetBlockInstances()
    )

    if not block_instances:
        raise RuntimeError(
            f"Block instance bulunamadı: {BLOCK_NAME}"
        )

    changed_count = 0

    for block_instance in block_instances:
        attributes = as_list(
            block_instance.GetAttributeInstances()
        )

        for attribute in attributes:
            tag_name = str(attribute.GetName())

            if tag_name.casefold() != ATTRIBUTE_TAG.casefold():
                continue

            attribute.Value = drawing_number
            changed_count += 1

    if changed_count == 0:
        raise RuntimeError(
            f"{BLOCK_NAME} block instance'larında "
            f"{ATTRIBUTE_TAG} attribute'u bulunamadı."
        )

    return changed_count


def process_job(job: dict) -> tuple[Path, int]:
    working_path = prepare_working_copy(job)

    OUTPUT_DIRECTORY.mkdir(parents=True, exist_ok=True)

    output_path = (
        OUTPUT_DIRECTORY
        / (
            f"JOB-{job['job_id']:04d}_"
            f"{Path(job['source_path']).name}"
        )
    )

    if output_path.exists():
        raise FileExistsError(
            f"Çıktı dosyası zaten mevcut: {output_path}"
        )

    pythoncom.CoInitialize()

    app = None
    document = None

    try:
        app = win32com.client.gencache.EnsureDispatch(
            DRAFTSIGHT_PROG_ID
        )

        document = open_working_document(
            app=app,
            working_path=working_path,
        )

        changed_count = update_attributes(
            document=document,
            drawing_number=job["drawing_number"],
        )

        # Yalnızca working copy kaydedilir.
        document.Save()

        # DraftSight dosya kilidini bıraksın.
        app.CloseDocument(str(working_path.resolve()), False)
        document = None

        # Kaydedilmiş working copy yeni output DWG olarak kopyalanır.
        shutil.copy2(working_path, output_path)

        if not output_path.is_file():
            raise RuntimeError(
                f"Çıktı DWG oluşturulamadı: {output_path}"
            )

        return output_path, changed_count

    finally:
        if app is not None and document is not None:
            try:
                app.CloseDocument(
                    str(working_path.resolve()),
                    False,
                )
            except Exception:
                pass

        pythoncom.CoUninitialize()


def main() -> int:
    if not DATABASE_PATH.is_file():
        print(f"SQLite bulunamadı: {DATABASE_PATH}")
        return 1

    job = claim_next_job()

    if job is None:
        print("PENDING çizim işi bulunamadı.")
        return 0

    print(
        f"Job {job['job_id']} alındı. "
        f"drawing_number={job['drawing_number']!r}"
    )

    try:
        output_path, changed_count = process_job(job)

        mark_completed(
            job_id=job["job_id"],
            output_path=output_path,
        )

        print(
            f"COMPLETED: Job {job['job_id']}; "
            f"değiştirilen attribute={changed_count}; "
            f"çıktı={output_path}"
        )

        return 0

    except Exception:
        error_message = traceback.format_exc()
        mark_failed(job["job_id"], error_message)

        print(
            f"FAILED: Job {job['job_id']}\n"
            f"{error_message}"
        )

        return 1


if __name__ == "__main__":
    sys.exit(main())
