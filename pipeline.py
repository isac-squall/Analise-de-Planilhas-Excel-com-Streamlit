"""Validation and persistence helpers for the spreadsheet data pipeline."""

from __future__ import annotations

import json
import logging
import uuid
from pathlib import Path
from typing import Iterable

import pandas as pd
from sqlalchemy import create_engine, text


ISSUE_COLUMNS = [
    "severity",
    "issue_code",
    "column_name",
    "row_number",
    "message",
    "value",
]


def validate_dataframe(
    df: pd.DataFrame,
    required_columns: Iterable[str] = (),
    date_columns: Iterable[str] = (),
    numeric_columns: Iterable[str] = (),
    duplicate_source: pd.DataFrame | None = None,
) -> pd.DataFrame:
    """Return a row-level report of required-column, null, duplicate and type issues."""
    issues: list[dict[str, object]] = []

    def add_issue(
        severity: str,
        issue_code: str,
        column_name: str | None,
        row_number: int | None,
        message: str,
        value: object = None,
    ) -> None:
        issues.append(
            {
                "severity": severity,
                "issue_code": issue_code,
                "column_name": column_name,
                "row_number": row_number,
                "message": message,
                "value": None if value is None else str(value),
            }
        )

    for column in dict.fromkeys(required_columns):
        if column not in df.columns:
            add_issue(
                "error",
                "missing_required_column",
                column,
                None,
                f"Coluna obrigatória ausente: {column}",
            )

    for column in df.columns:
        null_rows = df.index[df[column].isna()].tolist()
        if null_rows:
            add_issue(
                "warning",
                "null_value",
                str(column),
                None,
                f"{len(null_rows)} valor(es) nulo(s) na coluna {column}",
                len(null_rows),
            )

    duplicate_rows = (duplicate_source if duplicate_source is not None else df).duplicated(
        keep=False
    ).tolist()
    for row_number, is_duplicate in enumerate(duplicate_rows, start=1):
        if is_duplicate:
            add_issue(
                "warning",
                "duplicate_row",
                None,
                row_number,
                "Linha duplicada",
            )

    for column in dict.fromkeys(numeric_columns):
        if column not in df.columns:
            continue
        parsed = pd.to_numeric(df[column], errors="coerce")
        invalid_rows = (df[column].notna() & parsed.isna()).tolist()
        for row_number, is_invalid in enumerate(invalid_rows, start=1):
            if is_invalid:
                add_issue(
                    "error",
                    "invalid_numeric",
                    str(column),
                    row_number,
                    f"Valor não numérico na coluna {column}",
                    df[column].iloc[row_number - 1],
                )

    for column in dict.fromkeys(date_columns):
        if column not in df.columns:
            continue
        parsed = pd.to_datetime(
            df[column], format="mixed", errors="coerce", dayfirst=True
        )
        invalid_rows = (df[column].notna() & parsed.isna()).tolist()
        for row_number, is_invalid in enumerate(invalid_rows, start=1):
            if is_invalid:
                add_issue(
                    "error",
                    "invalid_date",
                    str(column),
                    row_number,
                    f"Data inválida na coluna {column}",
                    df[column].iloc[row_number - 1],
                )

    return pd.DataFrame(issues, columns=ISSUE_COLUMNS)


def transform_dataframe(
    df: pd.DataFrame,
    date_columns: Iterable[str] = (),
    numeric_columns: Iterable[str] = (),
) -> pd.DataFrame:
    """Apply explicitly selected date and numeric conversions without mutating input."""
    transformed = df.copy()
    for column in numeric_columns:
        if column in transformed.columns:
            transformed[column] = pd.to_numeric(
                transformed[column], errors="coerce"
            )
    for column in date_columns:
        if column in transformed.columns:
            transformed[column] = pd.to_datetime(
                transformed[column],
                format="mixed",
                errors="coerce",
                dayfirst=True,
            )
    return transformed


def _get_logger() -> logging.Logger:
    log_path = Path("logs") / "pipeline.log"
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("spreadsheet_pipeline")
    logger.setLevel(logging.INFO)
    if not any(
        isinstance(handler, logging.FileHandler)
        and Path(handler.baseFilename) == log_path.resolve()
        for handler in logger.handlers
    ):
        handler = logging.FileHandler(log_path, encoding="utf-8")
        handler.setFormatter(
            logging.Formatter("%(asctime)s %(levelname)s %(message)s")
        )
        logger.addHandler(handler)
    return logger


def _record_frame(
    df: pd.DataFrame, run_id: str, source_file: str, created_at: pd.Timestamp
) -> pd.DataFrame:
    records = json.loads(
        df.to_json(orient="records", date_format="iso", force_ascii=False)
    )
    return pd.DataFrame(
        [
            {
                "run_id": run_id,
                "row_number": row_number,
                "source_file": source_file[:260],
                "record_json": json.dumps(
                    record, ensure_ascii=False, separators=(",", ":")
                ),
                "created_at": created_at,
            }
            for row_number, record in enumerate(records, start=1)
        ],
        columns=[
            "run_id",
            "row_number",
            "source_file",
            "record_json",
            "created_at",
        ],
    )


def persist_sqlserver_pipeline(
    raw_df: pd.DataFrame,
    staging_df: pd.DataFrame,
    validation_report: pd.DataFrame,
    source_file: str,
    connection_string: str,
) -> dict[str, object]:
    """Persist raw/staging rows, materialize treated rows in SQL, and log the run."""
    logger = _get_logger()
    run_id = str(uuid.uuid4())
    issue_count = len(validation_report)
    error_count = int(
        validation_report["severity"].eq("error").sum()
    ) if "severity" in validation_report.columns else 0

    if error_count:
        logger.error(
            "run_id=%s status=blocked source=%s errors=%s",
            run_id,
            source_file,
            error_count,
        )
        raise ValueError(
            f"Pipeline bloqueado por {error_count} erro(s) de validação. "
            f"Identificador da execução: {run_id}"
        )
    if staging_df.empty:
        logger.error("run_id=%s status=blocked reason=empty_staging", run_id)
        raise ValueError("Não há linhas para persistir na camada staging.")

    engine = None
    try:
        engine = create_engine(connection_string, pool_pre_ping=True)
        started_at = pd.Timestamp.now(tz="UTC").tz_localize(None)
        raw_records = _record_frame(raw_df, run_id, source_file, started_at)
        staging_records = _record_frame(staging_df, run_id, source_file, started_at)
        with engine.begin() as connection:
            for schema in ("raw", "staging", "treated", "control"):
                connection.execute(
                    text(
                        f"IF SCHEMA_ID(N'{schema}') IS NULL "
                        f"EXEC(N'CREATE SCHEMA [{schema}]')"
                    )
                )

            for schema in ("raw", "staging", "treated"):
                connection.execute(
                    text(
                        f"""
                        IF OBJECT_ID(N'[{schema}].[records]', N'U') IS NULL
                        CREATE TABLE [{schema}].[records] (
                            run_id uniqueidentifier NOT NULL,
                            row_number bigint NOT NULL,
                            source_file nvarchar(260) NOT NULL,
                            record_json nvarchar(max) NOT NULL,
                            created_at datetime2 NOT NULL
                        )
                        """
                    )
                )

            connection.execute(
                text(
                    """
                    IF OBJECT_ID(N'[control].[pipeline_runs]', N'U') IS NULL
                    CREATE TABLE [control].[pipeline_runs] (
                        run_id uniqueidentifier NOT NULL PRIMARY KEY,
                        source_file nvarchar(260) NOT NULL,
                        status nvarchar(20) NOT NULL,
                        raw_rows bigint NOT NULL,
                        staging_rows bigint NOT NULL,
                        treated_rows bigint NOT NULL,
                        issue_count bigint NOT NULL,
                        started_at datetime2 NOT NULL,
                        completed_at datetime2 NULL
                    )
                    """
                )
            )
            connection.execute(
                text(
                    """
                    IF OBJECT_ID(N'[control].[validation_issues]', N'U') IS NULL
                    CREATE TABLE [control].[validation_issues] (
                        run_id uniqueidentifier NOT NULL,
                        severity nvarchar(20) NOT NULL,
                        issue_code nvarchar(100) NOT NULL,
                        column_name nvarchar(256) NULL,
                        row_number bigint NULL,
                        message nvarchar(max) NOT NULL,
                        value nvarchar(max) NULL
                    )
                    """
                )
            )
            connection.execute(
                text(
                    """
                    IF OBJECT_ID(N'[treated].[kpi_summary]', N'U') IS NULL
                    CREATE TABLE [treated].[kpi_summary] (
                        run_id uniqueidentifier NOT NULL,
                        kpi_name nvarchar(100) NOT NULL,
                        kpi_value decimal(38, 4) NOT NULL,
                        created_at datetime2 NOT NULL
                    )
                    """
                )
            )
            connection.execute(
                text(
                    """
                    INSERT INTO [control].[pipeline_runs]
                        (run_id, source_file, status, raw_rows, staging_rows,
                         treated_rows, issue_count, started_at)
                    VALUES
                        (:run_id, :source_file, N'running', :raw_rows,
                         :staging_rows, 0, :issue_count, :started_at)
                    """
                ),
                {
                    "run_id": run_id,
                    "source_file": source_file[:260],
                    "raw_rows": len(raw_records),
                    "staging_rows": len(staging_records),
                    "issue_count": issue_count,
                    "started_at": started_at,
                },
            )

            if not raw_records.empty:
                raw_records.to_sql(
                    "records", connection, schema="raw", if_exists="append",
                    index=False, chunksize=400,
                )
            if not staging_records.empty:
                staging_records.to_sql(
                    "records", connection, schema="staging", if_exists="append",
                    index=False, chunksize=400,
                )
            if not validation_report.empty:
                report_to_save = validation_report.copy()
                report_to_save.insert(0, "run_id", run_id)
                report_to_save.to_sql(
                    "validation_issues",
                    connection,
                    schema="control",
                    if_exists="append",
                    index=False,
                    chunksize=400,
                )

            connection.execute(
                text(
                    """
                    INSERT INTO [treated].[records]
                        (run_id, row_number, source_file, record_json, created_at)
                    SELECT run_id, row_number, source_file, record_json, created_at
                    FROM [staging].[records]
                    WHERE run_id = :run_id
                    """
                ),
                {"run_id": run_id},
            )
            treated_rows = connection.execute(
                text(
                    """
                    SELECT COUNT_BIG(*)
                    FROM [treated].[records]
                    WHERE run_id = :run_id
                    """
                ),
                {"run_id": run_id},
            ).scalar_one()
            connection.execute(
                text(
                    """
                    INSERT INTO [treated].[kpi_summary]
                        (run_id, kpi_name, kpi_value, created_at)
                    SELECT :run_id, N'total_records',
                           CONVERT(decimal(38, 4), COUNT_BIG(*)),
                           SYSUTCDATETIME()
                    FROM [treated].[records]
                    WHERE run_id = :run_id
                    UNION ALL
                    SELECT :run_id, N'null_values',
                           COALESCE(
                               SUM(TRY_CONVERT(decimal(38, 4), value)), 0
                           ),
                           SYSUTCDATETIME()
                    FROM [control].[validation_issues]
                    WHERE run_id = :run_id AND issue_code = N'null_value'
                    UNION ALL
                    SELECT :run_id, N'duplicate_rows',
                           CONVERT(decimal(38, 4), COUNT_BIG(*)),
                           SYSUTCDATETIME()
                    FROM [control].[validation_issues]
                    WHERE run_id = :run_id AND issue_code = N'duplicate_row'
                    UNION ALL
                    SELECT :run_id, N'validation_errors',
                           CONVERT(decimal(38, 4), COUNT_BIG(*)),
                           SYSUTCDATETIME()
                    FROM [control].[validation_issues]
                    WHERE run_id = :run_id AND severity = N'error'
                    """
                ),
                {"run_id": run_id},
            )
            completed_at = pd.Timestamp.now(tz="UTC").tz_localize(None)
            connection.execute(
                text(
                    """
                    UPDATE [control].[pipeline_runs]
                    SET status = N'succeeded', treated_rows = :treated_rows,
                        completed_at = :completed_at
                    WHERE run_id = :run_id
                    """
                ),
                {
                    "run_id": run_id,
                    "treated_rows": treated_rows,
                    "completed_at": completed_at,
                },
            )
        logger.info(
            "run_id=%s status=succeeded source=%s raw_rows=%s staging_rows=%s "
            "treated_rows=%s issues=%s",
            run_id,
            source_file,
            len(raw_records),
            len(staging_records),
            treated_rows,
            issue_count,
        )
        return {
            "run_id": run_id,
            "status": "succeeded",
            "raw_rows": len(raw_records),
            "staging_rows": len(staging_records),
            "treated_rows": int(treated_rows),
            "issue_count": issue_count,
        }
    except Exception:
        logger.exception("run_id=%s status=failed source=%s", run_id, source_file)
        raise
    finally:
        if engine is not None:
            engine.dispose()
