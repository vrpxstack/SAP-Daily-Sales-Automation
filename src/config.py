from __future__ import annotations

import json
import os
import tempfile
from datetime import date
from pathlib import Path
from typing import Any, Callable

try:
    from sqlite_store import clean_database_runs, database_path, extract_query_to_database
except ImportError:
    from .sqlite_store import clean_database_runs, database_path, extract_query_to_database

PROJECT_ROOT = Path(__file__).resolve().parent.parent
CONFIG_FILE = PROJECT_ROOT / "config" / "config.json"


def load_config(config_file: Path = CONFIG_FILE) -> dict[str, Any]:
    if not config_file.exists():
        raise FileNotFoundError(f"Configuration file not found:\n{config_file}")
    with open(config_file, "r", encoding="utf-8") as handle:
        config = json.load(handle)
    if not isinstance(config, dict):
        raise ValueError(f"Configuration file must contain a JSON object:\n{config_file}")
    return config


def save_config(config: dict[str, Any], config_file: Path = CONFIG_FILE) -> None:
    """Write configuration atomically via a temporary file in the same directory."""
    config_file.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        dir=str(config_file.parent),
        prefix=f".{config_file.name}.",
        suffix=".tmp",
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(config, handle, indent=2, ensure_ascii=False)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_name, config_file)
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def get_project_path(configured_path: str | Path, project_root: Path = PROJECT_ROOT) -> Path:
    path = Path(configured_path)
    return path if path.is_absolute() else project_root / path


def get_batch_size(config: dict[str, Any], default: int = 25000) -> int:
    raw = config.get("database", {}).get("batch_size", default)
    try:
        value = int(raw)
    except (TypeError, ValueError) as exc:
        raise ValueError("database.batch_size must be a positive integer.") from exc
    if value < 1:
        raise ValueError("database.batch_size must be at least 1.")
    return value


def get_cleaner_rules(config: dict[str, Any]) -> dict[str, Any]:
    rules = config.get("cleaner", {})
    if not isinstance(rules, dict):
        raise ValueError("cleaner configuration section must be a JSON object.")
    return rules


def get_reconciliation_config(config: dict[str, Any]) -> dict[str, Any]:
    raw = config.get("reconciliation", {})
    if not isinstance(raw, dict):
        raise ValueError("reconciliation configuration section must be a JSON object.")
    fy_start_month = int(raw.get("fy_start_month", 4))
    if not 1 <= fy_start_month <= 12:
        raise ValueError("reconciliation.fy_start_month must be between 1 and 12.")
    max_pct = float(raw.get("max_unverified_cancellation_pct", 10.0))
    if not 0.0 <= max_pct <= 100.0:
        raise ValueError("reconciliation.max_unverified_cancellation_pct must be between 0 and 100.")
    return {
        "fy_start_month": fy_start_month,
        "max_unverified_cancellation_pct": max_pct,
        "backup_before_migration": bool(raw.get("backup_before_migration", True)),
        "backup_directory": raw.get("backup_directory", "database/backups"),
    }


def load_sql(config: dict[str, Any], project_root: Path = PROJECT_ROOT) -> str:
    sql_file = config.get("report", {}).get("sql_file", "sql/Daily_Report_Template.sql")
    sql_path = get_project_path(sql_file, project_root=project_root)
    if not sql_path.exists():
        raise FileNotFoundError(f"SQL file not found:\n{sql_path}")
    return sql_path.read_text(encoding="utf-8-sig")


def prepare_sql(sql: str, from_date: date, to_date: date) -> str:
    if not isinstance(from_date, date) or not isinstance(to_date, date):
        raise TypeError("from_date and to_date must be date instances.")
    if "@@FROM_DATE@@" not in sql:
        raise ValueError("FROM DATE placeholder was not found in the SQL file.")
    if "@@TO_DATE@@" not in sql:
        raise ValueError("TO DATE placeholder was not found in the SQL file.")
    return (
        sql.replace("@@FROM_DATE@@", from_date.strftime("%Y-%m-%d"))
        .replace("@@TO_DATE@@", to_date.strftime("%Y-%m-%d"))
    )


def run_pipeline(
    from_date: date,
    to_date: date,
    status_callback: Callable[[str], None] | None = None,
    config: dict[str, Any] | None = None,
    project_root: Path = PROJECT_ROOT,
    clean_after_extract: bool = True,
) -> dict[str, Any]:
    """Run headless SAP HANA extraction into SQLite, optionally followed by cleaning."""
    if from_date > to_date:
        raise ValueError("From Date cannot be later than To Date.")
    notify = status_callback or (lambda _msg: None)
    cfg = config if config is not None else load_config()
    batch_size = get_batch_size(cfg)
    notify("Loading SQL report...")
    sql = prepare_sql(load_sql(cfg, project_root=project_root), from_date, to_date)
    notify(f"Extracting SAP HANA data into SQLite in {batch_size:,}-row batches...")
    extraction = extract_query_to_database(
        cfg,
        sql,
        from_date,
        to_date,
        project_root,
        batch_size=batch_size,
        reconciliation_config=get_reconciliation_config(cfg),
        progress_callback=lambda count: notify(f"Stored {count:,} raw records in SQLite..."),
    )
    cleaning = None
    if clean_after_extract:
        db_path = database_path(cfg, project_root)
        notify("Cleaning extracted RAW records in SQLite...")
        cleaning = clean_database_runs(
            db_path,
            [extraction["run_id"]],
            batch_size=batch_size,
            cleaner_rules=get_cleaner_rules(cfg),
            progress_callback=lambda _run_id, totals: notify(
                f"Cleaning: {totals['source_rows']:,} rows processed | "
                f"{totals['cleaned_rows']:,} cleaned | {totals['review_rows']:,} review rows"
            ),
        )
    return {"extraction": extraction, "cleaning": cleaning}
