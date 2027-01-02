from __future__ import annotations

import json
import os
import sqlite3
from datetime import date, datetime
from pathlib import Path
from typing import Any

try:
    from reconciliation import (
        build_doc_line_key,
        canonical_payload_hash,
        compute_fy_label,
        is_full_fy_range,
    )
except ImportError:
    from .reconciliation import (
        build_doc_line_key,
        canonical_payload_hash,
        compute_fy_label,
        is_full_fy_range,
    )

CURRENT_SCHEMA_VERSION = 3

_V1_SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS schema_metadata (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS extraction_runs (
    run_id TEXT PRIMARY KEY,
    report_name TEXT NOT NULL,
    from_date TEXT NOT NULL,
    to_date TEXT NOT NULL,
    started_at TEXT NOT NULL,
    completed_at TEXT,
    status TEXT NOT NULL,
    row_count INTEGER NOT NULL DEFAULT 0,
    source_columns_json TEXT,
    error_text TEXT
);
CREATE TABLE IF NOT EXISTS raw_sales_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id TEXT NOT NULL REFERENCES extraction_runs(run_id),
    source_row_number INTEGER NOT NULL,
    row_json TEXT NOT NULL,
    row_hash TEXT NOT NULL,
    UNIQUE(run_id, source_row_number)
);
CREATE INDEX IF NOT EXISTS idx_raw_sales_run ON raw_sales_rows(run_id, id);
CREATE TABLE IF NOT EXISTS cleaned_sales_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id TEXT NOT NULL REFERENCES extraction_runs(run_id),
    source_row_number INTEGER NOT NULL,
    row_json TEXT NOT NULL,
    row_hash TEXT NOT NULL,
    UNIQUE(run_id, source_row_number)
);
CREATE TABLE IF NOT EXISTS validation_results (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id TEXT NOT NULL REFERENCES extraction_runs(run_id),
    source_row_number INTEGER NOT NULL,
    severity TEXT NOT NULL,
    field_name TEXT,
    message TEXT NOT NULL,
    details_json TEXT
);
CREATE TABLE IF NOT EXISTS export_customers (
    party_code TEXT PRIMARY KEY,
    party_name TEXT,
    first_seen_date TEXT,
    last_seen_date TEXT,
    source_run_id TEXT REFERENCES extraction_runs(run_id)
);
CREATE TABLE IF NOT EXISTS cancellation_adjustments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    source_run_id TEXT NOT NULL REFERENCES extraction_runs(run_id),
    document_type TEXT,
    document_number TEXT NOT NULL,
    document_date TEXT,
    adjustment_type TEXT NOT NULL,
    detected_at TEXT NOT NULL,
    details_json TEXT,
    UNIQUE(source_run_id, document_type, document_number, adjustment_type)
);
CREATE INDEX IF NOT EXISTS idx_runs_dates ON extraction_runs(from_date, to_date, status);
CREATE INDEX IF NOT EXISTS idx_cleaned_sales_run ON cleaned_sales_rows(run_id, id);
CREATE INDEX IF NOT EXISTS idx_validation_run ON validation_results(run_id, source_row_number);
"""

_V2_TABLES_SQL = """
CREATE TABLE IF NOT EXISTS schema_migrations (
    version INTEGER PRIMARY KEY,
    name TEXT NOT NULL,
    applied_at TEXT NOT NULL,
    backup_path TEXT
);
CREATE TABLE IF NOT EXISTS raw_payloads (
    payload_hash TEXT PRIMARY KEY,
    row_json TEXT NOT NULL,
    first_seen_run_id TEXT REFERENCES extraction_runs(run_id),
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS extraction_run_lines (
    run_id TEXT NOT NULL REFERENCES extraction_runs(run_id),
    source_row_number INTEGER NOT NULL,
    doc_line_key TEXT NOT NULL,
    key_source TEXT NOT NULL,
    payload_hash TEXT NOT NULL REFERENCES raw_payloads(payload_hash),
    PRIMARY KEY (run_id, source_row_number)
);
CREATE TABLE IF NOT EXISTS sales_documents_current (
    doc_line_key TEXT PRIMARY KEY,
    key_source TEXT NOT NULL,
    fy_label TEXT,
    doc_type TEXT,
    invoice_no TEXT,
    invoice_date TEXT,
    party_code TEXT,
    party_name TEXT,
    branch TEXT,
    item_code TEXT,
    serial_batch TEXT,
    quantity REAL,
    amount REAL,
    cgst_amt REAL,
    sgst_amt REAL,
    igst_amt REAL,
    total_amount REAL,
    status TEXT NOT NULL DEFAULT 'ACTIVE',
    payload_hash TEXT NOT NULL REFERENCES raw_payloads(payload_hash),
    first_run_id TEXT REFERENCES extraction_runs(run_id),
    last_run_id TEXT REFERENCES extraction_runs(run_id),
    last_seen_at TEXT NOT NULL,
    cancelled_at TEXT,
    cancellation_run_id TEXT REFERENCES extraction_runs(run_id)
);
CREATE TABLE IF NOT EXISTS reconciliation_runs (
    recon_id TEXT PRIMARY KEY,
    run_id TEXT NOT NULL REFERENCES extraction_runs(run_id),
    fy_label TEXT,
    mode TEXT NOT NULL,
    new_count INTEGER NOT NULL DEFAULT 0,
    updated_count INTEGER NOT NULL DEFAULT 0,
    unchanged_count INTEGER NOT NULL DEFAULT 0,
    cancelled_count INTEGER NOT NULL DEFAULT 0,
    duplicate_key_count INTEGER NOT NULL DEFAULT 0,
    started_at TEXT NOT NULL,
    completed_at TEXT,
    status TEXT NOT NULL,
    error_text TEXT
);
CREATE INDEX IF NOT EXISTS idx_run_lines_key ON extraction_run_lines(doc_line_key, run_id);
CREATE INDEX IF NOT EXISTS idx_current_fy_status_date ON sales_documents_current(fy_label, status, invoice_date);
CREATE INDEX IF NOT EXISTS idx_current_party ON sales_documents_current(party_code, status);
CREATE INDEX IF NOT EXISTS idx_current_invoice ON sales_documents_current(invoice_no);
CREATE INDEX IF NOT EXISTS idx_current_payload ON sales_documents_current(payload_hash);
"""

_V3_SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS cleaned_sales_current (
    doc_line_key TEXT PRIMARY KEY,
    key_source TEXT NOT NULL,
    source_origin TEXT NOT NULL DEFAULT 'hana_auto',
    fy_label TEXT,
    status TEXT NOT NULL DEFAULT 'ACTIVE',
    document_type TEXT,
    party_code TEXT,
    party_name TEXT,
    sale_classification TEXT,
    branch TEXT,
    invoice_no TEXT,
    sale_type TEXT,
    sale_nature TEXT,
    sale_category TEXT,
    invoice_date TEXT,
    invoice_month TEXT,
    product_code TEXT,
    product_family TEXT,
    hsn_code TEXT,
    serial_batch_no TEXT,
    quantity REAL,
    uom TEXT,
    line_amount REAL,
    cgst_amount REAL,
    cgst_rate REAL,
    sgst_amount REAL,
    sgst_rate REAL,
    igst_amount REAL,
    igst_rate REAL,
    total_gst_rate REAL,
    total_amount REAL,
    division TEXT,
    ar_credit_memo TEXT,
    payload_hash TEXT NOT NULL REFERENCES raw_payloads(payload_hash),
    cleaned_hash TEXT NOT NULL,
    cleaner_version TEXT NOT NULL,
    rules_hash TEXT NOT NULL,
    last_run_id TEXT REFERENCES extraction_runs(run_id),
    updated_at TEXT NOT NULL,
    cancelled_at TEXT
);
CREATE TABLE IF NOT EXISTS cleaned_sales_validation_current (
    doc_line_key TEXT PRIMARY KEY REFERENCES cleaned_sales_current(doc_line_key),
    source_excel_row INTEGER,
    invoice_no TEXT,
    invoice_date TEXT,
    party_code TEXT,
    product_code TEXT,
    serial_batch_no TEXT,
    cgst_validation TEXT,
    sgst_validation TEXT,
    igst_validation TEXT,
    validation_status TEXT,
    validation_details TEXT,
    duplicate_invoice_item INTEGER NOT NULL DEFAULT 0,
    reconciliation_difference REAL,
    original_cgst_rate REAL,
    original_sgst_rate REAL,
    original_igst_rate REAL,
    cleaner_version TEXT NOT NULL,
    rules_hash TEXT NOT NULL,
    last_run_id TEXT REFERENCES extraction_runs(run_id),
    updated_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_csc_status_date ON cleaned_sales_current(status, invoice_date);
CREATE INDEX IF NOT EXISTS idx_csc_fy_status_date ON cleaned_sales_current(fy_label, status, invoice_date);
CREATE INDEX IF NOT EXISTS idx_csc_date_division ON cleaned_sales_current(invoice_date, division);
CREATE INDEX IF NOT EXISTS idx_csc_date_family ON cleaned_sales_current(invoice_date, product_family);
CREATE INDEX IF NOT EXISTS idx_csc_date_product ON cleaned_sales_current(invoice_date, product_code);
CREATE INDEX IF NOT EXISTS idx_csc_branch ON cleaned_sales_current(branch);
CREATE INDEX IF NOT EXISTS idx_csc_type ON cleaned_sales_current(sale_type, sale_nature, sale_category);
CREATE INDEX IF NOT EXISTS idx_csc_product_nocase ON cleaned_sales_current(product_code COLLATE NOCASE);
CREATE INDEX IF NOT EXISTS idx_csc_customer_nocase ON cleaned_sales_current(party_name COLLATE NOCASE);
CREATE INDEX IF NOT EXISTS idx_csc_invoice_nocase ON cleaned_sales_current(invoice_no COLLATE NOCASE);
CREATE INDEX IF NOT EXISTS idx_csc_payload ON cleaned_sales_current(payload_hash);
CREATE INDEX IF NOT EXISTS idx_csvc_status ON cleaned_sales_validation_current(validation_status);
CREATE INDEX IF NOT EXISTS idx_csvc_run ON cleaned_sales_validation_current(last_run_id);
CREATE VIEW IF NOT EXISTS v_sales_facts_active AS
SELECT
    doc_line_key, key_source, source_origin, fy_label, status,
    document_type, party_code, party_name, sale_classification, branch,
    invoice_no, sale_type, sale_nature, sale_category, invoice_date, invoice_month,
    product_code, product_family, hsn_code, serial_batch_no, quantity, uom,
    line_amount, cgst_amount, cgst_rate, sgst_amount, sgst_rate,
    igst_amount, igst_rate, total_gst_rate, total_amount, division, ar_credit_memo,
    payload_hash, cleaned_hash, cleaner_version, rules_hash, last_run_id,
    updated_at, cancelled_at
FROM cleaned_sales_current
WHERE status = 'ACTIVE';
"""


def _table_exists(connection: sqlite3.Connection, table_name: str) -> bool:
    row = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table_name,)
    ).fetchone()
    return row is not None


def _column_names(connection: sqlite3.Connection, table_name: str) -> set[str]:
    return {row[1] for row in connection.execute(f"PRAGMA table_info({table_name})").fetchall()}


def get_schema_version(connection: sqlite3.Connection) -> int:
    if not _table_exists(connection, "schema_metadata"):
        return 0
    row = connection.execute(
        "SELECT value FROM schema_metadata WHERE key='schema_version'"
    ).fetchone()
    if not row:
        return 0
    try:
        return int(row[0])
    except (TypeError, ValueError):
        return 0


def _has_existing_data(connection: sqlite3.Connection) -> bool:
    if not _table_exists(connection, "extraction_runs"):
        return False
    return connection.execute("SELECT COUNT(*) FROM extraction_runs").fetchone()[0] > 0


def backup_sqlite_database(
    db_path: Path | str,
    backup_dir: Path | str | None = None,
    reason: str = "backup",
) -> Path:
    """Create and integrity-check an online SQLite backup via a temp file + atomic replace."""
    source_path = Path(db_path)
    if not source_path.is_file():
        raise FileNotFoundError(f"Database file not found for backup: {source_path}")
    target_dir = Path(backup_dir) if backup_dir else source_path.parent / "backups"
    target_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    safe_reason = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in reason)
    final_path = target_dir / f"{source_path.stem}_{safe_reason}_{timestamp}.sqlite3"
    tmp_path = target_dir / f".{final_path.name}.tmp"

    source = sqlite3.connect(str(source_path), timeout=60)
    destination = sqlite3.connect(str(tmp_path), timeout=60)
    try:
        source.backup(destination)
        check = destination.execute("PRAGMA integrity_check").fetchone()
        if not check or str(check[0]).lower() != "ok":
            raise RuntimeError(f"Backup integrity check failed: {check}")
        destination.close()
        source.close()
        os.replace(tmp_path, final_path)
        return final_path
    except Exception:
        try:
            destination.close()
        except Exception:
            pass
        try:
            source.close()
        except Exception:
            pass
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except OSError:
            pass
        raise


def _migrate_v1_to_v2(
    connection: sqlite3.Connection,
    backup_path: Path | None,
    fy_start_month: int = 4,
) -> None:
    now_iso = datetime.now().astimezone().isoformat()
    with connection:
        for statement in _V2_TABLES_SQL.strip().split(";"):
            stmt = statement.strip()
            if stmt:
                connection.execute(stmt)

        run_cols = _column_names(connection, "extraction_runs")
        if "fy_label" not in run_cols:
            connection.execute("ALTER TABLE extraction_runs ADD COLUMN fy_label TEXT")
        if "is_full_fy" not in run_cols:
            connection.execute("ALTER TABLE extraction_runs ADD COLUMN is_full_fy INTEGER NOT NULL DEFAULT 0")

        cxl_cols = _column_names(connection, "cancellation_adjustments")
        if "doc_line_key" not in cxl_cols:
            connection.execute("ALTER TABLE cancellation_adjustments ADD COLUMN doc_line_key TEXT")
        if "reversal_run_id" not in cxl_cols:
            connection.execute("ALTER TABLE cancellation_adjustments ADD COLUMN reversal_run_id TEXT")
        connection.execute(
            "CREATE INDEX IF NOT EXISTS idx_cxl_doc_key ON cancellation_adjustments(doc_line_key)"
        )

        # Backfill FY metadata on existing extraction runs.
        runs = connection.execute("SELECT run_id, from_date, to_date FROM extraction_runs").fetchall()
        fy_updates = []
        for run_id, from_text, to_text in runs:
            try:
                from_dt = date.fromisoformat(from_text[:10])
                to_dt = date.fromisoformat(to_text[:10])
                fy_updates.append((
                    compute_fy_label(from_dt, to_dt, fy_start_month),
                    1 if is_full_fy_range(from_dt, to_dt, fy_start_month) else 0,
                    run_id,
                ))
            except (TypeError, ValueError):
                continue
        if fy_updates:
            connection.executemany(
                "UPDATE extraction_runs SET fy_label=?, is_full_fy=? WHERE run_id=?",
                fy_updates,
            )

        # Backfill legacy v1 raw_sales_rows into content-addressed tables without deleting raw_sales_rows.
        if _table_exists(connection, "raw_sales_rows"):
            cursor = connection.execute(
                "SELECT run_id, source_row_number, row_json FROM raw_sales_rows ORDER BY run_id, source_row_number"
            )
            payload_batch = []
            line_batch = []
            while True:
                rows = cursor.fetchmany(5000)
                if not rows:
                    break
                for run_id, source_row_number, row_json in rows:
                    row_dict = json.loads(row_json)
                    canonical_json, payload_hash = canonical_payload_hash(row_dict)
                    doc_line_key, key_source = build_doc_line_key(row_dict)
                    payload_batch.append((payload_hash, canonical_json, run_id, now_iso))
                    line_batch.append((run_id, source_row_number, doc_line_key, key_source, payload_hash))
                connection.executemany(
                    "INSERT OR IGNORE INTO raw_payloads(payload_hash,row_json,first_seen_run_id,created_at) VALUES(?,?,?,?)",
                    payload_batch,
                )
                connection.executemany(
                    "INSERT OR IGNORE INTO extraction_run_lines(run_id,source_row_number,doc_line_key,key_source,payload_hash) VALUES(?,?,?,?,?)",
                    line_batch,
                )
                payload_batch.clear()
                line_batch.clear()

        connection.execute(
            "INSERT OR REPLACE INTO schema_migrations(version,name,applied_at,backup_path) VALUES(?,?,?,?)",
            (2, "consolidated_fy_and_delta_raw", now_iso, str(backup_path) if backup_path else None),
        )
        connection.execute(
            "INSERT OR REPLACE INTO schema_metadata(key,value) VALUES('schema_version','2')"
        )


def _migrate_v2_to_v3(
    connection: sqlite3.Connection,
    backup_path: Path | None,
) -> None:
    now_iso = datetime.now().astimezone().isoformat()
    with connection:
        for statement in _V3_SCHEMA_SQL.strip().split(";"):
            stmt = statement.strip()
            if stmt:
                connection.execute(stmt)
        connection.execute(
            "INSERT OR REPLACE INTO schema_migrations(version,name,applied_at,backup_path) VALUES(?,?,?,?)",
            (3, "shared_cleaned_sales_current", now_iso, str(backup_path) if backup_path else None),
        )
        connection.execute(
            "INSERT OR REPLACE INTO schema_metadata(key,value) VALUES('schema_version','3')"
        )


def migrate_database(
    connection: sqlite3.Connection,
    db_path: Path | str,
    *,
    backup_before_migration: bool = True,
    backup_dir: Path | str | None = None,
    fy_start_month: int = 4,
) -> dict[str, Any]:
    """Ensure schema is at CURRENT_SCHEMA_VERSION, backing up existing data before upgrading."""
    current = get_schema_version(connection)
    if current == CURRENT_SCHEMA_VERSION:
        return {"previous_version": current, "current_version": current, "applied": [], "backup_path": None}
    if current > CURRENT_SCHEMA_VERSION:
        raise RuntimeError(
            f"Database schema version {current} is newer than supported version {CURRENT_SCHEMA_VERSION}."
        )

    backup_path: Path | None = None
    if backup_before_migration and current >= 1 and _has_existing_data(connection):
        backup_path = backup_sqlite_database(
            db_path,
            backup_dir=backup_dir,
            reason=f"pre_v{CURRENT_SCHEMA_VERSION}",
        )

    applied: list[int] = []
    if current < 1:
        connection.executescript(_V1_SCHEMA_SQL)
        with connection:
            connection.execute(
                "INSERT OR REPLACE INTO schema_metadata(key,value) VALUES('schema_version','1')"
            )
        current = 1
        applied.append(1)

    if current < 2:
        _migrate_v1_to_v2(connection, backup_path, fy_start_month=fy_start_month)
        applied.append(2)

    if current < 3:
        _migrate_v2_to_v3(connection, backup_path)
        applied.append(3)

    return {
        "previous_version": current if not applied else (applied[0] - 1),
        "current_version": CURRENT_SCHEMA_VERSION,
        "applied": applied,
        "backup_path": backup_path,
    }
