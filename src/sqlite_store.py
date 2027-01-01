from __future__ import annotations

import csv
import hashlib
import json
import logging
import math
import os
import sqlite3
import tempfile
import uuid
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable, Sequence

try:
    from migrations import CURRENT_SCHEMA_VERSION, get_schema_version, migrate_database
    from reconciliation import (
        build_doc_line_key,
        canonical_payload_hash,
        compute_fy_label,
        fy_label_for_date,
        is_full_fy_range,
        json_value as _json_value,
        reconcile_run,
    )
except ImportError:
    from .migrations import CURRENT_SCHEMA_VERSION, get_schema_version, migrate_database
    from .reconciliation import (
        build_doc_line_key,
        canonical_payload_hash,
        compute_fy_label,
        fy_label_for_date,
        is_full_fy_range,
        json_value as _json_value,
        reconcile_run,
    )

SCHEMA_VERSION = CURRENT_SCHEMA_VERSION
MAX_EXCEL_DATA_ROWS = 1_048_575
_DUPLICATE_DETAIL_MSG = "Duplicate invoice/code/batch combination retained"

logger = logging.getLogger(__name__)


def _validate_batch_size(batch_size: int) -> int:
    value = int(batch_size)
    if value < 1:
        raise ValueError("batch_size must be at least 1.")
    return value


def _import_cleaner_helpers():
    try:
        from cleaner_engine import clean_dataframe, clean_header, is_export_invoice_no
    except ImportError:
        from .cleaner_engine import clean_dataframe, clean_header, is_export_invoice_no
    return clean_dataframe, clean_header, is_export_invoice_no


def _import_cleaner_metadata():
    try:
        from cleaner_engine import CLEANER_VERSION, cleaner_rules_hash
    except ImportError:
        from .cleaner_engine import CLEANER_VERSION, cleaner_rules_hash
    return CLEANER_VERSION, cleaner_rules_hash


def _iso_date_str(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    if not text or text.lower() in ("nan", "none", "nat"):
        return None
    return text[:10] if len(text) >= 10 else text


def _real_or_none(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        num = float(value)
    except (TypeError, ValueError):
        return None
    return num if math.isfinite(num) else None


def _text_or_none(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text or text.lower() in ("nan", "none", "nat"):
        return None
    return text


def _sync_staged_run_to_current(
    connection: sqlite3.Connection,
    run_id: str,
    cleaner_version: str,
    rules_hash: str,
    *,
    fy_start_month: int = 4,
    source_origin: str = "hana_auto",
    chunk_size: int = 5000,
) -> tuple[int, int]:
    """Incrementally upsert typed rows from temp._stage_cleaned/_stage_validation into *_current tables."""
    now_iso = datetime.now().astimezone().isoformat()
    line_meta = {
        row[0]: (row[1], row[2], row[3])
        for row in connection.execute(
            "SELECT source_row_number, doc_line_key, key_source, payload_hash "
            "FROM extraction_run_lines WHERE run_id=?",
            (run_id,),
        ).fetchall()
    }
    if not line_meta:
        return 0, 0

    doc_state = {
        row[0]: (row[1], row[2], row[3])
        for row in connection.execute(
            """SELECT s.doc_line_key, s.status, s.fy_label, s.cancelled_at
               FROM sales_documents_current s
               JOIN extraction_run_lines l ON l.doc_line_key = s.doc_line_key
               WHERE l.run_id=?""",
            (run_id,),
        ).fetchall()
    }
    existing_current = {
        row[0]: (row[1], row[2], row[3], row[4], row[5])
        for row in connection.execute(
            """SELECT c.doc_line_key, c.payload_hash, c.cleaned_hash, c.cleaner_version, c.rules_hash, c.status
               FROM cleaned_sales_current c
               JOIN extraction_run_lines l ON l.doc_line_key = c.doc_line_key
               WHERE l.run_id=?""",
            (run_id,),
        ).fetchall()
    }

    cursor = connection.execute(
        """SELECT c.source_row_number, c.row_json, c.row_hash, v.details_json
           FROM temp._stage_cleaned c
           LEFT JOIN temp._stage_validation v ON v.source_row_number = c.source_row_number
           ORDER BY c.source_row_number"""
    )
    upserted = 0
    skipped = 0
    current_batch = []
    validation_batch = []

    while True:
        rows = cursor.fetchmany(chunk_size)
        if not rows:
            break
        for source_row_number, row_json, cleaned_hash, val_details_json in rows:
            meta = line_meta.get(source_row_number)
            if meta is None:
                continue
            doc_line_key, key_source, payload_hash = meta
            status, fy_label, cancelled_at = doc_state.get(doc_line_key, ("ACTIVE", None, None))
            prev = existing_current.get(doc_line_key)
            if prev is not None and prev == (payload_hash, cleaned_hash, cleaner_version, rules_hash, status):
                skipped += 1
                continue

            rec = json.loads(row_json)
            inv_date = _iso_date_str(rec.get("Invoice Date"))
            if fy_label is None and inv_date:
                try:
                    fy_label = fy_label_for_date(date.fromisoformat(inv_date), fy_start_month)
                except ValueError:
                    fy_label = None

            current_batch.append((
                doc_line_key, key_source, source_origin, fy_label, status,
                _text_or_none(rec.get("Document Type")),
                _text_or_none(rec.get("Party Code")),
                _text_or_none(rec.get("Party Name")),
                _text_or_none(rec.get("Sale Classification")),
                _text_or_none(rec.get("Branch")),
                _text_or_none(rec.get("Invoice No")),
                _text_or_none(rec.get("Sale Type")),
                _text_or_none(rec.get("Sale Nature")),
                _text_or_none(rec.get("Sale Category")),
                inv_date,
                _text_or_none(rec.get("Invoice Month")),
                _text_or_none(rec.get("Code")),
                _text_or_none(rec.get("Family")),
                _text_or_none(rec.get("HSNcode")),
                _text_or_none(rec.get("Serial/Batch No.")),
                _real_or_none(rec.get("Quantity")),
                _text_or_none(rec.get("UOM")),
                _real_or_none(rec.get("Amount")),
                _real_or_none(rec.get("CGSTAmt")),
                _real_or_none(rec.get("CGSTRate")),
                _real_or_none(rec.get("SGSTAmt")),
                _real_or_none(rec.get("SGSTRate")),
                _real_or_none(rec.get("IGSTAmt")),
                _real_or_none(rec.get("IGSTRate")),
                _real_or_none(rec.get("Total GST Rate")),
                _real_or_none(rec.get("Total Amount")),
                _text_or_none(rec.get("Division")),
                _text_or_none(rec.get("AR Credit Memo No & dt")),
                payload_hash, cleaned_hash, cleaner_version, rules_hash,
                run_id, now_iso, cancelled_at if status == "CANCELLED" else None,
            ))

            if val_details_json:
                vrec = json.loads(val_details_json)
                validation_batch.append((
                    doc_line_key,
                    int(vrec.get("Source Excel Row") or (source_row_number + 1)),
                    _text_or_none(vrec.get("Invoice No")) or _text_or_none(rec.get("Invoice No")),
                    _iso_date_str(vrec.get("Invoice Date")) or inv_date,
                    _text_or_none(vrec.get("Party Code")) or _text_or_none(rec.get("Party Code")),
                    _text_or_none(vrec.get("Code")) or _text_or_none(rec.get("Code")),
                    _text_or_none(vrec.get("Serial/Batch No.")) or _text_or_none(rec.get("Serial/Batch No.")),
                    _text_or_none(vrec.get("CGST Validation")) or "Pass",
                    _text_or_none(vrec.get("SGST Validation")) or "Pass",
                    _text_or_none(vrec.get("IGST Validation")) or "Pass",
                    _text_or_none(vrec.get("Validation Status")) or "Review",
                    _text_or_none(vrec.get("Validation Details")),
                    1 if vrec.get("Duplicate Invoice/Item") else 0,
                    _real_or_none(vrec.get("Reconciliation Difference")),
                    _real_or_none(vrec.get("Original CGSTRate")),
                    _real_or_none(vrec.get("Original SGSTRate")),
                    _real_or_none(vrec.get("Original IGSTRate")),
                    cleaner_version, rules_hash, run_id, now_iso,
                ))
            else:
                validation_batch.append((
                    doc_line_key,
                    source_row_number + 1,
                    _text_or_none(rec.get("Invoice No")),
                    inv_date,
                    _text_or_none(rec.get("Party Code")),
                    _text_or_none(rec.get("Code")),
                    _text_or_none(rec.get("Serial/Batch No.")),
                    "Pass", "Pass", "Pass", "Pass", None, 0, 0.0,
                    _real_or_none(rec.get("CGSTRate")),
                    _real_or_none(rec.get("SGSTRate")),
                    _real_or_none(rec.get("IGSTRate")),
                    cleaner_version, rules_hash, run_id, now_iso,
                ))
            upserted += 1

        if current_batch:
            connection.executemany(
                """INSERT OR REPLACE INTO cleaned_sales_current(
                    doc_line_key, key_source, source_origin, fy_label, status,
                    document_type, party_code, party_name, sale_classification, branch,
                    invoice_no, sale_type, sale_nature, sale_category, invoice_date, invoice_month,
                    product_code, product_family, hsn_code, serial_batch_no, quantity, uom,
                    line_amount, cgst_amount, cgst_rate, sgst_amount, sgst_rate,
                    igst_amount, igst_rate, total_gst_rate, total_amount, division, ar_credit_memo,
                    payload_hash, cleaned_hash, cleaner_version, rules_hash, last_run_id,
                    updated_at, cancelled_at
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                current_batch,
            )
            connection.executemany(
                """INSERT OR REPLACE INTO cleaned_sales_validation_current(
                    doc_line_key, source_excel_row, invoice_no, invoice_date, party_code,
                    product_code, serial_batch_no, cgst_validation, sgst_validation, igst_validation,
                    validation_status, validation_details, duplicate_invoice_item,
                    reconciliation_difference, original_cgst_rate, original_sgst_rate, original_igst_rate,
                    cleaner_version, rules_hash, last_run_id, updated_at
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                validation_batch,
            )
            current_batch.clear()
            validation_batch.clear()

    return upserted, skipped


class SalesDatabase:
    """SQLite persistence for SAP extraction runs, content-addressed RAW history, and FY state."""

    def __init__(
        self,
        path: Path | str,
        *,
        backup_before_migration: bool = True,
        backup_dir: Path | str | None = None,
        fy_start_month: int = 4,
    ):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.connection = sqlite3.connect(self.path, timeout=60)
        try:
            self.connection.execute("PRAGMA foreign_keys = ON")
            self.connection.execute("PRAGMA journal_mode = WAL")
            self.connection.execute("PRAGMA synchronous = NORMAL")
            self.connection.execute("PRAGMA busy_timeout = 60000")
            self.migration_info = migrate_database(
                self.connection,
                self.path,
                backup_before_migration=backup_before_migration,
                backup_dir=backup_dir,
                fy_start_month=fy_start_month,
            )
            self.schema_version = get_schema_version(self.connection)
        except Exception:
            self.connection.close()
            raise

    def __enter__(self) -> "SalesDatabase":
        return self

    def __exit__(self, exc_type, exc_value, traceback) -> bool:
        self.close()
        return False

    def begin_run(
        self,
        report_name: str,
        from_date: date,
        to_date: date,
        columns: Sequence[str],
        fy_start_month: int = 4,
    ) -> str:
        run_id = uuid.uuid4().hex
        fy_label = compute_fy_label(from_date, to_date, fy_start_month)
        full_fy = 1 if is_full_fy_range(from_date, to_date, fy_start_month) else 0
        with self.connection:
            self.connection.execute(
                """
                INSERT INTO extraction_runs(
                    run_id, report_name, from_date, to_date, started_at,
                    status, source_columns_json, fy_label, is_full_fy
                ) VALUES(?,?,?,?,?,?,?,?,?)
                """,
                (
                    run_id,
                    report_name,
                    from_date.isoformat(),
                    to_date.isoformat(),
                    datetime.now().astimezone().isoformat(),
                    "RUNNING",
                    json.dumps(list(columns)),
                    fy_label,
                    full_fy,
                ),
            )
        return run_id

    def insert_rows(
        self,
        run_id: str,
        start_row: int,
        columns: Sequence[str],
        rows: Iterable[Sequence[Any]],
        *,
        is_sales: bool = True,
    ) -> int:
        now_iso = datetime.now().astimezone().isoformat()
        payloads = []
        links = []
        for offset, row in enumerate(rows):
            row_dict = dict(zip(columns, [_json_value(v) for v in row]))
            canonical_json, payload_hash = canonical_payload_hash(row_dict)
            if is_sales:
                doc_line_key, key_source = build_doc_line_key(row_dict)
            else:
                doc_line_key, key_source = f"raw:{payload_hash}", "raw_payload"
            payloads.append((payload_hash, canonical_json, run_id, now_iso))
            links.append((run_id, start_row + offset, doc_line_key, key_source, payload_hash))
        if links:
            with self.connection:
                self.connection.executemany(
                    "INSERT OR IGNORE INTO raw_payloads(payload_hash,row_json,first_seen_run_id,created_at) VALUES(?,?,?,?)",
                    payloads,
                )
                self.connection.executemany(
                    "INSERT INTO extraction_run_lines(run_id,source_row_number,doc_line_key,key_source,payload_hash) VALUES(?,?,?,?,?)",
                    links,
                )
                self.connection.execute(
                    "UPDATE extraction_runs SET row_count=row_count+? WHERE run_id=?",
                    (len(links), run_id),
                )
        return len(links)

    def finish_run(self, run_id: str, status: str, error_text: str | None = None):
        with self.connection:
            self.connection.execute(
                "UPDATE extraction_runs SET status=?,completed_at=?,error_text=? WHERE run_id=?",
                (status, datetime.now().astimezone().isoformat(), error_text, run_id),
            )

    def get_run(self, run_id: str):
        return self.connection.execute(
            "SELECT run_id,report_name,from_date,to_date,started_at,completed_at,status,row_count,source_columns_json FROM extraction_runs WHERE run_id=?",
            (run_id,),
        ).fetchone()

    def iter_run_rows(self, run_id: str, batch_size: int = 25000):
        batch_size = _validate_batch_size(batch_size)
        cursor = self.connection.execute(
            """
            SELECT p.row_json
            FROM extraction_run_lines l
            JOIN raw_payloads p ON p.payload_hash = l.payload_hash
            WHERE l.run_id=?
            ORDER BY l.source_row_number
            """,
            (run_id,),
        )
        while True:
            batch = cursor.fetchmany(batch_size)
            if not batch:
                break
            for (payload,) in batch:
                yield json.loads(payload)

    def iter_run_rows_with_numbers(self, run_id: str, batch_size: int = 25000):
        batch_size = _validate_batch_size(batch_size)
        cursor = self.connection.execute(
            """
            SELECT l.source_row_number, p.row_json
            FROM extraction_run_lines l
            JOIN raw_payloads p ON p.payload_hash = l.payload_hash
            WHERE l.run_id=?
            ORDER BY l.source_row_number
            """,
            (run_id,),
        )
        while True:
            batch = cursor.fetchmany(batch_size)
            if not batch:
                break
            for source_row_number, payload in batch:
                yield source_row_number, json.loads(payload)

    def get_export_customer_codes(self):
        rows = self.connection.execute("SELECT party_code FROM export_customers").fetchall()
        return {str(row[0]).strip() for row in rows if row[0]}

    def update_export_customers(self, run_id: str, rows):
        values = _export_customer_upsert_values(run_id, rows)
        if values:
            with self.connection:
                self.connection.executemany(
                    "INSERT INTO export_customers(party_code,party_name,first_seen_date,last_seen_date,source_run_id) VALUES(?,?,?,?,?) "
                    "ON CONFLICT(party_code) DO UPDATE SET party_name=COALESCE(excluded.party_name,export_customers.party_name), "
                    "last_seen_date=excluded.last_seen_date, source_run_id=excluded.source_run_id",
                    values,
                )

    def save_cleaned_batch(self, run_id: str, rows, validation_rows):
        cleaned_payload = []
        for source_row_number, row in rows:
            serialized = json.dumps(row, ensure_ascii=False, separators=(",", ":"), default=_json_value)
            digest = hashlib.sha256(serialized.encode("utf-8")).hexdigest()
            cleaned_payload.append((run_id, source_row_number, serialized, digest))
        validation_payload = [(
            run_id, item["source_row_number"], item.get("severity", "INFO"),
            item.get("field_name"), item["message"],
            json.dumps(item.get("details", {}), ensure_ascii=False, default=_json_value),
        ) for item in validation_rows]
        with self.connection:
            if cleaned_payload:
                self.connection.executemany(
                    "INSERT OR REPLACE INTO cleaned_sales_rows(run_id,source_row_number,row_json,row_hash) VALUES(?,?,?,?)",
                    cleaned_payload,
                )
            if validation_payload:
                self.connection.executemany(
                    "INSERT INTO validation_results(run_id,source_row_number,severity,field_name,message,details_json) VALUES(?,?,?,?,?,?)",
                    validation_payload,
                )

    def clear_cleaned_run(self, run_id: str):
        with self.connection:
            self.connection.execute("DELETE FROM cleaned_sales_rows WHERE run_id=?", (run_id,))
            self.connection.execute("DELETE FROM validation_results WHERE run_id=?", (run_id,))

    def close(self):
        self.connection.close()


def _export_customer_upsert_values(run_id: str, rows):
    now = datetime.now().date().isoformat()
    dedup: dict[str, str | None] = {}
    for row in rows:
        code = str(row.get("Party Code") or "").strip()
        if not code:
            continue
        name = str(row.get("Party Name") or "").strip() or None
        if code not in dedup or name is not None:
            dedup[code] = name
    return [(code, name, now, now, run_id) for code, name in dedup.items()]


def database_path(config: dict, project_root: Path) -> Path:
    configured = config.get("database", {}).get("path", "database/sap_daily_sales.sqlite3")
    path = Path(configured)
    return path if path.is_absolute() else project_root / path


def _resolve_backup_dir(reconciliation_config: dict | None, project_root: Path) -> Path | None:
    if not reconciliation_config or not reconciliation_config.get("backup_directory"):
        return None
    raw = Path(reconciliation_config["backup_directory"])
    return raw if raw.is_absolute() else project_root / raw


def extract_query_to_database(
    config: dict,
    sql: str,
    from_date: date,
    to_date: date,
    project_root: Path,
    batch_size: int = 25000,
    progress_callback=None,
    reconcile: bool = True,
    reconciliation_config: dict | None = None,
    report_name: str | None = None,
    is_sales: bool = True,
):
    batch_size = _validate_batch_size(batch_size)
    try:
        from hana_connector import HanaConnector
    except ImportError:
        from .hana_connector import HanaConnector

    recon_cfg = reconciliation_config if reconciliation_config is not None else config.get("reconciliation", {})
    fy_start_month = int(recon_cfg.get("fy_start_month", 4))
    max_cancel_pct = float(recon_cfg.get("max_unverified_cancellation_pct", 10.0))
    backup_before_migration = bool(recon_cfg.get("backup_before_migration", True))
    backup_dir = _resolve_backup_dir(recon_cfg, project_root)
    resolved_report_name = report_name or config.get("report", {}).get("name", "Daily Sales Report")

    # Validate HANA config and credentials before creating the SQLite file.
    connector = HanaConnector(config, project_root=project_root)
    db_path = database_path(config, project_root)
    run_id = None
    total = 0
    with SalesDatabase(
        db_path,
        backup_before_migration=backup_before_migration,
        backup_dir=backup_dir,
        fy_start_month=fy_start_month,
    ) as store:
        try:
            connector.connect()
            stream = connector.stream_query(sql, batch_size=batch_size)
            columns = None
            for batch_columns, rows in stream:
                if batch_columns is not None:
                    columns = batch_columns
                    run_id = store.begin_run(
                        resolved_report_name,
                        from_date, to_date, columns, fy_start_month=fy_start_month,
                    )
                    continue
                if rows:
                    count = store.insert_rows(
                        run_id, total + 1, columns, rows, is_sales=is_sales
                    )
                    total += count
                    if progress_callback:
                        progress_callback(total)
            if run_id is None:
                raise RuntimeError("SAP HANA returned no result-set metadata.")
            store.finish_run(run_id, "COMPLETED")
            recon_summary = None
            if reconcile:
                checker = (
                    connector.fetch_cancelled_doc_entries
                    if is_full_fy_range(from_date, to_date, fy_start_month)
                    else None
                )
                recon_summary = reconcile_run(
                    store.connection,
                    run_id,
                    fy_start_month=fy_start_month,
                    max_unverified_cancellation_pct=max_cancel_pct,
                    cancelled_checker=checker,
                )
            return {
                "run_id": run_id,
                "report_name": resolved_report_name,
                "row_count": total,
                "database_path": db_path,
                "columns": columns,
                "reconciliation": recon_summary,
            }
        except Exception as exc:
            if run_id:
                try:
                    current = store.get_run(run_id)
                    if current and current[6] == "RUNNING":
                        store.finish_run(run_id, "FAILED", str(exc))
                except Exception:
                    logger.exception("Failed to mark extraction run %s as FAILED.", run_id)
            raise
        finally:
            connector.close()


def _prescan_export_customer_codes(db: SalesDatabase, run_id: str, source_columns_json: str | None,
                                   batch_size: int, clean_header, is_export_invoice_no,
                                   export_prefixes=None) -> set[str]:
    inv_key = None
    party_key = None
    if source_columns_json:
        for col in json.loads(source_columns_json):
            norm = clean_header(col)
            if norm == "invoiceno":
                inv_key = col
            elif norm == "partycode":
                party_key = col
    found: set[str] = set()
    for row in db.iter_run_rows(run_id, batch_size):
        row_inv = row.get(inv_key) if inv_key and inv_key in row else None
        row_party = row.get(party_key) if party_key and party_key in row else None
        if inv_key is None or party_key is None or (row_inv is None and inv_key not in row):
            for col, val in row.items():
                norm = clean_header(col)
                if norm == "invoiceno":
                    row_inv = val
                elif norm == "partycode":
                    row_party = val
        if is_export_invoice_no(row_inv, prefixes=export_prefixes) and row_party is not None:
            code = str(row_party).strip()
            if code:
                found.add(code)
    return found


def _reset_staging_tables(connection: sqlite3.Connection) -> None:
    connection.execute("DROP TABLE IF EXISTS temp._stage_dups")
    connection.execute("DROP TABLE IF EXISTS temp._stage_cleaned")
    connection.execute("DROP TABLE IF EXISTS temp._stage_validation")
    connection.execute("""
        CREATE TEMP TABLE _stage_cleaned (
            source_row_number INTEGER PRIMARY KEY,
            row_json TEXT NOT NULL,
            row_hash TEXT NOT NULL,
            invoice_no TEXT,
            item_code TEXT,
            serial_batch TEXT
        )
    """)
    connection.execute("""
        CREATE TEMP TABLE _stage_validation (
            source_row_number INTEGER PRIMARY KEY,
            severity TEXT NOT NULL,
            field_name TEXT,
            message TEXT NOT NULL,
            details_json TEXT
        )
    """)


def _clean_batch_records(batch_rows, export_codes, clean_dataframe, cleaner_rules=None):
    import pandas as pd

    raw_df = pd.DataFrame([row for _, row in batch_rows])
    result = clean_dataframe(raw_df, known_export_customer_codes=export_codes, rules=cleaner_rules)
    cleaned_df = result["cleaned_dataframe"]
    validation_df = result["validation_dataframe"]

    cleaned_records = cleaned_df.where(pd.notna(cleaned_df), None).to_dict(orient="records")
    cleaned_payload = []
    batch_export_customers: dict[str, str | None] = {}
    for (source_row_number, _), record in zip(batch_rows, cleaned_records):
        serialized = json.dumps(record, ensure_ascii=False, separators=(",", ":"), default=_json_value)
        digest = hashlib.sha256(serialized.encode("utf-8")).hexdigest()
        cleaned_payload.append((
            source_row_number,
            serialized,
            digest,
            record.get("Invoice No"),
            record.get("Code"),
            record.get("Serial/Batch No."),
        ))
        if record.get("Sale Type") == "Export":
            code = str(record.get("Party Code") or "").strip()
            if code:
                name = str(record.get("Party Name") or "").strip() or None
                if code not in batch_export_customers or name is not None:
                    batch_export_customers[code] = name

    validation_records = validation_df.where(pd.notna(validation_df), None).to_dict(orient="records")
    validation_payload = []
    for (source_row_number, _), record in zip(batch_rows, validation_records):
        status = str(record.get("Validation Status") or "Pass")
        details_text = str(record.get("Validation Details") or "").strip()
        if status.casefold() != "pass" or details_text:
            record["Source Excel Row"] = source_row_number + 1
            severity = "WARNING" if status.casefold() == "review" else "INFO"
            validation_payload.append((
                source_row_number,
                severity,
                None,
                details_text or status,
                json.dumps(record, ensure_ascii=False, default=_json_value),
            ))
    return cleaned_payload, validation_payload, batch_export_customers


def _flag_cross_batch_duplicates(connection: sqlite3.Connection) -> None:
    connection.execute("CREATE INDEX temp.idx_stage_cleaned_dup ON _stage_cleaned(invoice_no, item_code, serial_batch)")
    connection.execute("""
        CREATE TEMP TABLE _stage_dups AS
        SELECT invoice_no, item_code, serial_batch
        FROM temp._stage_cleaned
        GROUP BY invoice_no, item_code, serial_batch
        HAVING COUNT(*) > 1
    """)
    rows = connection.execute("""
        SELECT c.source_row_number, c.row_json, v.details_json
        FROM temp._stage_cleaned c
        JOIN temp._stage_dups d
          ON c.invoice_no IS d.invoice_no
         AND c.item_code IS d.item_code
         AND c.serial_batch IS d.serial_batch
        LEFT JOIN temp._stage_validation v ON v.source_row_number = c.source_row_number
    """).fetchall()
    updates = []
    for source_row_number, row_json, details_json in rows:
        if details_json:
            details = json.loads(details_json)
            if details.get("Duplicate Invoice/Item"):
                continue
            existing = str(details.get("Validation Details") or "").strip("; ")
            new_details = f"{existing}; {_DUPLICATE_DETAIL_MSG}".strip("; ")
            details["Duplicate Invoice/Item"] = True
            details["Validation Status"] = "Review"
            details["Validation Details"] = new_details
        else:
            cleaned = json.loads(row_json)
            new_details = _DUPLICATE_DETAIL_MSG
            details = {
                "Source Excel Row": source_row_number + 1,
                "Invoice No": cleaned.get("Invoice No"),
                "Invoice Date": cleaned.get("Invoice Date"),
                "Party Code": cleaned.get("Party Code"),
                "Code": cleaned.get("Code"),
                "Serial/Batch No.": cleaned.get("Serial/Batch No."),
                "Validation Status": "Review",
                "Validation Details": new_details,
                "Duplicate Invoice/Item": True,
            }
        updates.append((
            source_row_number,
            "WARNING",
            None,
            new_details,
            json.dumps(details, ensure_ascii=False, default=_json_value),
        ))
    if updates:
        connection.executemany(
            "INSERT OR REPLACE INTO temp._stage_validation(source_row_number,severity,field_name,message,details_json) VALUES(?,?,?,?,?)",
            updates,
        )


def clean_database_runs(db_path: Path | str, run_ids: Sequence[str], batch_size: int = 25000,
                        progress_callback=None, cleaner_rules=None, fy_start_month: int = 4):
    """Clean selected RAW runs atomically using SAP Sales Cleaner v7 rules without Excel round-trips."""
    batch_size = _validate_batch_size(batch_size)
    if not run_ids:
        raise ValueError("Select at least one completed extraction run to clean.")
    clean_dataframe, clean_header, is_export_invoice_no = _import_cleaner_helpers()
    cleaner_version, cleaner_rules_hash = _import_cleaner_metadata()
    rules_hash = cleaner_rules_hash(cleaner_rules)
    export_prefixes = cleaner_rules.get("export_invoice_prefixes") if isinstance(cleaner_rules, dict) else None
    totals = {
        "runs": 0,
        "source_rows": 0,
        "cleaned_rows": 0,
        "review_rows": 0,
        "current_upserted": 0,
        "current_skipped": 0,
    }
    with SalesDatabase(db_path) as db:
        try:
            for run_id in run_ids:
                run = db.get_run(run_id)
                if not run or run[6] != "COMPLETED":
                    raise ValueError(f"Run {run_id} is not a completed extraction.")
                existing_export_codes = db.get_export_customer_codes()
                run_export_codes = _prescan_export_customer_codes(
                    db, run_id, run[8], batch_size, clean_header, is_export_invoice_no,
                    export_prefixes=export_prefixes,
                )
                export_codes = existing_export_codes | run_export_codes
                run_export_customers: dict[str, str | None] = {}
                _reset_staging_tables(db.connection)
                batch_rows = []
                run_source_rows = 0
                run_cleaned_rows = 0

                def _process_batch(rows):
                    nonlocal run_source_rows, run_cleaned_rows
                    cleaned_payload, validation_payload, batch_exports = _clean_batch_records(
                        rows, export_codes, clean_dataframe, cleaner_rules=cleaner_rules
                    )
                    if cleaned_payload:
                        db.connection.executemany(
                            "INSERT INTO temp._stage_cleaned(source_row_number,row_json,row_hash,invoice_no,item_code,serial_batch) VALUES(?,?,?,?,?,?)",
                            cleaned_payload,
                        )
                    if validation_payload:
                        db.connection.executemany(
                            "INSERT INTO temp._stage_validation(source_row_number,severity,field_name,message,details_json) VALUES(?,?,?,?,?)",
                            validation_payload,
                        )
                    for code, name in batch_exports.items():
                        if code not in run_export_customers or name is not None:
                            run_export_customers[code] = name
                    run_source_rows += len(rows)
                    run_cleaned_rows += len(cleaned_payload)
                    if progress_callback:
                        preview = totals.copy()
                        preview["source_rows"] += run_source_rows
                        preview["cleaned_rows"] += run_cleaned_rows
                        progress_callback(run_id, preview)

                for source_row_number, raw_row in db.iter_run_rows_with_numbers(run_id, batch_size):
                    batch_rows.append((source_row_number, raw_row))
                    if len(batch_rows) == batch_size:
                        _process_batch(batch_rows)
                        batch_rows = []
                if batch_rows:
                    _process_batch(batch_rows)

                _flag_cross_batch_duplicates(db.connection)
                run_review_rows = db.connection.execute(
                    "SELECT COUNT(*) FROM temp._stage_validation WHERE severity='WARNING'"
                ).fetchone()[0]
                upsert_values = _export_customer_upsert_values(
                    run_id,
                    [{"Party Code": code, "Party Name": name} for code, name in run_export_customers.items()],
                )

                # Atomically swap this run's derived tables only after every batch succeeded.
                with db.connection:
                    db.connection.execute("DELETE FROM cleaned_sales_rows WHERE run_id=?", (run_id,))
                    db.connection.execute("DELETE FROM validation_results WHERE run_id=?", (run_id,))
                    db.connection.execute(
                        "INSERT INTO cleaned_sales_rows(run_id,source_row_number,row_json,row_hash) "
                        "SELECT ?,source_row_number,row_json,row_hash FROM temp._stage_cleaned ORDER BY source_row_number",
                        (run_id,),
                    )
                    db.connection.execute(
                        "INSERT INTO validation_results(run_id,source_row_number,severity,field_name,message,details_json) "
                        "SELECT ?,source_row_number,severity,field_name,message,details_json FROM temp._stage_validation ORDER BY source_row_number",
                        (run_id,),
                    )
                    if upsert_values:
                        db.connection.executemany(
                            "INSERT INTO export_customers(party_code,party_name,first_seen_date,last_seen_date,source_run_id) VALUES(?,?,?,?,?) "
                            "ON CONFLICT(party_code) DO UPDATE SET party_name=COALESCE(excluded.party_name,export_customers.party_name), "
                            "last_seen_date=excluded.last_seen_date, source_run_id=excluded.source_run_id",
                            upsert_values,
                        )
                    cur_upserted, cur_skipped = _sync_staged_run_to_current(
                        db.connection,
                        run_id,
                        cleaner_version,
                        rules_hash,
                        fy_start_month=fy_start_month,
                    )

                totals["runs"] += 1
                totals["source_rows"] += run_source_rows
                totals["cleaned_rows"] += run_cleaned_rows
                totals["review_rows"] += run_review_rows
                totals["current_upserted"] += cur_upserted
                totals["current_skipped"] += cur_skipped
                if progress_callback:
                    progress_callback(run_id, totals.copy())
            return totals
        finally:
            for table in ("_stage_dups", "_stage_cleaned", "_stage_validation"):
                db.connection.execute(f"DROP TABLE IF EXISTS temp.{table}")


def list_completed_runs(
    db_path: Path | str,
    from_date: date,
    to_date: date,
    report_name: str | None = None,
):
    """Return completed extraction runs whose requested date range overlaps selection."""
    path = Path(db_path)
    if not path.is_file():
        return []
    with SalesDatabase(path) as db:
        if report_name is not None:
            return db.connection.execute(
                "SELECT run_id, from_date, to_date, row_count FROM extraction_runs "
                "WHERE status='COMPLETED' AND report_name=? AND from_date <= ? AND to_date >= ? "
                "ORDER BY started_at, run_id",
                (report_name, to_date.isoformat(), from_date.isoformat()),
            ).fetchall()
        return db.connection.execute(
            "SELECT run_id, from_date, to_date, row_count FROM extraction_runs "
            "WHERE status='COMPLETED' AND from_date <= ? AND to_date >= ? "
            "ORDER BY started_at, run_id",
            (to_date.isoformat(), from_date.isoformat()),
        ).fetchall()


def list_report_names(db_path: Path | str) -> list[str]:
    """Return distinct report names with completed runs without creating a missing database."""
    path = Path(db_path)
    if not path.is_file():
        return []
    conn = sqlite3.connect(str(path), timeout=5)
    try:
        rows = conn.execute(
            "SELECT DISTINCT report_name FROM extraction_runs "
            "WHERE status='COMPLETED' ORDER BY report_name"
        ).fetchall()
        return [row[0] for row in rows if row[0]]
    except sqlite3.OperationalError:
        return []
    finally:
        conn.close()


def get_latest_completed_run(
    db_path: Path | str,
    report_name: str | None = None,
) -> dict[str, Any] | None:
    """Return metadata for the newest completed run without creating a missing database."""
    path = Path(db_path)
    if not path.is_file():
        return None
    conn = sqlite3.connect(str(path), timeout=5)
    try:
        if report_name is not None:
            row = conn.execute(
                "SELECT run_id, report_name, from_date, to_date, row_count, completed_at "
                "FROM extraction_runs WHERE status='COMPLETED' AND report_name=? "
                "ORDER BY completed_at DESC, started_at DESC, rowid DESC LIMIT 1",
                (report_name,),
            ).fetchone()
        else:
            row = conn.execute(
                "SELECT run_id, report_name, from_date, to_date, row_count, completed_at "
                "FROM extraction_runs WHERE status='COMPLETED' "
                "ORDER BY completed_at DESC, started_at DESC, rowid DESC LIMIT 1"
            ).fetchone()
        if not row:
            return None
        return {
            "run_id": row[0],
            "report_name": row[1],
            "from_date": row[2],
            "to_date": row[3],
            "row_count": row[4],
            "completed_at": row[5],
        }
    except sqlite3.OperationalError:
        return None
    finally:
        conn.close()


def list_fy_labels(db_path: Path | str) -> list[str]:
    """Return available financial-year labels in the consolidated dataset, newest first."""
    path = Path(db_path)
    if not path.is_file():
        return []
    with SalesDatabase(path) as db:
        rows = db.connection.execute(
            "SELECT DISTINCT fy_label FROM sales_documents_current WHERE fy_label IS NOT NULL ORDER BY fy_label DESC"
        ).fetchall()
        return [row[0] for row in rows]


def _parse_iso_date_value(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        try:
            return datetime.fromisoformat(value.replace("Z", "+00:00")).date()
        except ValueError:
            try:
                return date.fromisoformat(value[:10])
            except ValueError:
                return None
    return None


def _write_rows_to_excel(
    columns: Sequence[str],
    row_dicts: Iterable[dict[str, Any]],
    output_file: Path | str,
    sheet_name: str,
) -> tuple[Path, int]:
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell

    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet(sheet_name)
    sheet.append(list(columns))
    date_columns = {c for c in columns if "date" in c.lower()}
    total = 0
    for row in row_dicts:
        cells = []
        for column in columns:
            value = row.get(column)
            if column in date_columns and isinstance(value, str):
                parsed = _parse_iso_date_value(value)
                if parsed is not None:
                    value = parsed
            cell = WriteOnlyCell(sheet, value=value)
            if isinstance(value, str) and value.startswith("="):
                cell.data_type = "s"
            elif column in date_columns and isinstance(value, date):
                cell.number_format = "DD-MM-YYYY"
            cells.append(cell)
        sheet.append(cells)
        total += 1
    workbook.save(output_path)
    return output_path, total


def _write_rows_to_csv(
    columns: Sequence[str],
    row_dicts: Iterable[dict[str, Any]],
    output_file: Path | str,
) -> tuple[Path, int]:
    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    date_columns = {c for c in columns if "date" in c.lower()}
    fd, tmp_name = tempfile.mkstemp(
        dir=str(output_path.parent),
        prefix=f".{output_path.name}.",
        suffix=".tmp",
    )
    total = 0
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(list(columns))
            for row in row_dicts:
                out_row = []
                for column in columns:
                    value = row.get(column)
                    if column in date_columns and value is not None:
                        parsed = _parse_iso_date_value(value)
                        if parsed is not None:
                            value = parsed.isoformat()
                    out_row.append("" if value is None else value)
                writer.writerow(out_row)
                total += 1
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_name, output_path)
        return output_path, total
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def _prepare_runs_export(
    db: SalesDatabase,
    run_ids: Sequence[str],
    data_type: str,
    batch_size: int,
    *,
    enforce_excel_limit: bool,
) -> tuple[list[str], Iterable[dict[str, Any]]]:
    placeholders = ",".join("?" for _ in run_ids)
    run_meta = db.connection.execute(
        f"SELECT run_id, status, source_columns_json FROM extraction_runs "
        f"WHERE run_id IN ({placeholders}) ORDER BY started_at, run_id",
        tuple(run_ids),
    ).fetchall()
    found_ids = {row[0] for row in run_meta}
    missing_or_incomplete = [
        rid for rid in run_ids
        if rid not in found_ids or next(r[1] for r in run_meta if r[0] == rid) != "COMPLETED"
    ]
    if missing_or_incomplete:
        raise ValueError(
            "One or more selected runs are missing or not completed: "
            + ", ".join(missing_or_incomplete)
        )

    if data_type == "CLEANED":
        row_total = db.connection.execute(
            f"SELECT COUNT(*) FROM cleaned_sales_rows WHERE run_id IN ({placeholders})",
            tuple(run_ids),
        ).fetchone()[0]
        if row_total == 0:
            raise ValueError("No cleaned records exist for the selected runs. Run the cleaner first.")
    else:
        row_total = db.connection.execute(
            f"SELECT COUNT(*) FROM extraction_run_lines WHERE run_id IN ({placeholders})",
            tuple(run_ids),
        ).fetchone()[0]

    if enforce_excel_limit and row_total > MAX_EXCEL_DATA_ROWS:
        raise ValueError(
            f"Export has {row_total:,} data rows, exceeding Excel's "
            f"{MAX_EXCEL_DATA_ROWS:,}-row worksheet limit. Select a narrower date range."
        )

    if data_type == "CLEANED":
        first_cleaned = db.connection.execute(
            f"SELECT row_json FROM cleaned_sales_rows WHERE run_id IN ({placeholders}) "
            "ORDER BY run_id, source_row_number LIMIT 1",
            tuple(run_ids),
        ).fetchone()
        columns = list(json.loads(first_cleaned[0]).keys())
    else:
        columns = []
        seen_cols: set[str] = set()
        for _, _, col_json in run_meta:
            for col in json.loads(col_json):
                if col not in seen_cols:
                    seen_cols.add(col)
                    columns.append(col)

    def _iter_rows():
        for run_id in run_ids:
            if data_type == "CLEANED":
                cursor = db.connection.execute(
                    "SELECT row_json FROM cleaned_sales_rows WHERE run_id=? ORDER BY source_row_number",
                    (run_id,),
                )
            else:
                cursor = db.connection.execute(
                    """
                    SELECT p.row_json
                    FROM extraction_run_lines l
                    JOIN raw_payloads p ON p.payload_hash = l.payload_hash
                    WHERE l.run_id=?
                    ORDER BY l.source_row_number
                    """,
                    (run_id,),
                )
            while True:
                batch = cursor.fetchmany(batch_size)
                if not batch:
                    break
                for (payload,) in batch:
                    yield json.loads(payload)

    return columns, _iter_rows()


def export_runs_to_excel(db_path: Path | str, run_ids: Sequence[str],
                         output_file: Path | str, data_type: str = "RAW",
                         batch_size: int = 25000):
    """Stream selected RAW or CLEANED rows from SQLite to an Excel workbook."""
    batch_size = _validate_batch_size(batch_size)
    if data_type not in {"RAW", "CLEANED"}:
        raise ValueError("data_type must be RAW or CLEANED")
    if not run_ids:
        raise ValueError("No completed extraction runs found for the selected dates.")

    with SalesDatabase(db_path) as db:
        columns, row_iter = _prepare_runs_export(
            db, run_ids, data_type, batch_size, enforce_excel_limit=True
        )
        return _write_rows_to_excel(columns, row_iter, output_file, data_type.title() + " Sales")


def export_runs_to_csv(db_path: Path | str, run_ids: Sequence[str],
                       output_file: Path | str, data_type: str = "RAW",
                       batch_size: int = 25000):
    """Stream selected RAW or CLEANED rows from SQLite to a UTF-8 CSV file."""
    batch_size = _validate_batch_size(batch_size)
    if data_type not in {"RAW", "CLEANED"}:
        raise ValueError("data_type must be RAW or CLEANED")
    if not run_ids:
        raise ValueError("No completed extraction runs found for the selected dates.")

    with SalesDatabase(db_path) as db:
        columns, row_iter = _prepare_runs_export(
            db, run_ids, data_type, batch_size, enforce_excel_limit=False
        )
        return _write_rows_to_csv(columns, row_iter, output_file)


def export_consolidated_fy_to_excel(
    db_path: Path | str,
    fy_label: str,
    output_file: Path | str,
    batch_size: int = 25000,
):
    """Export all ACTIVE consolidated records for one financial year from sales_documents_current."""
    batch_size = _validate_batch_size(batch_size)
    if not fy_label or not fy_label.strip():
        raise ValueError("Select a financial year label to export.")
    with SalesDatabase(db_path) as db:
        row_total = db.connection.execute(
            "SELECT COUNT(*) FROM sales_documents_current WHERE fy_label=? AND status='ACTIVE'",
            (fy_label,),
        ).fetchone()[0]
        if row_total == 0:
            raise ValueError(f"No active consolidated records found for {fy_label}.")
        if row_total > MAX_EXCEL_DATA_ROWS:
            raise ValueError(
                f"Consolidated export for {fy_label} has {row_total:,} data rows, exceeding Excel's "
                f"{MAX_EXCEL_DATA_ROWS:,}-row worksheet limit."
            )

        run_col_rows = db.connection.execute(
            """
            SELECT DISTINCT r.source_columns_json
            FROM sales_documents_current c
            JOIN extraction_runs r ON r.run_id = c.last_run_id
            WHERE c.fy_label=? AND c.status='ACTIVE' AND r.source_columns_json IS NOT NULL
            ORDER BY r.started_at
            """,
            (fy_label,),
        ).fetchall()
        columns: list[str] = []
        seen_cols: set[str] = set()
        for (col_json,) in run_col_rows:
            for col in json.loads(col_json):
                if col not in seen_cols:
                    seen_cols.add(col)
                    columns.append(col)
        if not columns:
            sample = db.connection.execute(
                """
                SELECT p.row_json
                FROM sales_documents_current c
                JOIN raw_payloads p ON p.payload_hash = c.payload_hash
                WHERE c.fy_label=? AND c.status='ACTIVE'
                LIMIT 1
                """,
                (fy_label,),
            ).fetchone()
            columns = list(json.loads(sample[0]).keys())

        def _iter_rows():
            cursor = db.connection.execute(
                """
                SELECT p.row_json
                FROM sales_documents_current c
                JOIN raw_payloads p ON p.payload_hash = c.payload_hash
                WHERE c.fy_label=? AND c.status='ACTIVE'
                ORDER BY c.invoice_date, c.invoice_no, c.doc_line_key
                """,
                (fy_label,),
            )
            while True:
                batch = cursor.fetchmany(batch_size)
                if not batch:
                    break
                for (payload,) in batch:
                    yield json.loads(payload)

        return _write_rows_to_excel(columns, _iter_rows(), output_file, f"{fy_label} Sales")


def export_run_to_excel(db_path: Path | str, run_id: str, output_file: Path | str,
                        batch_size: int = 25000):
    """Backward-compatible wrapper for exporting one raw run."""
    return export_runs_to_excel(db_path, [run_id], output_file, "RAW", batch_size)
