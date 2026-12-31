from __future__ import annotations

import hashlib
import json
import logging
import sqlite3
import uuid
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable, Sequence

SCHEMA_VERSION = 1
MAX_EXCEL_DATA_ROWS = 1_048_575
_DUPLICATE_DETAIL_MSG = "Duplicate invoice/code/batch combination retained"

logger = logging.getLogger(__name__)


def _json_value(value: Any):
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, bytes):
        return value.hex()
    return str(value)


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


class SalesDatabase:
    """SQLite persistence for SAP extraction runs and derived cleaner outputs."""

    def __init__(self, path: Path | str):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.connection = sqlite3.connect(self.path, timeout=60)
        self.connection.execute("PRAGMA foreign_keys = ON")
        self.connection.execute("PRAGMA journal_mode = WAL")
        self.connection.execute("PRAGMA synchronous = NORMAL")
        self.connection.execute("PRAGMA busy_timeout = 60000")
        self._initialize()

    def __enter__(self) -> "SalesDatabase":
        return self

    def __exit__(self, exc_type, exc_value, traceback) -> bool:
        self.close()
        return False

    def _initialize(self):
        self.connection.executescript("""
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
        """)
        current = self.connection.execute(
            "SELECT value FROM schema_metadata WHERE key='schema_version'"
        ).fetchone()
        if not current or current[0] != str(SCHEMA_VERSION):
            with self.connection:
                self.connection.execute(
                    "INSERT OR REPLACE INTO schema_metadata(key,value) VALUES('schema_version',?)",
                    (str(SCHEMA_VERSION),),
                )

    def begin_run(self, report_name: str, from_date: date, to_date: date, columns: Sequence[str]) -> str:
        run_id = uuid.uuid4().hex
        with self.connection:
            self.connection.execute(
                "INSERT INTO extraction_runs(run_id,report_name,from_date,to_date,started_at,status,source_columns_json) VALUES(?,?,?,?,?,?,?)",
                (
                    run_id,
                    report_name,
                    from_date.isoformat(),
                    to_date.isoformat(),
                    datetime.now().astimezone().isoformat(),
                    "RUNNING",
                    json.dumps(list(columns)),
                ),
            )
        return run_id

    def insert_rows(self, run_id: str, start_row: int, columns: Sequence[str], rows: Iterable[Sequence[Any]]) -> int:
        payload = []
        for offset, row in enumerate(rows):
            values = [_json_value(v) for v in row]
            serialized = json.dumps(dict(zip(columns, values)), ensure_ascii=False, separators=(",", ":"))
            digest = hashlib.sha256(serialized.encode("utf-8")).hexdigest()
            payload.append((run_id, start_row + offset, serialized, digest))
        if payload:
            with self.connection:
                self.connection.executemany(
                    "INSERT INTO raw_sales_rows(run_id,source_row_number,row_json,row_hash) VALUES(?,?,?,?)",
                    payload,
                )
                self.connection.execute(
                    "UPDATE extraction_runs SET row_count=row_count+? WHERE run_id=?",
                    (len(payload), run_id),
                )
        return len(payload)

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
            "SELECT row_json FROM raw_sales_rows WHERE run_id=? ORDER BY source_row_number",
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
            "SELECT source_row_number, row_json FROM raw_sales_rows WHERE run_id=? ORDER BY source_row_number",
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


def extract_query_to_database(config: dict, sql: str, from_date: date, to_date: date,
                              project_root: Path, batch_size: int = 25000,
                              progress_callback=None):
    batch_size = _validate_batch_size(batch_size)
    try:
        from hana_connector import HanaConnector
    except ImportError:
        from .hana_connector import HanaConnector
    # Validate HANA config and credentials before creating the SQLite file.
    connector = HanaConnector(config, project_root=project_root)
    db_path = database_path(config, project_root)
    run_id = None
    total = 0
    with SalesDatabase(db_path) as store:
        try:
            connector.connect()
            stream = connector.stream_query(sql, batch_size=batch_size)
            columns = None
            for batch_columns, rows in stream:
                if batch_columns is not None:
                    columns = batch_columns
                    run_id = store.begin_run(
                        config.get("report", {}).get("name", "Daily Sales Report"),
                        from_date, to_date, columns,
                    )
                    continue
                if rows:
                    count = store.insert_rows(run_id, total + 1, columns, rows)
                    total += count
                    if progress_callback:
                        progress_callback(total)
            if run_id is None:
                raise RuntimeError("SAP HANA returned no result-set metadata.")
            store.finish_run(run_id, "COMPLETED")
            return {"run_id": run_id, "row_count": total, "database_path": db_path, "columns": columns}
        except Exception as exc:
            if run_id:
                try:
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
                        progress_callback=None, cleaner_rules=None):
    """Clean selected RAW runs atomically using SAP Sales Cleaner v7 rules without Excel round-trips."""
    batch_size = _validate_batch_size(batch_size)
    if not run_ids:
        raise ValueError("Select at least one completed extraction run to clean.")
    clean_dataframe, clean_header, is_export_invoice_no = _import_cleaner_helpers()
    export_prefixes = cleaner_rules.get("export_invoice_prefixes") if isinstance(cleaner_rules, dict) else None
    totals = {"runs": 0, "source_rows": 0, "cleaned_rows": 0, "review_rows": 0}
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

                totals["runs"] += 1
                totals["source_rows"] += run_source_rows
                totals["cleaned_rows"] += run_cleaned_rows
                totals["review_rows"] += run_review_rows
                if progress_callback:
                    progress_callback(run_id, totals.copy())
            return totals
        finally:
            for table in ("_stage_dups", "_stage_cleaned", "_stage_validation"):
                db.connection.execute(f"DROP TABLE IF EXISTS temp.{table}")


def list_completed_runs(db_path: Path | str, from_date: date, to_date: date):
    """Return completed extraction runs whose requested date range overlaps selection."""
    with SalesDatabase(db_path) as db:
        return db.connection.execute(
            "SELECT run_id, from_date, to_date, row_count FROM extraction_runs "
            "WHERE status='COMPLETED' AND from_date <= ? AND to_date >= ? "
            "ORDER BY started_at, run_id",
            (to_date.isoformat(), from_date.isoformat()),
        ).fetchall()


def export_runs_to_excel(db_path: Path | str, run_ids: Sequence[str],
                         output_file: Path | str, data_type: str = "RAW",
                         batch_size: int = 25000):
    """Stream selected RAW or CLEANED rows from SQLite to an Excel workbook.

    Date-like values are written as date-only values and formatted DD-MM-YYYY.
    Strings beginning with '=' are written explicitly as text to prevent formula injection.
    """
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell

    batch_size = _validate_batch_size(batch_size)
    if data_type not in {"RAW", "CLEANED"}:
        raise ValueError("data_type must be RAW or CLEANED")
    if not run_ids:
        raise ValueError("No completed extraction runs found for the selected dates.")

    table = "raw_sales_rows" if data_type == "RAW" else "cleaned_sales_rows"
    placeholders = ",".join("?" for _ in run_ids)
    with SalesDatabase(db_path) as db:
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

        row_total = db.connection.execute(
            f"SELECT COUNT(*) FROM {table} WHERE run_id IN ({placeholders})",
            tuple(run_ids),
        ).fetchone()[0]
        if data_type == "CLEANED" and row_total == 0:
            raise ValueError("No cleaned records exist for the selected runs. Run the cleaner first.")
        if row_total > MAX_EXCEL_DATA_ROWS:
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

        output_file = Path(output_file)
        output_file.parent.mkdir(parents=True, exist_ok=True)
        workbook = Workbook(write_only=True)
        sheet = workbook.create_sheet(data_type.title() + " Sales")
        sheet.append(columns)
        date_columns = {c for c in columns if "date" in c.lower()}
        total = 0
        for run_id in run_ids:
            cursor = db.connection.execute(
                f"SELECT row_json FROM {table} WHERE run_id=? ORDER BY source_row_number", (run_id,)
            )
            while True:
                batch = cursor.fetchmany(batch_size)
                if not batch:
                    break
                for (payload,) in batch:
                    row = json.loads(payload)
                    cells = []
                    for column in columns:
                        value = row.get(column)
                        if column in date_columns and isinstance(value, str):
                            try:
                                value = datetime.fromisoformat(value.replace("Z", "+00:00")).date()
                            except ValueError:
                                try:
                                    value = date.fromisoformat(value[:10])
                                except ValueError:
                                    pass
                        cell = WriteOnlyCell(sheet, value=value)
                        if isinstance(value, str) and value.startswith("="):
                            cell.data_type = "s"
                        elif column in date_columns and isinstance(value, date):
                            cell.number_format = "DD-MM-YYYY"
                        cells.append(cell)
                    sheet.append(cells)
                total += len(batch)
        workbook.save(output_file)
        return output_file, total


def export_run_to_excel(db_path: Path | str, run_id: str, output_file: Path | str,
                        batch_size: int = 25000):
    """Backward-compatible wrapper for exporting one raw run."""
    return export_runs_to_excel(db_path, [run_id], output_file, "RAW", batch_size)
