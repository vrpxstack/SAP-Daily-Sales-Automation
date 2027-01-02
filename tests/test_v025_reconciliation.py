import json
import sqlite3
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from config import get_reconciliation_config
from migrations import _V1_SCHEMA_SQL, backup_sqlite_database, get_schema_version
from reconciliation import build_doc_line_key, compute_fy_label, is_full_fy_range, reconcile_run
from sqlite_store import SalesDatabase, export_consolidated_fy_to_excel, list_fy_labels


def _sap_row(doc_entry: int, line_num: int, inv_no: str, inv_date: str, amount: float, obj_type: int = 13):
    return {
        "Document Type": "A/R Invoice" if obj_type == 13 else "A/R Credit Memo",
        "Branch": "Branch A",
        "Invoice No": inv_no,
        "Invoice Date": inv_date,
        "Party Code": "C001",
        "Party Name": "Customer One",
        "Line Num": line_num + 1,
        "Code": f"ITEM-{line_num}",
        "Serial/Batch No.": f"B-{line_num}",
        "Quantity": 1,
        "Amount": amount,
        "CGSTAmt": 0,
        "SGSTAmt": 0,
        "IGSTAmt": amount * 0.18,
        "Total Amount": amount * 1.18,
        "SAP ObjType": obj_type,
        "SAP DocEntry": doc_entry,
        "SAP LineNum": line_num,
    }


def _create_v1_db(db_path: Path):
    conn = sqlite3.connect(str(db_path))
    conn.executescript(_V1_SCHEMA_SQL)
    conn.execute("INSERT INTO schema_metadata(key,value) VALUES('schema_version','1')")
    conn.execute(
        "INSERT INTO extraction_runs(run_id,report_name,from_date,to_date,started_at,completed_at,status,row_count,source_columns_json) "
        "VALUES('r1','Report','2026-04-01','2026-04-02','2026-04-02T09:00:00','2026-04-02T09:01:00','COMPLETED',1,?)",
        (json.dumps(list(_sap_row(1, 0, "INV-1", "2026-04-01", 100).keys())),),
    )
    payload = json.dumps(_sap_row(1, 0, "INV-1", "2026-04-01", 100))
    conn.execute(
        "INSERT INTO raw_sales_rows(run_id,source_row_number,row_json,row_hash) VALUES('r1',1,?,'legacyhash')",
        (payload,),
    )
    conn.commit()
    conn.close()


class V025ReconciliationTests(unittest.TestCase):
    def test_fy_label_and_full_fy_boundaries(self):
        self.assertEqual(compute_fy_label(date(2026, 3, 31), date(2026, 3, 31)), "FY2025-26")
        self.assertEqual(compute_fy_label(date(2026, 4, 1), date(2027, 3, 31)), "FY2026-27")
        self.assertIsNone(compute_fy_label(date(2026, 3, 31), date(2026, 4, 1)))
        self.assertTrue(is_full_fy_range(date(2026, 4, 1), date(2026, 12, 31)))
        self.assertFalse(is_full_fy_range(date(2026, 4, 2), date(2026, 12, 31)))
        self.assertFalse(is_full_fy_range(date(2026, 4, 1), date(2027, 4, 1)))

    def test_build_doc_line_key_sap_internal_and_fallback(self):
        k1, s1 = build_doc_line_key(_sap_row(48219, 0, "INV-1", "2026-04-01", 100))
        self.assertEqual((k1, s1), ("sap:13:48219:0", "sap_internal"))
        k2, s2 = build_doc_line_key({
            "Document Type": "A/R Invoice",
            "Branch": "Branch A",
            "Invoice No": "INV-1",
            "Invoice Date": "2026-04-01T00:00:00",
            "Line Num": 1,
        })
        self.assertEqual((k2, s2), ("fb:a/r invoice|branch a|inv-1|2026-04-01|1", "fallback"))

    def test_v1_to_v2_migration_creates_verified_backup_and_backfills(self):
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "legacy.sqlite3"
            _create_v1_db(db_path)
            backup_dir = Path(tmp) / "backups"
            with SalesDatabase(db_path, backup_dir=backup_dir) as db:
                self.assertEqual(db.schema_version, 3)
                self.assertIsNotNone(db.migration_info["backup_path"])
                backup_file = Path(db.migration_info["backup_path"])
                self.assertTrue(backup_file.is_file())
                bconn = sqlite3.connect(str(backup_file))
                try:
                    self.assertEqual(bconn.execute("PRAGMA integrity_check").fetchone()[0], "ok")
                    self.assertEqual(get_schema_version(bconn), 1)
                finally:
                    bconn.close()
                self.assertEqual(db.connection.execute("SELECT COUNT(*) FROM raw_payloads").fetchone()[0], 1)
                self.assertEqual(db.connection.execute("SELECT COUNT(*) FROM extraction_run_lines").fetchone()[0], 1)
                # Legacy table kept intact as read-only archive.
                self.assertEqual(db.connection.execute("SELECT COUNT(*) FROM raw_sales_rows").fetchone()[0], 1)
                mig_rows = db.connection.execute("SELECT version, name FROM schema_migrations ORDER BY version").fetchall()
                self.assertEqual(
                    mig_rows,
                    [(2, "consolidated_fy_and_delta_raw"), (3, "shared_cleaned_sales_current")],
                )

    def test_failed_backup_aborts_migration_without_modifying_db(self):
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "legacy.sqlite3"
            _create_v1_db(db_path)
            with patch("migrations.backup_sqlite_database", side_effect=OSError("disk full")):
                with self.assertRaisesRegex(OSError, "disk full"):
                    SalesDatabase(db_path)
            conn = sqlite3.connect(str(db_path))
            try:
                self.assertEqual(get_schema_version(conn), 1)
                tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
                self.assertNotIn("sales_documents_current", tables)
            finally:
                conn.close()

    def test_delta_raw_deduplication_incremental_reconcile_and_idempotency(self):
        r1_rows = [
            _sap_row(1, 0, "INV-1", "2026-04-01", 100),
            _sap_row(2, 0, "INV-2", "2026-04-02", 200),
        ]
        r2_rows = [
            _sap_row(1, 0, "INV-1", "2026-04-01", 100),  # unchanged
            _sap_row(2, 0, "INV-2", "2026-04-02", 250),  # updated amount
            _sap_row(3, 0, "INV-3", "2026-04-03", 300),  # new
        ]
        cols = list(r1_rows[0].keys())
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            with SalesDatabase(db_path) as db:
                r1 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 2), cols)
                db.insert_rows(r1, 1, cols, [tuple(r.values()) for r in r1_rows])
                db.finish_run(r1, "COMPLETED")
                s1 = reconcile_run(db.connection, r1)
                self.assertEqual((s1["new_count"], s1["updated_count"], s1["unchanged_count"], s1["cancelled_count"]), (2, 0, 0, 0))

                r2 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 3), cols)
                db.insert_rows(r2, 1, cols, [tuple(r.values()) for r in r2_rows])
                db.finish_run(r2, "COMPLETED")
                s2 = reconcile_run(db.connection, r2)
                self.assertEqual((s2["new_count"], s2["updated_count"], s2["unchanged_count"], s2["cancelled_count"]), (1, 1, 1, 0))
                self.assertFalse(s2["skipped"])

                # Only 4 unique payloads stored instead of 5.
                self.assertEqual(db.connection.execute("SELECT COUNT(*) FROM raw_payloads").fetchone()[0], 4)
                self.assertEqual(db.connection.execute("SELECT COUNT(*) FROM extraction_run_lines").fetchone()[0], 5)

                # Re-running reconciliation on r2 is idempotent.
                s2_repeat = reconcile_run(db.connection, r2)
                self.assertTrue(s2_repeat["skipped"])

    def test_partial_run_never_cancels_missing_rows(self):
        r1_rows = [_sap_row(1, 0, "INV-1", "2026-04-01", 100), _sap_row(2, 0, "INV-2", "2026-04-02", 200)]
        r2_rows = [_sap_row(2, 0, "INV-2", "2026-04-02", 200)]
        cols = list(r1_rows[0].keys())
        with tempfile.TemporaryDirectory() as tmp:
            with SalesDatabase(Path(tmp) / "sales.sqlite3") as db:
                r1 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 5), cols)
                db.insert_rows(r1, 1, cols, [tuple(r.values()) for r in r1_rows])
                db.finish_run(r1, "COMPLETED")
                reconcile_run(db.connection, r1)

                r2 = db.begin_run("R", date(2026, 4, 2), date(2026, 4, 5), cols)
                db.insert_rows(r2, 1, cols, [tuple(r.values()) for r in r2_rows])
                db.finish_run(r2, "COMPLETED")
                s2 = reconcile_run(db.connection, r2)
                self.assertEqual(s2["mode"], "PARTIAL")
                self.assertEqual(s2["cancelled_count"], 0)
                active = db.connection.execute(
                    "SELECT COUNT(*) FROM sales_documents_current WHERE status='ACTIVE'"
                ).fetchone()[0]
                self.assertEqual(active, 2)

    def test_full_fy_threshold_cancellation_and_reinstatement(self):
        initial = [_sap_row(i, 0, f"INV-{i}", f"2026-04-{i:02d}", 100) for i in range(1, 13)]
        cols = list(initial[0].keys())
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            with SalesDatabase(db_path) as db:
                r1 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r1, 1, cols, [tuple(r.values()) for r in initial])
                db.finish_run(r1, "COMPLETED")
                reconcile_run(db.connection, r1)

                # Drop 3 of 12 (25% > 10%) -> blocked!
                r_bad = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r_bad, 1, cols, [tuple(r.values()) for r in initial[:9]])
                db.finish_run(r_bad, "COMPLETED")
                with self.assertRaisesRegex(ValueError, "safety threshold"):
                    reconcile_run(db.connection, r_bad, max_unverified_cancellation_pct=10.0)
                self.assertEqual(
                    db.connection.execute("SELECT COUNT(*) FROM sales_documents_current WHERE status='ACTIVE'").fetchone()[0],
                    12,
                )

                # Drop 1 of 12 (8.3% <= 10%) -> cancelled cleanly.
                r_cxl = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r_cxl, 1, cols, [tuple(r.values()) for r in initial[:11]])
                db.finish_run(r_cxl, "COMPLETED")
                s_cxl = reconcile_run(db.connection, r_cxl, max_unverified_cancellation_pct=10.0)
                self.assertEqual(s_cxl["cancelled_count"], 1)
                self.assertEqual(
                    db.connection.execute("SELECT status FROM sales_documents_current WHERE doc_line_key='sap:13:12:0'").fetchone()[0],
                    "CANCELLED",
                )

                # Reappear -> reinstated!
                r_back = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r_back, 1, cols, [tuple(r.values()) for r in initial])
                db.finish_run(r_back, "COMPLETED")
                reconcile_run(db.connection, r_back, max_unverified_cancellation_pct=10.0)
                self.assertEqual(
                    db.connection.execute("SELECT status FROM sales_documents_current WHERE doc_line_key='sap:13:12:0'").fetchone()[0],
                    "ACTIVE",
                )
                adj_types = [
                    r[0]
                    for r in db.connection.execute("SELECT adjustment_type FROM cancellation_adjustments ORDER BY id").fetchall()
                ]
                self.assertEqual(adj_types, ["CANCELLED", "REINSTATED"])

    def test_hana_verified_cancellation_cancels_only_confirmed_docs(self):
        rows = [_sap_row(i, 0, f"INV-{i}", f"2026-04-{i:02d}", 100) for i in range(1, 5)]
        cols = list(rows[0].keys())
        with tempfile.TemporaryDirectory() as tmp:
            with SalesDatabase(Path(tmp) / "sales.sqlite3") as db:
                r1 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r1, 1, cols, [tuple(r.values()) for r in rows])
                db.finish_run(r1, "COMPLETED")
                reconcile_run(db.connection, r1)

                # Drop DocEntry 3 and 4, but HANA only confirms DocEntry 3 is CANCELED='Y'.
                r2 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r2, 1, cols, [tuple(r.values()) for r in rows[:2]])
                db.finish_run(r2, "COMPLETED")
                summary = reconcile_run(
                    db.connection,
                    r2,
                    cancelled_checker=lambda _by_type: {(13, 3)},
                )
                self.assertEqual(summary["cancelled_count"], 1)
                statuses = dict(
                    db.connection.execute("SELECT doc_line_key, status FROM sales_documents_current").fetchall()
                )
                self.assertEqual(statuses["sap:13:3:0"], "CANCELLED")
                self.assertEqual(statuses["sap:13:4:0"], "ACTIVE")

    def test_duplicate_doc_line_key_in_run_fails_reconciliation(self):
        rows = [_sap_row(1, 0, "INV-1", "2026-04-01", 100), _sap_row(1, 0, "INV-1", "2026-04-01", 120)]
        cols = list(rows[0].keys())
        with tempfile.TemporaryDirectory() as tmp:
            with SalesDatabase(Path(tmp) / "sales.sqlite3") as db:
                r1 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 1), cols)
                db.insert_rows(r1, 1, cols, [tuple(r.values()) for r in rows])
                db.finish_run(r1, "COMPLETED")
                with self.assertRaisesRegex(ValueError, "duplicate document-line key"):
                    reconcile_run(db.connection, r1)
                row = db.connection.execute(
                    "SELECT status, duplicate_key_count FROM reconciliation_runs WHERE run_id=?", (r1,)
                ).fetchone()
                self.assertEqual(row, ("FAILED", 1))

    def test_export_consolidated_fy_excludes_cancelled_rows(self):
        rows = [_sap_row(i, 0, f"INV-{i}", f"2026-04-{i:02d}", 100) for i in range(1, 13)]
        cols = list(rows[0].keys())
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            with SalesDatabase(db_path) as db:
                r1 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r1, 1, cols, [tuple(r.values()) for r in rows])
                db.finish_run(r1, "COMPLETED")
                reconcile_run(db.connection, r1)
                r2 = db.begin_run("R", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r2, 1, cols, [tuple(r.values()) for r in rows[:11]])
                db.finish_run(r2, "COMPLETED")
                reconcile_run(db.connection, r2)

            self.assertEqual(list_fy_labels(db_path), ["FY2026-27"])
            out = Path(tmp) / "fy.xlsx"
            _, count = export_consolidated_fy_to_excel(db_path, "FY2026-27", out)
            self.assertEqual(count, 11)
            wb = load_workbook(out, read_only=True, data_only=False)
            try:
                ws = wb["FY2026-27 Sales"]
                data_rows = list(ws.iter_rows(values_only=False))
                self.assertEqual(len(data_rows), 12)  # header + 11 active rows
                date_idx = [c.value for c in data_rows[0]].index("Invoice Date")
                self.assertEqual(data_rows[1][date_idx].number_format, "DD-MM-YYYY")
            finally:
                wb.close()

    def test_get_reconciliation_config_validation(self):
        cfg = get_reconciliation_config({})
        self.assertEqual(cfg["fy_start_month"], 4)
        self.assertEqual(cfg["max_unverified_cancellation_pct"], 10.0)
        self.assertTrue(cfg["backup_before_migration"])
        with self.assertRaises(ValueError):
            get_reconciliation_config({"reconciliation": {"fy_start_month": 13}})
        with self.assertRaises(ValueError):
            get_reconciliation_config({"reconciliation": {"max_unverified_cancellation_pct": 101}})


if __name__ == "__main__":
    unittest.main()
