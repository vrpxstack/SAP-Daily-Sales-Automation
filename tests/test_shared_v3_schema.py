"""Tests for SDSA schema v3 shared consolidated tables (cleaned_sales_current)."""
from __future__ import annotations

import sqlite3
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from migrations import _V1_SCHEMA_SQL, _V2_TABLES_SQL, get_schema_version
from reconciliation import reconcile_run
from sqlite_store import SalesDatabase, clean_database_runs


def _full_sap_row(doc_entry: int, inv_no: str, inv_date: str, amount: float = 100.0, **overrides):
    row = {
        "Document Type": "A/R Invoice",
        "Party Code": "C001",
        "Party Name": "Alpha Clinic",
        "Branch": "Mumbai",
        "Invoice No": inv_no,
        "Invoice Date": inv_date,
        "Line Num": 1,
        "Code": "P-100",
        "Family": "Cardio",
        "HSNcode": "9018",
        "Serial/Batch No.": f"B-{doc_entry}",
        "Quantity": 2,
        "UOM": "Nos",
        "Amount": amount,
        "CGSTAmt": 0,
        "CGSTRate": 0,
        "SGSTAmt": 0,
        "SGSTRate": 0,
        "IGSTAmt": round(amount * 0.18, 2),
        "IGSTRate": 18,
        "Total Amount": round(amount * 1.18, 2),
        "Division": "Devices",
        "AR Credit Memo No & dt": "",
        "PARTY ORDER NO": "PO-1",
        "SO No": "SO-1",
        "SO Date": inv_date,
        "PI NO": "PI-1",
        "PI Date": inv_date,
        "SAP ObjType": 13,
        "SAP DocEntry": doc_entry,
        "SAP LineNum": 0,
    }
    row.update(overrides)
    return row


class SharedV3SchemaTests(unittest.TestCase):
    def test_v2_to_v3_migration_creates_backup_and_view(self):
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "v2.sqlite3"
            conn = sqlite3.connect(str(db_path))
            conn.executescript(_V1_SCHEMA_SQL)
            conn.executescript(_V2_TABLES_SQL)
            conn.execute("INSERT INTO schema_metadata(key,value) VALUES('schema_version','2')")
            conn.execute(
                "INSERT INTO extraction_runs(run_id,report_name,from_date,to_date,started_at,status,row_count) "
                "VALUES('r1','Daily','2026-04-01','2026-04-01','2026-04-01T10:00:00','COMPLETED',0)"
            )
            conn.commit()
            conn.close()

            with SalesDatabase(db_path, backup_dir=Path(tmp) / "backups") as db:
                self.assertEqual(db.schema_version, 3)
                self.assertIsNotNone(db.migration_info["backup_path"])
                bconn = sqlite3.connect(str(db.migration_info["backup_path"]))
                try:
                    self.assertEqual(get_schema_version(bconn), 2)
                finally:
                    bconn.close()
                objects = {
                    r[0]: r[1]
                    for r in db.connection.execute("SELECT name, type FROM sqlite_master").fetchall()
                }
                self.assertEqual(objects.get("cleaned_sales_current"), "table")
                self.assertEqual(objects.get("cleaned_sales_validation_current"), "table")
                self.assertEqual(objects.get("v_sales_facts_active"), "view")

    def test_incremental_clean_rules_change_and_cancellation_propagation(self):
        rows = [_full_sap_row(i, f"INV-{i}", f"2026-04-{i:02d}", 100.0) for i in range(1, 13)]
        cols = list(rows[0].keys())
        rules_v1 = {
            "export_invoice_prefixes": ["EXP-"],
            "interbranch_company_prefixes": [],
            "sample_customer_names": [],
            "export_sample_suffix": "export",
            "scrap_item_prefixes": ["SCP"],
            "marketing_item_prefixes": ["MKT"],
        }
        rules_v2 = dict(rules_v1, sample_customer_names=["alpha clinic"])

        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "shared.sqlite3"
            with SalesDatabase(db_path) as db:
                r1 = db.begin_run("Daily", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r1, 1, cols, [tuple(r.values()) for r in rows])
                db.finish_run(r1, "COMPLETED")
                reconcile_run(db.connection, r1)

            first = clean_database_runs(db_path, [r1], cleaner_rules=rules_v1)
            self.assertEqual(first["current_upserted"], 12)
            self.assertEqual(first["current_skipped"], 0)

            # Re-clean with identical payloads and identical rules skips all 12 rows.
            repeat = clean_database_runs(db_path, [r1], cleaner_rules=rules_v1)
            self.assertEqual(repeat["current_upserted"], 0)
            self.assertEqual(repeat["current_skipped"], 12)

            # Changing rules_hash triggers re-clean and updates Sale Nature to Sample.
            updated = clean_database_runs(db_path, [r1], cleaner_rules=rules_v2)
            self.assertEqual(updated["current_upserted"], 12)
            with SalesDatabase(db_path) as db:
                sample_count = db.connection.execute(
                    "SELECT COUNT(*) FROM v_sales_facts_active WHERE sale_nature='Sample'"
                ).fetchone()[0]
                iso_date = db.connection.execute(
                    "SELECT invoice_date FROM v_sales_facts_active WHERE doc_line_key='sap:13:10:0'"
                ).fetchone()[0]
                total_amt = db.connection.execute(
                    "SELECT total_amount FROM v_sales_facts_active WHERE doc_line_key='sap:13:1:0'"
                ).fetchone()[0]
                self.assertEqual(sample_count, 12)
                self.assertEqual(iso_date, "2026-04-10")  # no month/day swap
                self.assertAlmostEqual(total_amt, 118.0)

                # Full-FY cancellation drops 1 of 12 (8.3% <= 10%) -> propagates to cleaned_sales_current.
                r2 = db.begin_run("Daily", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r2, 1, cols, [tuple(r.values()) for r in rows[:11]])
                db.finish_run(r2, "COMPLETED")
                reconcile_run(db.connection, r2, max_unverified_cancellation_pct=10.0)
                self.assertEqual(
                    db.connection.execute("SELECT COUNT(*) FROM v_sales_facts_active").fetchone()[0],
                    11,
                )
                self.assertEqual(
                    db.connection.execute(
                        "SELECT status FROM cleaned_sales_current WHERE doc_line_key='sap:13:12:0'"
                    ).fetchone()[0],
                    "CANCELLED",
                )

                # Reinstatement restores status='ACTIVE' in cleaned_sales_current and view.
                r3 = db.begin_run("Daily", date(2026, 4, 1), date(2026, 4, 30), cols)
                db.insert_rows(r3, 1, cols, [tuple(r.values()) for r in rows])
                db.finish_run(r3, "COMPLETED")
                reconcile_run(db.connection, r3, max_unverified_cancellation_pct=10.0)
                self.assertEqual(
                    db.connection.execute("SELECT COUNT(*) FROM v_sales_facts_active").fetchone()[0],
                    12,
                )
                self.assertEqual(
                    db.connection.execute(
                        "SELECT cancelled_at FROM cleaned_sales_current WHERE doc_line_key='sap:13:12:0'"
                    ).fetchone()[0],
                    None,
                )


if __name__ == "__main__":
    unittest.main()
