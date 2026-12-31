import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from src.sqlite_store import (
    SalesDatabase,
    database_path,
    export_run_to_excel,
    export_runs_to_excel,
)


class SQLiteStoreTests(unittest.TestCase):
    def test_run_batch_insert_and_excel_export(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db_path = root / "sales.sqlite3"
            with SalesDatabase(db_path) as store:
                run_id = store.begin_run("Test", date(2026, 4, 1), date(2026, 4, 2), ["Invoice No", "Invoice Date", "Amount"])
                self.assertEqual(
                    store.insert_rows(
                        run_id,
                        1,
                        ["Invoice No", "Invoice Date", "Amount"],
                        [("INV-1", "2026-04-01", 10.5), ("INV-2", "2026-04-02T00:00:00Z", 20)],
                    ),
                    2,
                )
                store.finish_run(run_id, "COMPLETED")
                self.assertEqual(store.get_run(run_id)[7], 2)

            output = root / "export.xlsx"
            path, count = export_run_to_excel(db_path, run_id, output, batch_size=1)
            self.assertTrue(path.exists())
            self.assertEqual(count, 2)
            wb = load_workbook(output, read_only=True, data_only=False)
            try:
                ws = wb["Raw Sales"]
                rows = list(ws.iter_rows(values_only=False))
                self.assertEqual([c.value for c in rows[0]], ["Invoice No", "Invoice Date", "Amount"])
                self.assertEqual(rows[1][0].value, "INV-1")
                self.assertEqual(rows[1][1].number_format, "DD-MM-YYYY")
                self.assertEqual(rows[1][1].value.date(), date(2026, 4, 1))
                self.assertEqual(rows[2][1].value.date(), date(2026, 4, 2))
                self.assertEqual(rows[2][2].value, 20)
            finally:
                wb.close()

    def test_run_records_are_separate_and_immutable(self):
        with tempfile.TemporaryDirectory() as tmp:
            with SalesDatabase(Path(tmp) / "sales.sqlite3") as store:
                first = store.begin_run("Test", date(2026, 4, 1), date(2026, 4, 1), ["A"])
                store.insert_rows(first, 1, ["A"], [("original",)])
                store.finish_run(first, "COMPLETED")
                second = store.begin_run("Test", date(2026, 4, 2), date(2026, 4, 2), ["A"])
                store.insert_rows(second, 1, ["A"], [("new",)])
                store.finish_run(second, "COMPLETED")
                self.assertEqual([r["A"] for r in store.iter_run_rows(first)], ["original"])
                self.assertEqual([r["A"] for r in store.iter_run_rows(second)], ["new"])

    def test_database_path_default_uses_database_folder(self):
        root = Path("C:/proj")
        self.assertEqual(database_path({}, root), root / "database" / "sap_daily_sales.sqlite3")

    def test_export_prevents_formula_injection(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db_path = root / "sales.sqlite3"
            with SalesDatabase(db_path) as store:
                run_id = store.begin_run("Test", date(2026, 4, 1), date(2026, 4, 1), ["Party Name"])
                store.insert_rows(run_id, 1, ["Party Name"], [("=1+1",)])
                store.finish_run(run_id, "COMPLETED")
            output = root / "safe.xlsx"
            export_runs_to_excel(db_path, [run_id], output, "RAW", 10)
            wb = load_workbook(output, read_only=False, data_only=False)
            try:
                cell = wb["Raw Sales"]["A2"]
                self.assertEqual(cell.data_type, "s")
                self.assertEqual(cell.value, "=1+1")
            finally:
                wb.close()

    def test_export_checks_row_limit_union_columns_and_run_status(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db_path = root / "sales.sqlite3"
            with SalesDatabase(db_path) as store:
                r1 = store.begin_run("T", date(2026, 4, 1), date(2026, 4, 1), ["A"])
                store.insert_rows(r1, 1, ["A"], [("v1",)])
                store.finish_run(r1, "COMPLETED")
                r2 = store.begin_run("T", date(2026, 4, 2), date(2026, 4, 2), ["A", "B"])
                store.insert_rows(r2, 1, ["A", "B"], [("v2", "b2")])
                store.finish_run(r2, "COMPLETED")
                r_fail = store.begin_run("T", date(2026, 4, 3), date(2026, 4, 3), ["A"])
                store.insert_rows(r_fail, 1, ["A"], [("bad",)])
                store.finish_run(r_fail, "FAILED", "network error")

            with self.assertRaisesRegex(ValueError, "not completed"):
                export_runs_to_excel(db_path, [r1, r_fail], root / "bad.xlsx", "RAW", 10)

            with patch("src.sqlite_store.MAX_EXCEL_DATA_ROWS", 1):
                with self.assertRaisesRegex(ValueError, "worksheet limit"):
                    export_runs_to_excel(db_path, [r1, r2], root / "too_big.xlsx", "RAW", 10)
            self.assertFalse((root / "too_big.xlsx").exists())

            out = root / "union.xlsx"
            export_runs_to_excel(db_path, [r1, r2], out, "RAW", 10)
            wb = load_workbook(out, read_only=True, data_only=True)
            try:
                rows = list(wb["Raw Sales"].iter_rows(max_col=2, values_only=True))
                self.assertEqual(rows[0], ("A", "B"))
                self.assertEqual(rows[1], ("v1", None))
                self.assertEqual(rows[2], ("v2", "b2"))
            finally:
                wb.close()

    def test_no_write_on_existing_initialized_db_open(self):
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            with SalesDatabase(db_path):
                pass
            with SalesDatabase(db_path) as store:
                self.assertEqual(store.connection.total_changes, 0)


if __name__ == "__main__":
    unittest.main()
