import csv
import json
import sqlite3
import sys
import tempfile
import types
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from config import (
    discover_reports,
    prepare_sql,
    run_reports,
    set_report_scheduled,
)
from sqlite_store import (
    SalesDatabase,
    export_runs_to_csv,
    export_runs_to_excel,
    get_latest_completed_run,
    list_completed_runs,
    list_report_names,
)


def _sales_row(doc_entry: int = 1, inv_no: str = "INV-1", inv_date: str = "2026-04-01"):
    return {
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
        "Amount": 100.0,
        "CGSTAmt": 0.0,
        "CGSTRate": 0.0,
        "SGSTAmt": 0.0,
        "SGSTRate": 0.0,
        "IGSTAmt": 18.0,
        "IGSTRate": 18.0,
        "Total Amount": 118.0,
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


class MultiReportDiscoveryTests(unittest.TestCase):
    def test_discovers_sql_folder_skips_examples_and_subfolders(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sql_dir = root / "sql"
            no_date_dir = sql_dir / "no_date"
            (sql_dir / "archive").mkdir(parents=True)
            no_date_dir.mkdir(parents=True)
            (sql_dir / "Daily_Report_Template.example.sql").write_text("SELECT 1", encoding="utf-8")
            (sql_dir / "Daily_Report_Template.sql").write_text(
                "SELECT '@@FROM_DATE@@' AS F, '@@TO_DATE@@' AS T", encoding="utf-8"
            )
            (sql_dir / "Open_Orders.sql").write_text(
                "SELECT 1 AS OrderNo WHERE DocDate BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'", encoding="utf-8"
            )
            (sql_dir / "Stock_Snapshot.sql").write_text(
                "SELECT 2 AS ItemCode WHERE DocDate BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'", encoding="utf-8"
            )
            (sql_dir / "Unbounded_Bad.sql").write_text("SELECT * FROM OITW", encoding="utf-8")
            (no_date_dir / "Current_Inventory.sql").write_text("SELECT ItemCode, OnHand FROM OITW", encoding="utf-8")
            (no_date_dir / "Template.example.sql").write_text("SELECT 0", encoding="utf-8")
            (sql_dir / "archive" / "Old_Query.sql").write_text("SELECT 99", encoding="utf-8")

            cfg = {
                "report": {
                    "name": "Daily Sales Report",
                    "sql_file": "sql/Daily_Report_Template.sql",
                    "disabled_in_schedule": ["sql/Stock_Snapshot.sql"],
                }
            }
            reports = discover_reports(cfg, project_root=root)
            self.assertEqual(
                [r.name for r in reports],
                ["Daily Sales Report", "Open_Orders", "Stock_Snapshot", "Unbounded_Bad", "Current_Inventory"],
            )

            sales, orders, stock, unbounded, no_date_inv = reports
            self.assertTrue(sales.is_sales)
            self.assertTrue(sales.reconcile)
            self.assertTrue(sales.clean)
            self.assertTrue(sales.require_date_tokens)
            self.assertTrue(sales.has_date_tokens)
            self.assertTrue(sales.scheduled)

            self.assertFalse(orders.is_sales)
            self.assertFalse(orders.reconcile)
            self.assertFalse(orders.clean)
            self.assertTrue(orders.require_date_tokens)
            self.assertTrue(orders.has_date_tokens)
            self.assertTrue(orders.scheduled)

            self.assertFalse(stock.scheduled)
            self.assertTrue(unbounded.require_date_tokens)
            self.assertFalse(unbounded.has_date_tokens)

            self.assertFalse(no_date_inv.is_sales)
            self.assertFalse(no_date_inv.require_date_tokens)
            self.assertFalse(no_date_inv.has_date_tokens)
            self.assertTrue(no_date_inv.scheduled)

    def test_set_report_scheduled_persists_opt_out_cleanly(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sql_dir = root / "sql"
            sql_dir.mkdir()
            (sql_dir / "Daily_Report_Template.sql").write_text("SELECT '@@FROM_DATE@@' '@@TO_DATE@@'", encoding="utf-8")
            (sql_dir / "Stock_Snapshot.sql").write_text("SELECT 1", encoding="utf-8")
            cfg_file = root / "config" / "config.json"
            cfg = {
                "report": {
                    "name": "Daily Sales Report",
                    "sql_file": "sql/Daily_Report_Template.sql",
                }
            }
            updated = set_report_scheduled(
                cfg, "sql/Stock_Snapshot.sql", False, config_file=cfg_file
            )
            reports = {r.name: r for r in discover_reports(updated, project_root=root)}
            self.assertFalse(reports["Stock_Snapshot"].scheduled)
            self.assertTrue(reports["Daily Sales Report"].scheduled)

            updated2 = set_report_scheduled(
                updated, "sql/Stock_Snapshot.sql", True, config_file=cfg_file
            )
            reports2 = {r.name: r for r in discover_reports(updated2, project_root=root)}
            self.assertTrue(reports2["Stock_Snapshot"].scheduled)

    def test_prepare_sql_requires_both_date_tokens_for_all_queries(self):
        self.assertEqual(
            prepare_sql(
                "SELECT * FROM OINV WHERE DocDate BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'",
                date(2026, 4, 1),
                date(2026, 4, 2),
            ),
            "SELECT * FROM OINV WHERE DocDate BETWEEN '2026-04-01' AND '2026-04-02'",
        )
        with self.assertRaisesRegex(ValueError, "FROM DATE"):
            prepare_sql("SELECT * FROM OITW", date(2026, 4, 1), date(2026, 4, 2))
        with self.assertRaisesRegex(ValueError, "FROM DATE"):
            prepare_sql("SELECT * FROM OINV WHERE DocDate <= '@@TO_DATE@@'", date(2026, 4, 1), date(2026, 4, 2))
        with self.assertRaisesRegex(ValueError, "TO DATE"):
            prepare_sql("SELECT * FROM OINV WHERE DocDate >= '@@FROM_DATE@@'", date(2026, 4, 1), date(2026, 4, 2))


class MultiReportPipelineAndExportTests(unittest.TestCase):
    def test_run_reports_isolates_sales_vs_generic_and_continues_on_failure(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sql_dir = root / "sql"
            no_date_dir = sql_dir / "no_date"
            no_date_dir.mkdir(parents=True)
            (sql_dir / "Daily_Report_Template.sql").write_text(
                "SELECT * FROM SALES WHERE D BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'",
                encoding="utf-8",
            )
            (sql_dir / "Broken_Query.sql").write_text(
                "SELECT * FROM BROKEN WHERE D BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'", encoding="utf-8"
            )
            (sql_dir / "Missing_Dates.sql").write_text("SELECT * FROM UNBOUNDED_TABLE", encoding="utf-8")
            (sql_dir / "Stock_Snapshot.sql").write_text(
                "SELECT ItemCode, OnHand FROM OITW WHERE D BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'",
                encoding="utf-8",
            )
            (no_date_dir / "Open_Backlog.sql").write_text(
                "SELECT OrderNo FROM BACKLOG WHERE Status = 'O'", encoding="utf-8"
            )

            db_path = root / "database" / "test.sqlite3"
            cfg = {
                "hana": {"host": "h", "port": 30015, "user": "u", "schema": "S"},
                "report": {"name": "Daily Sales Report", "sql_file": "sql/Daily_Report_Template.sql"},
                "database": {"path": str(db_path), "batch_size": 100},
                "cleaner": {},
            }

            s_row = _sales_row()
            s_cols = list(s_row.keys())
            s_vals = [tuple(s_row[c] for c in s_cols)]

            class FakeConnector:
                def __init__(self, _cfg, project_root=None):
                    pass

                def connect(self):
                    return object()

                def stream_query(self, sql, batch_size=25000):
                    if "UNBOUNDED_TABLE" in sql:
                        raise AssertionError("Query missing date placeholders must be blocked before HANA execution")
                    if "BROKEN" in sql:
                        raise RuntimeError("Invalid column BROKEN")
                    if "OITW" in sql:
                        yield ["ItemCode", "OnHand"], None
                        yield None, [("ITM-1", 42), ("ITM-2", 0)]
                        return
                    if "BACKLOG" in sql:
                        yield ["OrderNo"], None
                        yield None, [("SO-500",)]
                        return
                    yield s_cols, None
                    yield None, s_vals

                def fetch_cancelled_doc_entries(self, _map):
                    return set()

                def close(self):
                    pass

            fake_hana_mod = types.ModuleType("hana_connector")
            fake_hana_mod.HanaConnector = FakeConnector
            with patch.dict(sys.modules, {"hana_connector": fake_hana_mod}), self.assertLogs("config", level="ERROR"):
                summary = run_reports(
                    date(2026, 4, 1),
                    date(2026, 4, 1),
                    config=cfg,
                    project_root=root,
                    scheduled_only=True,
                    clean_sales=True,
                )

            self.assertEqual(
                [r["report_name"] for r in summary["succeeded"]],
                ["Daily Sales Report", "Stock_Snapshot", "Open_Backlog"],
            )
            self.assertEqual([r["report_name"] for r in summary["failed"]], ["Broken_Query", "Missing_Dates"])
            self.assertIn("FROM DATE", summary["failed"][1]["error"])

            # Verify sales tables contain ONLY Daily Sales Report rows (1 row), not Stock_Snapshot or Open_Backlog rows.
            with SalesDatabase(db_path) as db:
                self.assertEqual(
                    db.connection.execute("SELECT COUNT(*) FROM sales_documents_current").fetchone()[0], 1
                )
                self.assertEqual(
                    db.connection.execute("SELECT COUNT(*) FROM cleaned_sales_current").fetchone()[0], 1
                )
                self.assertEqual(list_report_names(db_path), ["Daily Sales Report", "Open_Backlog", "Stock_Snapshot"])

            sales_runs = list_completed_runs(db_path, date(2026, 4, 1), date(2026, 4, 1), report_name="Daily Sales Report")
            stock_runs = list_completed_runs(db_path, date(2026, 4, 1), date(2026, 4, 1), report_name="Stock_Snapshot")
            self.assertEqual(len(sales_runs), 1)
            self.assertEqual(len(stock_runs), 1)

            csv_out = root / "stock.csv"
            path, count = export_runs_to_csv(db_path, [stock_runs[0][0]], csv_out, "RAW", batch_size=1)
            self.assertTrue(path.exists())
            self.assertEqual(count, 2)
            with open(csv_out, "r", encoding="utf-8-sig", newline="") as handle:
                rows = list(csv.reader(handle))
            self.assertEqual(rows, [["ItemCode", "OnHand"], ["ITM-1", "42"], ["ITM-2", "0"]])

    def test_csv_export_formats_dates_and_nonexistent_db_lookup_does_not_create_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            missing_db = root / "missing.sqlite3"
            self.assertEqual(list_report_names(missing_db), [])
            self.assertIsNone(get_latest_completed_run(missing_db, "Stock_Snapshot"))
            self.assertFalse(missing_db.exists())

            db_path = root / "store.sqlite3"
            with SalesDatabase(db_path) as db:
                r1 = db.begin_run("Open_Orders", date(2026, 4, 1), date(2026, 4, 1), ["OrderNo", "OrderDate", "Note"])
                db.insert_rows(
                    r1, 1, ["OrderNo", "OrderDate", "Note"], [("SO-1", "2026-04-01T00:00:00", "=1+1")], is_sales=False
                )
                db.finish_run(r1, "COMPLETED")
                latest = get_latest_completed_run(db_path, "Open_Orders")
                self.assertIsNotNone(latest)
                self.assertEqual(latest["run_id"], r1)

            csv_out = root / "orders.csv"
            _, count = export_runs_to_csv(db_path, [r1], csv_out, "RAW", 10)
            self.assertEqual(count, 1)
            with open(csv_out, "r", encoding="utf-8-sig", newline="") as handle:
                rows = list(csv.reader(handle))
            self.assertEqual(rows, [["OrderNo", "OrderDate", "Note"], ["SO-1", "2026-04-01", "=1+1"]])

            # Excel export still works alongside CSV export for generic reports
            xlsx_out = root / "orders.xlsx"
            _, xcount = export_runs_to_excel(db_path, [r1], xlsx_out, "RAW", 10)
            self.assertEqual(xcount, 1)

            with self.assertRaisesRegex(ValueError, "must be RAW or CLEANED"):
                export_runs_to_csv(db_path, [r1], root / "bad.csv", "OTHER", 10)
            with self.assertRaisesRegex(ValueError, "No completed extraction runs"):
                export_runs_to_csv(db_path, [], root / "bad.csv", "RAW", 10)

    def test_discover_reports_disambiguates_duplicate_names_and_overrides(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sql_dir = root / "sql"
            sql_dir.mkdir()
            (sql_dir / "Daily_Report_Template.sql").write_text("SELECT '@@FROM_DATE@@' '@@TO_DATE@@'", encoding="utf-8")
            (sql_dir / "Daily Sales Report.sql").write_text(
                "SELECT 1 WHERE D BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'", encoding="utf-8"
            )
            cfg = {
                "report": {"name": "Daily Sales Report", "sql_file": "sql/Daily_Report_Template.sql"},
                "reports": {
                    "Daily Sales Report.sql": {"name": "Custom Sales Copy"},
                },
            }
            reports = discover_reports(cfg, project_root=root)
            self.assertEqual(
                [r.name for r in reports],
                ["Daily Sales Report", "Custom Sales Copy"],
            )
            self.assertTrue(reports[1].has_date_tokens)
            self.assertFalse(reports[1].is_sales)

            cfg_collision = {
                "report": {"name": "Daily Sales Report", "sql_file": "sql/Daily_Report_Template.sql"},
            }
            reports_colliding = discover_reports(cfg_collision, project_root=root)
            self.assertEqual(
                [r.name for r in reports_colliding],
                ["Daily Sales Report", "Daily Sales Report (Daily Sales Report.sql)"],
            )

    def test_run_scheduled_main_runs_multi_reports_and_raises_on_partial_failure(self):
        import logging
        import run_scheduled

        root_logger = logging.getLogger()
        prior_handlers = list(root_logger.handlers)
        try:
            with tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                db_path = root / "db.sqlite3"
                summary_ok = {
                    "succeeded": [
                        {
                            "report_name": "Open_Orders",
                            "extraction": {
                                "run_id": "r1",
                                "row_count": 5,
                                "database_path": db_path,
                                "reconciliation": None,
                            },
                            "cleaning": None,
                        }
                    ],
                    "failed": [],
                }
                try:
                    with patch.object(run_scheduled, "PROJECT_ROOT", root), patch.object(
                        run_scheduled, "run_reports", return_value=summary_ok
                    ) as mock_run:
                        run_scheduled.main()
                        mock_run.assert_called_once()

                    summary_partial_fail = {
                        **summary_ok,
                        "failed": [{"report_name": "Broken", "error": "RuntimeError: boom"}],
                    }
                    with patch.object(run_scheduled, "PROJECT_ROOT", root), patch.object(
                        run_scheduled, "run_reports", return_value=summary_partial_fail
                    ), self.assertLogs("", level="ERROR"):
                        with self.assertRaisesRegex(RuntimeError, "1 scheduled report\\(s\\) failed"):
                            run_scheduled.main()
                finally:
                    for handler in list(root_logger.handlers):
                        if handler not in prior_handlers:
                            root_logger.removeHandler(handler)
                            handler.close()
        finally:
            root_logger.handlers = prior_handlers

    def test_gui_multi_report_selection_schedule_and_export_controls(self):
        import main as app_main

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sql_dir = root / "sql"
            no_date_dir = sql_dir / "no_date"
            no_date_dir.mkdir(parents=True)
            (sql_dir / "Daily_Report_Template.sql").write_text(
                "SELECT '@@FROM_DATE@@' AS F, '@@TO_DATE@@' AS T", encoding="utf-8"
            )
            (sql_dir / "Open_Orders.sql").write_text(
                "SELECT 1 AS OrderNo WHERE D BETWEEN '@@FROM_DATE@@' AND '@@TO_DATE@@'", encoding="utf-8"
            )
            (sql_dir / "Invalid_No_Dates.sql").write_text("SELECT 1 AS Anything", encoding="utf-8")
            (no_date_dir / "Item_Master.sql").write_text("SELECT ItemCode FROM OITM", encoding="utf-8")
            (sql_dir / "Daily_Report_Template.example.sql").write_text("SELECT 9", encoding="utf-8")

            db_path = root / "database" / "gui.sqlite3"
            with SalesDatabase(db_path) as db:
                r1 = db.begin_run("Open_Orders", date(2026, 5, 1), date(2026, 5, 2), ["OrderNo"])
                db.insert_rows(r1, 1, ["OrderNo"], [("SO-100",)], is_sales=False)
                db.finish_run(r1, "COMPLETED")

            cfg_file = root / "config" / "config.json"
            cfg_file.parent.mkdir(parents=True)
            cfg = {
                "report": {
                    "name": "Daily Sales Report",
                    "sql_file": "sql/Daily_Report_Template.sql",
                },
                "database": {"path": str(db_path), "batch_size": 100},
            }
            cfg_file.write_text(json.dumps(cfg), encoding="utf-8")

            with patch.object(app_main, "PROJECT_ROOT", root), patch.object(app_main, "CONFIG_FILE", cfg_file):
                app = app_main.SAPDailySalesApp()
                try:
                    app.withdraw()
                    self.assertEqual(
                        [r.name for r in app.discovered_reports],
                        ["Daily Sales Report", "Invalid_No_Dates", "Open_Orders", "Item_Master"],
                    )
                    self.assertTrue(app.report_run_vars["sql/Daily_Report_Template.sql"].get())
                    self.assertTrue(app.report_run_vars["sql/Open_Orders.sql"].get())
                    self.assertFalse(app.report_run_vars["sql/Invalid_No_Dates.sql"].get())
                    self.assertTrue(app.report_run_vars["sql/no_date/Item_Master.sql"].get())
                    self.assertEqual(
                        list(app.export_report_combo.cget("values")),
                        ["Daily Sales Report", "Invalid_No_Dates", "Open_Orders", "Item_Master"],
                    )

                    # Default selected report is Sales: CLEANED allowed & cleaner enabled
                    self.assertEqual(app.export_report_var.get(), "Daily Sales Report")
                    self.assertEqual(list(app.export_type_combo.cget("values")), ["RAW", "CLEANED"])
                    self.assertEqual(str(app.clean_button.cget("state")), "normal")

                    # Switch to Open_Orders: CLEANED removed, forced to RAW, cleaner disabled
                    app.export_type_var.set("CLEANED")
                    app.export_report_var.set("Open_Orders")
                    app._on_export_report_changed()
                    self.assertEqual(list(app.export_type_combo.cget("values")), ["RAW"])
                    self.assertEqual(app.export_type_var.get(), "RAW")
                    self.assertEqual(str(app.clean_button.cget("state")), "disabled")
                    self.assertIn("2026-05-01 to 2026-05-02 (1 rows)", app.export_latest_var.get())

                    app.apply_latest_run_dates()
                    self.assertEqual(app.export_from_var.get(), "2026-05-01")
                    self.assertEqual(app.export_to_var.get(), "2026-05-02")

                    # Toggle schedule off for Open_Orders and verify config.json updated
                    app.report_sched_vars["sql/Open_Orders.sql"].set(False)
                    app.on_toggle_schedule("sql/Open_Orders.sql")
                    saved_cfg = json.loads(cfg_file.read_text(encoding="utf-8"))
                    self.assertEqual(saved_cfg["report"]["disabled_in_schedule"], ["sql/Open_Orders.sql"])

                    # Ticking a query missing date tokens is blocked before launching worker
                    app.report_run_vars["sql/Invalid_No_Dates.sql"].set(True)
                    with patch.object(app_main.messagebox, "showerror") as mock_err, patch.object(
                        app_main.threading, "Thread"
                    ) as mock_thread:
                        app.start_report()
                        mock_err.assert_called_once()
                        self.assertIn("Missing Date Placeholders", mock_err.call_args[0][0])
                        mock_thread.assert_not_called()

                    # Untick invalid top-level query; sql/no_date/Item_Master.sql passes validation
                    app.report_run_vars["sql/Invalid_No_Dates.sql"].set(False)
                    with patch.object(app_main.messagebox, "showerror") as mock_err, patch.object(
                        app_main.threading, "Thread"
                    ) as mock_thread:
                        app.start_report()
                        mock_err.assert_not_called()
                        mock_thread.assert_called_once()
                        app._set_busy(False)
                finally:
                    app.destroy()


if __name__ == "__main__":
    unittest.main()
