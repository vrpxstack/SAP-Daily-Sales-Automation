import json
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from src.cleaner_engine import clean_dataframe
from src.sqlite_store import SalesDatabase, clean_database_runs, export_runs_to_excel

TEST_RULES = {
    "export_invoice_prefixes": ["EXP-", "EXS-"],
    "interbranch_company_prefixes": ["Example Corp"],
    "sample_customer_names": ["sales & distribution"],
    "export_sample_suffix": "export",
    "scrap_item_prefixes": ["SCP"],
    "marketing_item_prefixes": ["MKT"],
}


def _make_raw_row(**overrides):
    row = {
        "Document Type": "A/R Invoice",
        "Party Code": "C001",
        "Party Name": "Customer One",
        "Branch": "Branch A",
        "Invoice No": "INV-001",
        "Invoice Date": "2026-04-01",
        "Code": "ITEM-1",
        "Family": "Suture",
        "HSNcode": "9018",
        "Serial/Batch No.": "B001",
        "Quantity": 2,
        "UOM": "NOS",
        "Amount": 100,
        "CGSTAmt": 9,
        "CGSTRate": 9,
        "SGSTAmt": 9,
        "SGSTRate": 9,
        "IGSTAmt": 0,
        "IGSTRate": 0,
        "Total Amount": 118,
        "Division": "Medical",
        "AR Credit Memo No & dt": None,
        "PARTY ORDER NO": "PO-1",
        "SO No": "SO-1",
        "SO Date": "2026-03-30",
        "PI NO": "PI-1",
        "PI Date": "2026-03-30",
    }
    row.update(overrides)
    return row


def _insert_run(db_path: Path, rows: list[dict], from_dt=date(2026, 4, 1), to_dt=date(2026, 12, 31)) -> str:
    cols = list(rows[0].keys())
    with SalesDatabase(db_path) as db:
        run_id = db.begin_run("Test", from_dt, to_dt, cols)
        db.insert_rows(run_id, 1, cols, [tuple(r[c] for c in cols) for r in rows])
        db.finish_run(run_id, "COMPLETED")
    return run_id


class CleanerIntegrationTests(unittest.TestCase):
    def test_cleaner_populates_cleaned_rows_dates_and_export(self):
        raw = _make_raw_row(
            **{
                "Invoice No": "EXP-001",
                "Invoice Date": "2026-04-01",
                "CGSTAmt": 0,
                "CGSTRate": 9,
                "SGSTAmt": 0,
                "SGSTRate": 9,
                "IGSTAmt": 18,
                "IGSTRate": 18,
            }
        )
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            run_id = _insert_run(db_path, [raw])

            result = clean_database_runs(db_path, [run_id], batch_size=1, cleaner_rules=TEST_RULES)
            self.assertEqual(result["cleaned_rows"], 1)
            with SalesDatabase(db_path) as db:
                cleaned = json.loads(
                    db.connection.execute(
                        "SELECT row_json FROM cleaned_sales_rows WHERE run_id=?", (run_id,)
                    ).fetchone()[0]
                )
                self.assertEqual(cleaned["Sale Type"], "Export")
                self.assertEqual(cleaned["Sale Classification"], "Commercial Sale")
                self.assertEqual(cleaned["Invoice Date"], "2026-04-01T00:00:00")
                self.assertEqual(cleaned["Invoice Month"], "Apr-2026")
                self.assertEqual(cleaned["CGSTRate"], 0.0)
                self.assertEqual(cleaned["SGSTRate"], 0.0)
                self.assertEqual(cleaned["Total GST Rate"], 18.0)
                self.assertEqual(db.get_export_customer_codes(), {"C001"})
                party_row = db.connection.execute(
                    "SELECT party_code, party_name FROM export_customers WHERE party_code='C001'"
                ).fetchone()
                self.assertEqual(party_row, ("C001", "Customer One"))

            output = Path(tmp) / "cleaned.xlsx"
            _, count = export_runs_to_excel(db_path, [run_id], output, "CLEANED", 10)
            self.assertEqual(count, 1)
            wb = load_workbook(output, read_only=True, data_only=True)
            try:
                values = list(wb["Cleaned Sales"].values)
                self.assertIn("Sale Type", values[0])
            finally:
                wb.close()

    def test_mixed_iso_and_dmy_dates_parsed_without_swap_or_nat(self):
        import pandas as pd

        rows = [
            _make_raw_row(**{"Invoice No": "INV-1", "Invoice Date": "2026-04-01"}),
            _make_raw_row(**{"Invoice No": "INV-2", "Invoice Date": "2026-01-02"}),
            _make_raw_row(**{"Invoice No": "INV-3", "Invoice Date": "2026-12-31"}),
            _make_raw_row(**{"Invoice No": "INV-4", "Invoice Date": "31/12/2026"}),
            _make_raw_row(**{"Invoice No": "INV-5", "Invoice Date": "01/04/2026"}),
        ]
        result = clean_dataframe(pd.DataFrame(rows), rules=TEST_RULES)
        cleaned = result["cleaned_dataframe"]
        self.assertEqual(
            cleaned["Invoice Date"].dt.strftime("%Y-%m-%d").tolist(),
            ["2026-04-01", "2026-01-02", "2026-12-31", "2026-12-31", "2026-04-01"],
        )
        self.assertEqual(
            cleaned["Invoice Month"].tolist(),
            ["Apr-2026", "Jan-2026", "Dec-2026", "Dec-2026", "Apr-2026"],
        )

    def test_formula_like_strings_preserved_without_excel_corruption(self):
        raw = _make_raw_row(**{"Party Name": "=1+1", "Invoice No": "INV-002"})
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            run_id = _insert_run(db_path, [raw])
            clean_database_runs(db_path, [run_id], batch_size=10, cleaner_rules=TEST_RULES)
            with SalesDatabase(db_path) as db:
                cleaned = json.loads(
                    db.connection.execute(
                        "SELECT row_json FROM cleaned_sales_rows WHERE run_id=?", (run_id,)
                    ).fetchone()[0]
                )
            self.assertEqual(cleaned["Party Name"], "=1+1")

    def test_cross_batch_export_inheritance_and_duplicates(self):
        rows = [
            _make_raw_row(
                **{
                    "Document Type": "A/R Credit Memo",
                    "Party Code": "C002",
                    "Party Name": "Export Buyer",
                    "Invoice No": "CM-001",
                    "Code": "ITEM-DUP",
                    "Serial/Batch No.": "B-DUP",
                }
            ),
            _make_raw_row(
                **{
                    "Document Type": "A/R Invoice",
                    "Party Code": "C002",
                    "Party Name": "Export Buyer",
                    "Invoice No": "EXP-999",
                    "Code": "ITEM-2",
                    "Serial/Batch No.": "B-2",
                }
            ),
            _make_raw_row(
                **{
                    "Document Type": "A/R Credit Memo",
                    "Party Code": "C002",
                    "Party Name": "Export Buyer",
                    "Invoice No": "CM-001",
                    "Code": "ITEM-DUP",
                    "Serial/Batch No.": "B-DUP",
                }
            ),
        ]
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            run_id = _insert_run(db_path, rows)
            result = clean_database_runs(db_path, [run_id], batch_size=1, cleaner_rules=TEST_RULES)
            self.assertEqual(result["cleaned_rows"], 3)
            self.assertEqual(result["review_rows"], 2)
            with SalesDatabase(db_path) as db:
                cleaned_rows = [
                    json.loads(r[0])
                    for r in db.connection.execute(
                        "SELECT row_json FROM cleaned_sales_rows WHERE run_id=? ORDER BY source_row_number",
                        (run_id,),
                    ).fetchall()
                ]
                self.assertEqual(cleaned_rows[0]["Sale Type"], "Export")
                self.assertEqual(cleaned_rows[1]["Sale Type"], "Export")
                self.assertEqual(cleaned_rows[2]["Sale Type"], "Export")
                val_rows = db.connection.execute(
                    "SELECT source_row_number, message FROM validation_results WHERE run_id=? ORDER BY source_row_number",
                    (run_id,),
                ).fetchall()
                self.assertEqual([r[0] for r in val_rows], [1, 3])
                self.assertIn("Duplicate invoice/code/batch combination retained", val_rows[0][1])
                self.assertIn("Duplicate invoice/code/batch combination retained", val_rows[1][1])

    def test_export_customers_does_not_overwrite_unrelated_history(self):
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            run1 = _insert_run(
                db_path,
                [_make_raw_row(**{"Party Code": "EXP1", "Party Name": "First Export", "Invoice No": "EXP-1"})],
            )
            run2 = _insert_run(
                db_path,
                [_make_raw_row(**{"Party Code": "DOM1", "Party Name": "Domestic Co", "Invoice No": "INV-1"})],
            )
            clean_database_runs(db_path, [run1], batch_size=10, cleaner_rules=TEST_RULES)
            clean_database_runs(db_path, [run2], batch_size=10, cleaner_rules=TEST_RULES)
            with SalesDatabase(db_path) as db:
                row = db.connection.execute(
                    "SELECT party_code, party_name, source_run_id FROM export_customers WHERE party_code='EXP1'"
                ).fetchone()
                self.assertEqual(row, ("EXP1", "First Export", run1))

    def test_failed_reclean_preserves_previous_cleaned_data(self):
        rows = [
            _make_raw_row(**{"Invoice No": "INV-1"}),
            _make_raw_row(**{"Invoice No": "INV-2"}),
        ]
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            run_id = _insert_run(db_path, rows)
            clean_database_runs(db_path, [run_id], batch_size=1, cleaner_rules=TEST_RULES)

            calls = 0

            def _fail_second_batch(*args, **kwargs):
                nonlocal calls
                calls += 1
                if calls == 2:
                    raise RuntimeError("boom on batch 2")
                return clean_dataframe(*args, **kwargs)

            with patch("src.sqlite_store._import_cleaner_helpers") as mock_helpers:
                from src.cleaner_engine import clean_header, is_export_invoice_no

                mock_helpers.return_value = (_fail_second_batch, clean_header, is_export_invoice_no)
                with self.assertRaisesRegex(RuntimeError, "boom on batch 2"):
                    clean_database_runs(db_path, [run_id], batch_size=1, cleaner_rules=TEST_RULES)

            with SalesDatabase(db_path) as db:
                count = db.connection.execute(
                    "SELECT COUNT(*) FROM cleaned_sales_rows WHERE run_id=?", (run_id,)
                ).fetchone()[0]
                self.assertEqual(count, 2)

    def test_sample_and_interbranch_configurable_rules(self):
        import pandas as pd

        rows = [
            _make_raw_row(**{"Party Name": "Sales & Distribution", "Invoice No": "INV-1"}),
            _make_raw_row(**{"Party Name": "Example Corp Private Limited - Export", "Invoice No": "EXP-3"}),
            _make_raw_row(**{"Party Name": "Example Corp Pvt Ltd - Export", "Invoice No": "EXS-4"}),
            _make_raw_row(**{"Party Name": "Example Corp Private Limited - Branch B", "Invoice No": "INV-5"}),
            _make_raw_row(**{"Party Name": "Example Corp Pte Limited", "Invoice No": "INV-6"}),
        ]
        cleaned = clean_dataframe(pd.DataFrame(rows), rules=TEST_RULES)["cleaned_dataframe"]
        self.assertEqual(
            cleaned["Sale Classification"].tolist(),
            ["Commercial Sale", "Commercial Sale", "Commercial Sale", "Inter-Branch Sale", "Commercial Sale"],
        )
        self.assertEqual(
            cleaned["Sale Nature"].tolist(),
            ["Sample", "Sample", "Sample", "Commercial", "Commercial"],
        )
        self.assertEqual(
            cleaned["Sale Type"].tolist(),
            ["Domestic", "Export", "Export", "Domestic", "Domestic"],
        )

    def test_default_rules_do_not_match_any_company_name(self):
        import pandas as pd

        rows = [_make_raw_row(**{"Party Name": "Example Corp Private Limited - Branch B"})]
        cleaned = clean_dataframe(pd.DataFrame(rows))["cleaned_dataframe"]
        self.assertEqual(cleaned["Sale Classification"].tolist(), ["Commercial Sale"])
        self.assertEqual(cleaned["Sale Nature"].tolist(), ["Commercial"])


if __name__ == "__main__":
    unittest.main()
