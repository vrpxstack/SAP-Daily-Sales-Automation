import sys
import unittest
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from main import prepare_sql


class SQLTemplateTests(unittest.TestCase):
    def test_replaces_all_date_tokens(self):
        example_path = ROOT / "sql" / "Daily_Report_Template.example.sql"
        local_path = ROOT / "sql" / "Daily_Report_Template.sql"
        templates = [example_path] + ([local_path] if local_path.is_file() else [])
        for template_path in templates:
            with self.subTest(template=template_path.name):
                sql = template_path.read_text(encoding="utf-8-sig")
                rendered = prepare_sql(sql, date(2026, 1, 2), date(2026, 1, 3))
                self.assertNotIn("@@FROM_DATE@@", rendered)
                self.assertNotIn("@@TO_DATE@@", rendered)
                self.assertEqual(rendered.count("2026-01-02"), 2)
                self.assertEqual(rendered.count("2026-01-03"), 2)

    def test_rejects_missing_date_tokens(self):
        with self.assertRaises(ValueError):
            prepare_sql("SELECT 1", date(2026, 1, 2), date(2026, 1, 3))


if __name__ == "__main__":
    unittest.main()
