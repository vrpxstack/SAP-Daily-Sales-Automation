"""Unit tests for shared_cleaner_rules.json loading and fallback in SDSA."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from config import SHARED_RULES_FILENAME, get_cleaner_rules


class SharedRulesLoaderTests(unittest.TestCase):
    def test_falls_back_to_config_when_shared_file_absent(self):
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            cfg = {"cleaner": {"export_invoice_prefixes": ["CFG-"]}}
            rules = get_cleaner_rules(cfg, db_path=db_path)
            self.assertEqual(rules["export_invoice_prefixes"], ["CFG-"])

    def test_shared_file_overrides_config_and_validates(self):
        with tempfile.TemporaryDirectory() as tmp:
            db_path = Path(tmp) / "sales.sqlite3"
            rules_path = Path(tmp) / SHARED_RULES_FILENAME
            rules_path.write_text(json.dumps({
                "export_invoice_prefixes": ["SHD-"],
                "interbranch_company_prefixes": ["Acme"],
                "sample_customer_names": ["Sample Clinic"],
                "export_sample_suffix": "export",
                "scrap_item_prefixes": ["SCP"],
                "marketing_item_prefixes": ["MKT"],
            }), encoding="utf-8")

            rules = get_cleaner_rules({"cleaner": {"export_invoice_prefixes": ["CFG-"]}}, db_path=db_path)
            self.assertEqual(rules["export_invoice_prefixes"], ["SHD-"])

            rules_path.write_text("{not valid json", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "Invalid JSON"):
                get_cleaner_rules({}, db_path=db_path)

            rules_path.write_text(json.dumps({"export_invoice_prefixes": "SHD-"}), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "list of strings"):
                get_cleaner_rules({}, db_path=db_path)


if __name__ == "__main__":
    unittest.main()
