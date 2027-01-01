import os
import sys
import tempfile
import types
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import MagicMock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from config import get_batch_size, load_config, prepare_sql, save_config


class ConfigTests(unittest.TestCase):
    def test_save_and_load_config_atomically(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg_file = Path(tmp) / "config.json"
            payload = {"database": {"path": "database/test.sqlite3", "batch_size": 1000}}
            save_config(payload, cfg_file)
            self.assertEqual(load_config(cfg_file), payload)
            self.assertEqual(list(Path(tmp).glob("*.tmp")), [])

    def test_get_batch_size_validates_positive_int(self):
        self.assertEqual(get_batch_size({}), 25000)
        self.assertEqual(get_batch_size({"database": {"batch_size": "500"}}), 500)
        for bad in (0, -5, "abc", None):
            with self.assertRaises(ValueError):
                get_batch_size({"database": {"batch_size": bad}})

    def test_prepare_sql_requires_date_objects(self):
        with self.assertRaises(TypeError):
            prepare_sql("SELECT '@@FROM_DATE@@' '@@TO_DATE@@'", "2026-01-01", "2026-01-02")


class HanaConnectorTests(unittest.TestCase):
    def _import_connector(self, fake_dotenv_values=None, fake_connect=None):
        fake_hdbcli = types.ModuleType("hdbcli")
        fake_dbapi = types.SimpleNamespace(connect=fake_connect or MagicMock())
        fake_hdbcli.dbapi = fake_dbapi
        fake_dotenv = types.ModuleType("dotenv")
        fake_dotenv.dotenv_values = fake_dotenv_values or (lambda _path: {"HANA_PASSWORD": "secret"})
        sys.modules.pop("hana_connector", None)
        with patch.dict(sys.modules, {"hdbcli": fake_hdbcli, "dotenv": fake_dotenv}):
            import hana_connector
            return hana_connector, fake_dbapi

    def test_validation_password_env_isolation_and_timeout(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "password.env").write_text("HANA_PASSWORD=secret\nCUSTOM_FLAG=bad\n", encoding="utf-8")
            fake_connect = MagicMock(return_value=MagicMock())
            mod, _ = self._import_connector(
                fake_dotenv_values=lambda _p: {"HANA_PASSWORD": "secret", "CUSTOM_FLAG": "bad"},
                fake_connect=fake_connect,
            )
            cfg = {
                "hana": {
                    "host": "hana.example",
                    "port": 30015,
                    "user": "RO_USER",
                    "schema": "MY_SCHEMA",
                    "connect_timeout": 12,
                }
            }
            os.environ.pop("CUSTOM_FLAG", None)
            connector = mod.HanaConnector(cfg, project_root=root)
            self.assertNotIn("CUSTOM_FLAG", os.environ)
            connector.connect()
            fake_connect.assert_called_once_with(
                address="hana.example",
                port=30015,
                user="RO_USER",
                password="secret",
                connectTimeout=12000,
            )

            with self.assertRaises(mod.HanaConnectionError):
                mod.HanaConnector(
                    {"hana": {**cfg["hana"], "password_env_file": str(root.parent / "outside.env")}},
                    project_root=root,
                )
            with self.assertRaises(mod.HanaConnectionError):
                mod.HanaConnector({"hana": {**cfg["hana"], "schema": 123}}, project_root=root)
            with self.assertRaises(mod.HanaConnectionError):
                mod.HanaConnector({"hana": {**cfg["hana"], "connect_timeout": 0}}, project_root=root)

            cleaned_sql = connector._prepare_sql('-- comment\nSET SCHEMA "MY_SCHEMA";\nSELECT 1;')
            self.assertEqual(cleaned_sql, "SELECT 1")

    def test_run_scheduled_imports_cleanly(self):
        import run_scheduled
        self.assertTrue(callable(run_scheduled.main))


if __name__ == "__main__":
    unittest.main()
