from __future__ import annotations

import logging
import re
from pathlib import Path
from typing import Any

from dotenv import dotenv_values
from hdbcli import dbapi

logger = logging.getLogger(__name__)

_SCHEMA_NAME_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
_LEADING_COMMENTS_AND_SCHEMA_RE = re.compile(
    r'^(?:\s*(?:--[^\n]*\n|/\*.*?\*/))*\s*SET\s+SCHEMA\s+"[^"]+"\s*;',
    flags=re.IGNORECASE | re.DOTALL,
)


class HanaConnectionError(RuntimeError):
    """Raised when SAP HANA connection or configuration fails."""


class HanaConnector:

    def __init__(
        self,
        config: dict[str, Any],
        project_root: Path | None = None,
    ):
        self.config = config
        self.project_root = (
            project_root.resolve()
            if project_root
            else Path(__file__).resolve().parent.parent
        )
        self.hana_config = config.get("hana", {})
        if not self.hana_config:
            raise HanaConnectionError("Missing 'hana' configuration.")

        self.connection = None
        self.host = self.hana_config.get("host")
        self.port = self.hana_config.get("port")
        self.user = self.hana_config.get("user")
        self.schema = self.hana_config.get("schema")
        self.connect_timeout = self.hana_config.get("connect_timeout", 30)
        self.password_env_file = self.hana_config.get("password_env_file", "password.env")
        self.password_env_variable = self.hana_config.get("password_env_variable", "HANA_PASSWORD")

        self._validate_config()
        self._load_password()

    def _validate_config(self):
        required = {
            "host": self.host,
            "port": self.port,
            "user": self.user,
            "schema": self.schema,
        }
        missing = [
            key for key, value in required.items()
            if value is None or str(value).strip() == ""
        ]
        if missing:
            raise HanaConnectionError("Missing HANA configuration: " + ", ".join(missing))

        try:
            self.port = int(self.port)
        except (TypeError, ValueError) as exc:
            raise HanaConnectionError("HANA port must be a valid integer.") from exc
        if not 1 <= self.port <= 65535:
            raise HanaConnectionError("HANA port must be between 1 and 65535.")

        if not isinstance(self.schema, str) or not _SCHEMA_NAME_RE.fullmatch(self.schema):
            raise HanaConnectionError("Invalid HANA schema name.")

        try:
            self.connect_timeout = float(self.connect_timeout)
        except (TypeError, ValueError) as exc:
            raise HanaConnectionError("HANA connect_timeout must be a positive number of seconds.") from exc
        if self.connect_timeout <= 0:
            raise HanaConnectionError("HANA connect_timeout must be greater than 0.")

    def _load_password(self):
        env_path = (self.project_root / self.password_env_file).resolve()
        try:
            env_path.relative_to(self.project_root)
        except ValueError as exc:
            raise HanaConnectionError(
                "Password environment file must be inside the project folder."
            ) from exc

        if not env_path.is_file():
            raise HanaConnectionError(f"Password file not found: {env_path.name}")

        values = dotenv_values(env_path)
        password = values.get(self.password_env_variable)
        if not password:
            raise HanaConnectionError(
                f"Variable '{self.password_env_variable}' was not found or is empty in {env_path.name}."
            )
        self.password = password

    def connect(self):
        if self.connection is not None:
            return self.connection
        try:
            self.connection = dbapi.connect(
                address=self.host,
                port=self.port,
                user=self.user,
                password=self.password,
                connectTimeout=int(self.connect_timeout * 1000),
            )
            logger.info("Connected to SAP HANA at %s:%s as %s.", self.host, self.port, self.user)
            return self.connection
        except Exception as exc:
            self.connection = None
            logger.exception("SAP HANA connection failed.")
            raise HanaConnectionError(f"Unable to connect to SAP HANA: {exc}") from exc

    def _set_schema_on_cursor(self, cursor):
        cursor.execute(f'SET SCHEMA "{self.schema}"')
        logger.info("HANA schema set to %s.", self.schema)

    def _prepare_sql(self, sql: str) -> str:
        if not sql or not sql.strip():
            raise ValueError("SQL query cannot be empty.")
        sql_to_execute = _LEADING_COMMENTS_AND_SCHEMA_RE.sub("", sql, count=1).strip()
        if sql_to_execute.endswith(";"):
            sql_to_execute = sql_to_execute[:-1].strip()
        if not sql_to_execute:
            raise ValueError("SQL query is empty after schema removal.")
        return sql_to_execute

    def set_schema(self):
        connection = self.connect()
        cursor = connection.cursor()
        try:
            self._set_schema_on_cursor(cursor)
        except Exception as exc:
            raise HanaConnectionError(f"Unable to set HANA schema to '{self.schema}': {exc}") from exc
        finally:
            cursor.close()

    def test_connection(self):
        connection = self.connect()
        cursor = connection.cursor()
        try:
            cursor.execute("SELECT CURRENT_USER, CURRENT_SCHEMA FROM DUMMY")
            row = cursor.fetchone()
            result = {
                "connected": True,
                "authenticated_user": row[0],
                "current_schema": row[1],
                "configured_schema": self.schema,
                "schema_set": False,
            }
            self._set_schema_on_cursor(cursor)
            cursor.execute("SELECT CURRENT_USER, CURRENT_SCHEMA FROM DUMMY")
            row = cursor.fetchone()
            result["authenticated_user"] = row[0]
            result["current_schema"] = row[1]
            result["schema_set"] = str(row[1]).upper() == self.schema.upper()
            logger.info("SAP HANA connection test completed.")
            return result
        except Exception as exc:
            raise HanaConnectionError(f"SAP HANA connection test failed: {exc}") from exc
        finally:
            cursor.close()

    def stream_query(self, sql: str, batch_size: int = 25000):
        """Execute one report query and yield (columns, None) then (None, row_batch)."""
        if batch_size < 1:
            raise ValueError("batch_size must be at least 1.")
        sql_to_execute = self._prepare_sql(sql)
        connection = self.connect()
        cursor = connection.cursor()
        try:
            self._set_schema_on_cursor(cursor)
            cursor.execute(sql_to_execute)
            if not cursor.description:
                raise HanaConnectionError("The SQL query did not return a result set.")
            columns = [item[0] for item in cursor.description]
            yield columns, None
            while True:
                rows = cursor.fetchmany(batch_size)
                if not rows:
                    break
                yield None, rows
        except Exception as exc:
            logger.exception("SAP HANA streamed report query failed.")
            raise HanaConnectionError(f"SAP HANA report query execution failed: {exc}") from exc
        finally:
            cursor.close()

    def fetch_cancelled_doc_entries(self, obj_type_doc_entries: dict[int, set[int]]) -> set[tuple[int, int]]:
        """Query SAP HANA for DocEntry IDs explicitly marked CANCELED = 'Y'."""
        table_map = {13: "OINV", 14: "ORIN"}
        confirmed: set[tuple[int, int]] = set()
        connection = self.connect()
        cursor = connection.cursor()
        try:
            self._set_schema_on_cursor(cursor)
            for obj_type, doc_entries in obj_type_doc_entries.items():
                table = table_map.get(obj_type)
                if not table or not doc_entries:
                    continue
                entries = sorted(int(entry) for entry in doc_entries)
                for offset in range(0, len(entries), 500):
                    chunk = entries[offset : offset + 500]
                    placeholders = ",".join("?" for _ in chunk)
                    cursor.execute(
                        f'SELECT "DocEntry" FROM {table} WHERE "CANCELED" = \'Y\' AND "DocEntry" IN ({placeholders})',
                        tuple(chunk),
                    )
                    for (doc_entry,) in cursor.fetchall():
                        confirmed.add((obj_type, int(doc_entry)))
            return confirmed
        except Exception as exc:
            logger.exception("SAP HANA cancellation verification query failed.")
            raise HanaConnectionError(f"SAP HANA cancellation check failed: {exc}") from exc
        finally:
            cursor.close()

    def close(self):
        if self.connection is not None:
            try:
                self.connection.close()
                logger.info("SAP HANA connection closed.")
            except Exception:
                logger.warning("Error while closing HANA connection.")
            finally:
                self.connection = None

    def __enter__(self):
        self.connect()
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        self.close()
        return False
