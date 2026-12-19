"""SAP Daily Sales Automation - initial application entry point.

This scaffold deliberately does not embed company SQL, server details, or credentials.
Configure a verified SAP HANA tenant endpoint locally before use.
"""
from __future__ import annotations

import argparse
import json
import logging
import os
from datetime import date, datetime
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parents[1]
CONFIG_PATH = BASE_DIR / "config" / "config.json"
DEFAULT_SQL_PATH = BASE_DIR / "sql" / "Daily_Report_Template.sql"
LOG = logging.getLogger("sap_daily_sales_automation")


def load_config(path: Path = CONFIG_PATH) -> dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(
            f"Local configuration not found: {path}. "
            "Copy config/config.example.json to config/config.json and configure it locally."
        )
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


def validate_dates(from_date: str, to_date: str) -> tuple[date, date]:
    start = date.fromisoformat(from_date)
    end = date.fromisoformat(to_date)
    if start > end:
        raise ValueError("From Date cannot be later than To Date.")
    return start, end


def load_sql(sql_path: Path) -> str:
    if not sql_path.is_file():
        raise FileNotFoundError(
            f"SQL report not found: {sql_path}. Place the approved company SQL "
            "in the local sql folder; do not commit it to the public repository."
        )
    sql = sql_path.read_text(encoding="utf-8-sig").strip()
    if not sql:
        raise ValueError("The SQL report file is empty.")
    return sql


def prepare_sql(sql: str, start: date, end: date) -> str:
    """Replace the report's documented date tokens without changing query logic."""
    prepared = sql.replace("@@FROM_DATE@@", start.isoformat())
    prepared = prepared.replace("@@TO_DATE@@", end.isoformat())
    if "@@FROM_DATE@@" in prepared or "@@TO_DATE@@" in prepared:
        raise ValueError("One or more SQL date placeholders could not be replaced.")
    return prepared


def fetch_hana_dataframe(config: dict[str, Any], sql: str):
    """Execute the supplied report using hdbcli; tenant connection must be verified."""
    try:
        from hdbcli import dbapi
    except ImportError as exc:
        raise RuntimeError("Missing dependency: install hdbcli in the project environment.") from exc

    hana = config.get("hana", {})
    host = hana.get("host")
    port = hana.get("port")
    user = hana.get("user")
    password = os.getenv("HANA_PASSWORD")
    database = hana.get("database") or None

    if not all([host, port, user, password]):
        raise ValueError(
            "HANA host, port, user, and HANA_PASSWORD must be configured locally. "
            "Use a dedicated read-only tenant account, never SYSTEM."
        )

    connect_args = {"address": host, "port": int(port), "user": user, "password": password}
    if database:
        connect_args["databaseName"] = database

    connection = dbapi.connect(**connect_args)
    try:
        cursor = connection.cursor()
        try:
            cursor.execute('SET SCHEMA "AMS_LIVE"')
            cursor.execute(sql)
            rows = cursor.fetchall()
            columns = [item[0] for item in cursor.description]
        finally:
            cursor.close()
    finally:
        connection.close()

    import pandas as pd
    return pd.DataFrame(rows, columns=columns)


def export_raw(dataframe, output_dir: Path, start: date, end: date) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    destination = output_dir / f"SAP_Sales_Raw_{start:%Y%m%d}_{end:%Y%m%d}_{stamp}.xlsx"
    dataframe.to_excel(destination, index=False)
    return destination


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract SAP B1 daily sales data from SAP HANA.")
    parser.add_argument("--from-date", help="Start date in YYYY-MM-DD format")
    parser.add_argument("--to-date", help="End date in YYYY-MM-DD format")
    parser.add_argument("--sql", default=str(DEFAULT_SQL_PATH), help="Path to the local SQL report")
    args = parser.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    try:
        from_text = args.from_date or input("From Date (YYYY-MM-DD): ").strip()
        to_text = args.to_date or input("To Date (YYYY-MM-DD): ").strip()
        start, end = validate_dates(from_text, to_text)
        config = load_config()
        sql = prepare_sql(load_sql(Path(args.sql)), start, end)
        LOG.info("Connecting to SAP HANA and executing the approved report...")
        dataframe = fetch_hana_dataframe(config, sql)
        output = BASE_DIR / config.get("output", {}).get("raw_directory", "output/Raw")
        raw_file = export_raw(dataframe, output, start, end)
        LOG.info("Extracted %s rows to %s", len(dataframe), raw_file)
        LOG.info("Cleaner integration is the next implementation step.")
        return 0
    except Exception as exc:
        LOG.exception("Automation failed: %s", exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
