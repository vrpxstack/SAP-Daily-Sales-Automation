# SAP Daily Sales Automation v0.2.4

Windows desktop application for extracting SAP HANA sales-report data, retaining RAW results in SQLite, running the existing SAP Sales Cleaner v7 rules, and exporting RAW or CLEANED Excel workbooks on demand.

## Features

- SAP HANA date-range extraction using the configured SQL report.
- Streaming extraction and SQLite inserts in batches (25,000 rows by default).
- Separate RAW and CLEANED datasets; cleaning does not modify RAW rows.
- Cleaner validation output and a persistent export-customer master.
- Date-range Excel export from data already stored in SQLite (no HANA query is run during export).
- Excel date fields displayed as `DD-MM-YYYY`.
- GUI tab for viewing and changing the active SQLite database file.

## Requirements

- Windows
- Python version compatible with the installed SAP HANA Client and the packages in `requirements.txt`
- SAP HANA Client / `hdbcli` for live HANA extraction
- Network access to the SAP HANA server for extraction (the application can still work with an existing local SQLite database when HANA is unavailable)

## Installation and first run

1. Extract the project ZIP into a working folder.
2. Open Command Prompt in the extracted project folder.
3. Install Python dependencies:

   ```powershell
   py -m pip install -r requirements.txt
   ```

4. Copy `config/config.example.json` to `config/config.json` and review the HANA, report, database and output settings.
5. Create `password.env` in the project root and set the password environment variable named in the configuration (default: `HANA_PASSWORD`). Do not commit or share this file.
6. Launch the application using:

   ```powershell
   run_app.bat
   ```

   Alternatively, run `py src/main.py` from the project root.

The first database connection creates the configured SQLite file and its schema automatically. The default path is `database/sap_daily_sales.sqlite3` relative to the project root.

## Configuration

The example configuration is `config/config.example.json` (using placeholders — copy it to `config/config.json` before filling in real server details). Important settings:

| Setting | Purpose | Default |
|---|---|---|
| `hana.host` | SAP HANA host | `<hana-host>` |
| `hana.port` | SAP HANA SQL port | `30015` |
| `hana.user` | Read-only SAP HANA user | `<read-only-user>` |
| `hana.schema` | SAP HANA schema | `<hana-schema>` |
| `hana.connect_timeout` | Connection timeout in seconds (passed as `connectTimeout` in ms) | `30` |
| `hana.password_env_file` | Password file path relative to project root (must stay inside project root) | `password.env` |
| `hana.password_env_variable` | Variable containing the password | `HANA_PASSWORD` |
| `report.sql_file` | SQL report file | `sql/Daily_Report_Template.example.sql` |
| `database.path` | SQLite database file path; absolute or project-root-relative | `database/sap_daily_sales.sqlite3` |
| `database.batch_size` | Extraction/cleaning/export batch size (must be `>= 1`) | `25000` |
| `cleaner.export_invoice_prefixes` | Invoice number prefixes classified as `Export` | `["EXP-"]` |
| `cleaner.interbranch_company_prefixes` | Company name prefixes classified as `Inter-Branch Sale` (excluding export-sample suffix) | `["Example Corp"]` |
| `cleaner.sample_customer_names` | Customer names classified as `Sample` (case-insensitive) | `["sales & distribution"]` |
| `cleaner.export_sample_suffix` | Suffix identifying export-sample entities excluded from `Inter-Branch Sale` | `"export"` |
| `cleaner.scrap_item_prefixes` | Item code prefixes classified as `Scrap Sales` | `["SCP"]` |
| `cleaner.marketing_item_prefixes` | Item code prefixes classified as `Marketing` | `["MKT"]` |

Copy `sql/Daily_Report_Template.example.sql` to `sql/Daily_Report_Template.sql` (gitignored) to customize your SAP schema, debit-note series, and custom UDF fields. Credentials are read from `password.env` via `dotenv_values()` without mutating process-wide environment variables. Keep personal credentials and organisation-specific cleaner rules in local `config/config.json` and `password.env`; never commit them.

`test_hana_connection.py` reads defaults from `config/config.json` (or prompts interactively if absent) and exits with code `1` on failure.

## Database location management

Open the **Database Location** tab in the GUI to view or change the active SQLite file.

1. Click **Browse...** and select a destination ending in `.sqlite`, `.sqlite3` or `.db` (or enter the path directly).
2. Click **Save Database Location**.
3. If the destination does not exist and the current database exists, confirm the copy. The application copies on a background thread using SQLite's online backup API to a temporary file, atomically replaces the destination on success, and keeps the original database unchanged.
4. If the destination already exists, confirm whether to switch to that existing database. The current database is not copied over it, and the two databases are not merged.
5. The selected absolute path is saved atomically in `config/config.json` and is used on subsequent launches.

Do not change the database location while an extraction, cleaning or export operation is running. Close other instances of the application before switching. For reliability, use a local disk rather than a network share or cloud-synchronised folder for the live SQLite database. Back up the database file when the application is closed, or use SQLite's backup API; do not copy only the main `.sqlite3` file while WAL activity is in progress.

## Workflow

### 1. Extract SAP data

1. Open the **SAP Extraction** tab.
2. Select the report date range and start extraction.
3. The application streams HANA results and inserts rows into SQLite in configured batches.
4. A record is created in `extraction_runs` for the extraction attempt. Successful result rows are stored in `raw_sales_rows` and associated with the run ID.

RAW rows are retained separately from cleaner output. Do not manually edit the SQLite database while the application is running.

### 2. Run the cleaner

1. Complete one or more SAP extractions.
2. Open **Excel Export** and select the date range. In this release, this selection identifies completed extraction runs whose requested extraction periods overlap the selected dates; it does not filter individual SAP documents by their own document date.
3. Click **Run Cleaner for Selected Dates** and confirm.
4. The integrated SAP Sales Cleaner v7 processes RAW rows directly in memory (via `clean_dataframe()`; no temporary Excel round-trip) in configured batches (25,000 rows by default).
5. Each run is staged in SQLite `TEMP` tables and validated for cross-batch A/R Credit Memo `Export` inheritance and cross-batch duplicate invoice/code/batch keys before swapping into `cleaned_sales_rows`, `validation_results`, and `export_customers` in a single atomic transaction.

Key cleaner behaviour:

- Cleaning does not modify RAW rows. If cleaning fails mid-run, the previous cleaned output and validation results for that run remain intact.
- `export_customers` stores `party_name` and is updated only for export rows seen in the current run (unrelated historical customers are not overwritten).
- ISO dates (`YYYY-MM-DD[...]`) are parsed strictly as year-month-day; non-ISO strings (such as `DD/MM/YYYY` from Excel/CSV imports) are parsed day-first.
- Classification rules (`export_invoice_prefixes`, `interbranch_company_prefixes`, `sample_customer_names`, `export_sample_suffix`, `scrap_item_prefixes`, `marketing_item_prefixes`) are loaded from the `cleaner` section of `config/config.json`, keeping organisation-specific names out of source control. Both `Pvt Ltd` / `Pvt. Ltd.` and `Private Limited` variants are supported; entities matching `<company prefix> <entity> - <export_sample_suffix>` classify as `Commercial Sale` + `Sample` (excluded from `Inter-Branch Sale`).
- Standalone Excel/CSV/Unicode text cleaning remains available directly through `src/cleaner_engine.py` (`run_cleaner`).

### 3. Export Excel

1. Open **Excel Export**.
2. Select the from/to dates and choose `RAW` or `CLEANED`.
3. For CLEANED export, run the cleaner first for the relevant extraction runs.
4. Click **Export to Excel** and choose the output file location when prompted.

Exports run on a background thread from SQLite and do not reconnect to SAP HANA. Before writing, the exporter verifies every selected run is `COMPLETED` and enforces Excel's `1,048,575`-data-row worksheet limit. RAW exports union columns across selected runs in first-seen order. Date-like fields are exported as Excel date values formatted `DD-MM-YYYY`, and strings starting with `=` are written explicitly as text (`data_type = "s"`) to prevent Excel formula injection. The GUI uses a shared progress bar and status line visible across all tabs, and writes rotating logs to `logs/app.log`.

### 4. Headless / scheduled execution

`src/run_scheduled.py` invokes `config.run_pipeline()` for the previous calendar day, extracting into SQLite and running the cleaner automatically while logging to `logs/scheduled.log`. Windows Task Scheduler registration is not automated yet.

## Project modules

| Module | Role |
|---|---|
| `src/config.py` | Headless config loading, atomic config writes, `batch_size` validation, SQL loading/date substitution, and `run_pipeline()` |
| `src/hana_connector.py` | SAP HANA connection management (`connectTimeout`, `dotenv_values()`), schema validation, and streaming query execution |
| `src/sqlite_store.py` | SQLite schema, immutable RAW storage, atomic TEMP-staged cleaning, cross-batch checks, `export_customers` maintenance, and streaming Excel export |
| `src/cleaner_engine.py` | SAP Sales Cleaner v7 transformation/validation (`clean_dataframe()` for SQLite and `run_cleaner()` for standalone files) |
| `src/main.py` | Tkinter desktop GUI with background workers, shared status bar, and rotating file logging |
| `src/run_scheduled.py` | Headless daily extraction + cleaning entry point |

## SQLite schema

The application initializes the following tables (schema version currently recorded as `1` in `schema_metadata`).

| Table | Columns | Purpose |
|---|---|---|
| `schema_metadata` | `key` (TEXT, PK), `value` (TEXT, NOT NULL) | Stores schema metadata/version. |
| `extraction_runs` | `run_id` (TEXT, PK), `report_name`, `from_date`, `to_date`, `started_at`, `completed_at`, `status`, `row_count`, `source_columns_json`, `error_text` | One record per extraction attempt, including period, status, row count and source-column list. |
| `raw_sales_rows` | `id` (INTEGER, PK), `run_id` (FK), `source_row_number`, `row_json`, `row_hash` | Original HANA rows serialized as JSON, with source order and row hash. Unique constraint on `(run_id, source_row_number)`. |
| `cleaned_sales_rows` | `id` (INTEGER, PK), `run_id` (FK), `source_row_number`, `row_json`, `row_hash` | Cleaner output serialized as JSON and linked to its source run/row. Unique constraint on `(run_id, source_row_number)`. |
| `validation_results` | `id` (INTEGER, PK), `run_id` (FK), `source_row_number`, `severity`, `field_name`, `message`, `details_json` | Cleaner validation findings and related details. |
| `export_customers` | `party_code` (TEXT, PK), `party_name`, `first_seen_date`, `last_seen_date`, `source_run_id` (FK) | Persistent customer master used by cleaner classification logic. |
| `cancellation_adjustments` | `id` (INTEGER, PK), `source_run_id` (FK), `document_type`, `document_number`, `document_date`, `adjustment_type`, `detected_at`, `details_json` | Schema foundation for cancellation adjustment records; full cancellation reconciliation workflow is not implemented in this release. |

Foreign-key relationships: `raw_sales_rows.run_id`, `cleaned_sales_rows.run_id`, `validation_results.run_id`, `cancellation_adjustments.source_run_id`, and `export_customers.source_run_id` reference `extraction_runs.run_id`.

Indexes created by the application:

- `idx_raw_sales_run` on `raw_sales_rows(run_id, id)`
- `idx_cleaned_sales_run` on `cleaned_sales_rows(run_id, id)`
- `idx_validation_run` on `validation_results(run_id, source_row_number)`
- `idx_runs_dates` on `extraction_runs(from_date, to_date, status)`

RAW and CLEANED row content is stored in JSON payloads rather than a fixed SQL column for every SAP report field. The `row_hash` is calculated for each serialized row. SQLite is configured with foreign-key enforcement, WAL journal mode, `synchronous=NORMAL` and a 60-second busy timeout. Opening an already-initialized database skips rewriting `schema_metadata` when `schema_version` already matches, avoiding unnecessary write transactions on read-only operations.

## Current scope and known limitations

- The export date selector resolves completed extraction runs by overlap of extraction periods. It does not yet filter records by each row's SAP document date.
- The consolidated financial-year dataset and historical cancellation detection/adjustment workflow are not implemented yet. `cancellation_adjustments` is currently a schema foundation.
- The scheduler entry point (`src/run_scheduled.py`) runs headless extraction and cleaning for the previous day into SQLite; Windows Task Scheduler installation/management is not automated yet.
- The database location tab switches to an existing database without merging it. Confirm the selected database is the one you intend to use.
- No business SQL changes are made by this release; the supplied SQL template and current HANA connection behaviour are retained.

## Tests

Run the project unit tests (20 tests covering cleaner rules, ISO/DMY date parsing, cross-batch export inheritance and duplicates, atomic re-clean rollback, SQLite exports, formula protection, config helpers, SQL date substitution, `run_scheduled.py` importability, and mocked `HanaConnector` validation) from the project root:

```powershell
py -m unittest discover -s tests -v
```

Live SAP HANA connectivity tests require the HANA Client package, valid local credentials and access to the company LAN. They cannot be fully validated in an offline development environment.

## Security and backup

Do not commit or share:

- `config/config.json`
- `password.env`
- SQLite database files (`*.sqlite`, `*.sqlite3`, `*.db`)
- Actual SAP exports or generated business workbooks

The project `.gitignore` excludes local credentials, database files, generated Excel/CSV files and logs. Store database backups in an access-controlled location because the database contains business and customer information.
