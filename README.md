# SAP Daily Sales Automation v0.2.6

Windows desktop application for extracting SAP HANA sales-report data and additional SQL queries, retaining RAW results in SQLite, running the existing SAP Sales Cleaner v7 rules, maintaining a consolidated typed `cleaned_sales_current` table shared with **Trade Intelligence**, and exporting Excel workbooks or CSV files on demand.

## Features

- SAP HANA date-range extraction using the configured primary sales SQL report plus any additional `.sql` queries placed in `sql/`.
- Selectable checklist in the GUI to run one or multiple SQL queries sequentially, with per-query `Daily` schedule toggles.
- Streaming extraction and SQLite inserts in batches (25,000 rows by default).
- Separate RAW and CLEANED datasets for Item-wise Sales; non-sales SQL reports store RAW history in SQLite without affecting `cleaned_sales_current` or Trade Intelligence.
- Cleaner validation output and a persistent export-customer master.
- On-demand Excel (`.xlsx`) or CSV (`.csv`) export from SQLite by report and date range (no HANA query is run during export, and no files are created until exported).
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
| `report.sql_file` | Primary Item-wise Sales SQL report file | `sql/Daily_Report_Template.example.sql` |
| `report.sql_directory` | Directory scanned for date-filtered `*.sql` queries (`*.example.sql` skipped) | `sql` |
| `report.no_date_sql_directory` | Subfolder for queries that intentionally have no date filter (e.g., stock or open orders) | `sql/no_date` |
| `report.disabled_in_schedule` | List of report keys/filenames excluded from `src/run_scheduled.py` | `[]` |
| `database.path` | SQLite database file path; absolute or project-root-relative | `database/sap_daily_sales.sqlite3` |
| `database.batch_size` | Extraction/cleaning/export batch size (must be `>= 1`) | `25000` |
| `reconciliation.fy_start_month` | First month of financial year (`4` = April–March) | `4` |
| `reconciliation.max_unverified_cancellation_pct` | Max % of active FY rows that may be cancelled by snapshot-diff without HANA verification | `10` |
| `reconciliation.backup_before_migration` | Automatically create and integrity-check an online backup before schema upgrades | `true` |
| `reconciliation.backup_directory` | Directory for pre-migration SQLite backups | `database/backups` |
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

1. Place additional date-filtered `.sql` queries directly inside `sql/` (files ending in `.example.sql` and unlisted subfolders are ignored).
2. For queries that intentionally do **not** filter by date (such as current stock or open orders), place the `.sql` file inside `sql/no_date/`.
3. Open the **SAP Extraction** tab (click **Refresh sql/** if you added files while the app was open).
4. Select the report date range, tick the queries to run, and optionally toggle **Daily** on each row to include/exclude it from the scheduled job.
5. Click **Run Selected Reports**. Selected queries run one by one, streaming HANA results into SQLite in configured batches.
6. A record is created in `extraction_runs` per report, with RAW payloads stored in `raw_payloads` / `extraction_run_lines`. Only the primary Item-wise Sales report updates `sales_documents_current`.

- **Required date filter for `sql/*.sql`**: Both `@@FROM_DATE@@` and `@@TO_DATE@@` placeholders are **required** for all queries placed directly in `sql/` so no query can accidentally export an entire table without a date range. Only queries placed in `sql/no_date/` are permitted to run without date placeholders (if placeholders are present there, they are still substituted). Example filter:

  ```sql
  WHERE T0."DocDate" >= TO_DATE('@@FROM_DATE@@', 'YYYY-MM-DD')
    AND T0."DocDate" <= TO_DATE('@@TO_DATE@@', 'YYYY-MM-DD')
  ```

RAW rows are retained separately from cleaner output. Do not manually edit the SQLite database while the application is running.

### 2. Run the cleaner

1. Complete one or more SAP extractions.
2. Open **Data Export**, select the primary sales report and date range. In this release, this selection identifies completed extraction runs whose requested extraction periods overlap the selected dates; it does not filter individual SAP documents by their own document date.
3. Click **Run Cleaner for Selected Dates** and confirm.
4. The integrated SAP Sales Cleaner v7 processes RAW rows directly in memory (via `clean_dataframe()`; no temporary Excel round-trip) in configured batches (25,000 rows by default).
5. Each run is staged in SQLite `TEMP` tables and validated for cross-batch A/R Credit Memo `Export` inheritance and cross-batch duplicate invoice/code/batch keys before swapping into `cleaned_sales_rows`, `validation_results`, and `export_customers` in a single atomic transaction.

Key cleaner behaviour:

- Cleaning does not modify RAW rows. If cleaning fails mid-run, the previous cleaned output and validation results for that run remain intact.
- `export_customers` stores `party_name` and is updated only for export rows seen in the current run (unrelated historical customers are not overwritten).
- ISO dates (`YYYY-MM-DD[...]`) are parsed strictly as year-month-day; non-ISO strings (such as `DD/MM/YYYY` from Excel/CSV imports) are parsed day-first.
- Classification rules (`export_invoice_prefixes`, `interbranch_company_prefixes`, `sample_customer_names`, `export_sample_suffix`, `scrap_item_prefixes`, `marketing_item_prefixes`) are loaded from the `cleaner` section of `config/config.json`, keeping organisation-specific names out of source control. Both `Pvt Ltd` / `Pvt. Ltd.` and `Private Limited` variants are supported; entities matching `<company prefix> <entity> - <export_sample_suffix>` classify as `Commercial Sale` + `Sample` (excluded from `Inter-Branch Sale`).
- Standalone Excel/CSV/Unicode text cleaning remains available directly through `src/cleaner_engine.py` (`run_cleaner`).

### 3. Export Excel or CSV

1. Open **Data Export**.
2. Choose the **Report** from the dropdown (and click **Use Latest Dates** if you want the dates of its most recent completed run).
3. Select the from/to dates, **Data Type** (`RAW` for any report, or `CLEANED` for the primary sales report), and **Export Format** (`Excel (.xlsx)` or `CSV (.csv)`).
4. For `CLEANED` export, run the cleaner first for the relevant sales extraction runs.
5. Click **Export to File** and choose the output file location when prompted.

Exports run on a background thread from SQLite and do not reconnect to SAP HANA. Before writing, the exporter verifies every selected run is `COMPLETED`, enforces Excel's `1,048,575`-data-row worksheet limit for `.xlsx` files (CSV exports have no row cap), and unions columns across selected runs in first-seen order. Excel exports format date-like fields as `DD-MM-YYYY` and write `=`-prefixed strings explicitly as text (`data_type = "s"`); CSV exports write UTF-8 with BOM (`utf-8-sig`) and ISO `YYYY-MM-DD` dates. The GUI uses a shared progress bar and status line visible across all tabs, and writes rotating logs to `logs/app.log`.

### 4. Headless / scheduled execution

`src/run_scheduled.py` discovers enabled SQL reports in `sql/` and `sql/no_date/` (`*.example.sql` and entries in `report.disabled_in_schedule` are skipped) and runs them one by one for the previous calendar day (`date.today() - timedelta(days=1)`), isolating failures so remaining reports still run while logging to `logs/scheduled.log`. Only the primary Item-wise Sales report runs reconciliation and the cleaner (`cleaned_sales_current` / `v_sales_facts_active`). Windows Task Scheduler registration is not automated yet.

## Project modules

| Module | Role |
|---|---|
| `src/config.py` | Headless config loading, atomic config writes, `sql/` & `sql/no_date/` report discovery, `disabled_in_schedule` persistence, validation, SQL date substitution, `run_pipeline()`, and `run_reports()` |
| `src/migrations.py` | Forward-only schema migrations (`v1 → v2 → v3`), verified online SQLite backup (`backup_sqlite_database()`), and legacy `raw_sales_rows` backfill |
| `src/reconciliation.py` | FY labeling, deterministic `doc_line_key` (`sap_internal` / `fallback`), canonical payload hashing, idempotent incremental reconciliation, and cancellation guardrails |
| `src/hana_connector.py` | SAP HANA connection management (`connectTimeout`, `dotenv_values()`), schema validation, trailing-semicolon/leading-schema cleanup, streaming query execution, and `CANCELED = 'Y'` lookup |
| `src/sqlite_store.py` | SQLite persistence, content-addressed RAW history, report-scoped run queries (`list_completed_runs`, `list_report_names`, `get_latest_completed_run`), atomic TEMP-staged cleaning, and Excel/CSV exports |
| `src/cleaner_engine.py` | SAP Sales Cleaner v7 transformation/validation (`clean_dataframe()` for SQLite and `run_cleaner()` for standalone files) |
| `src/main.py` | Tkinter desktop GUI with multi-report checklist, `Daily` schedule toggles, **Data Export** tab (Excel/CSV + **Use Latest Dates**), background workers, shared status bar, and rotating file logging |
| `src/run_scheduled.py` | Headless daily multi-report extraction + sales cleaning entry point with per-report failure isolation |

## SQLite schema

The application automatically migrates databases to **schema version `3`** (creating a verified online backup in `database/backups/` before upgrading an existing database with data). See [`docs/SHARED_DB_CONTRACT.md`](docs/SHARED_DB_CONTRACT.md) for the cross-application contract shared with **Trade Intelligence**.

| Table / View | Purpose |
|---|---|
| `schema_metadata` | Records current `schema_version` (`3`). |
| `schema_migrations` | Forward migration audit trail (`version`, `name`, `applied_at`, `backup_path`). |
| `extraction_runs` | One record per extraction attempt, including `fy_label` and `is_full_fy`. |
| `raw_payloads` | Content-addressed immutable RAW JSON payloads (`payload_hash` PK) — unchanged rows are stored once across overlapping FY-to-date runs. |
| `extraction_run_lines` | Per-run index mapping `(run_id, source_row_number)` to `doc_line_key`, `key_source`, and `payload_hash`. |
| `sales_documents_current` | Consolidated FY state with one row per `doc_line_key`, typed indexed columns, `status` (`ACTIVE`/`CANCELLED`), and run lineage. |
| `cleaned_sales_current` | Consolidated typed, indexed cleaned sales facts keyed by `doc_line_key` (no duplicate raw JSON blob), with `source_origin`, `status`, `cleaner_version`, `rules_hash`, and `cancelled_at`. Read directly by Trade Intelligence. |
| `cleaned_sales_validation_current` | Current GST, duplicate, and total-reconciliation validation state per `doc_line_key`. |
| `v_sales_facts_active` | Read view exposing `cleaned_sales_current WHERE status = 'ACTIVE'` for Trade Intelligence dashboards and Transit Insurance. |
| `reconciliation_runs` | Idempotent audit and counts (`new`, `updated`, `unchanged`, `cancelled`, `duplicate_key_count`) per reconciled run. |
| `cancellation_adjustments` | Append-only reversal ledger (`CANCELLED` / `REINSTATED`) linked by `doc_line_key` and `reversal_run_id`. |
| `raw_sales_rows` | Retained read-only legacy `v1` archive table (existing rows are backfilled into `raw_payloads` and `extraction_run_lines`, never deleted). |
| `cleaned_sales_rows` | Cleaner output per run (mutable/replaceable on atomic re-clean). |
| `validation_results` | Row-level cleaner validation exceptions and warnings. |
| `export_customers` | Persistent export-customer master (`party_code`, `party_name`, `first_seen_date`, `last_seen_date`, `source_run_id`). |

SQLite is configured with foreign-key enforcement, WAL journal mode, `synchronous=NORMAL`, and a 60-second busy timeout. Opening an already-migrated database skips writes on startup.

### Sharing this database with Trade Intelligence

1. In **Database Location**, select a local SSD `.sqlite3` file outside both repositories (never OneDrive / Google Drive / network share).
2. Place one **`shared_cleaner_rules.json`** file right next to that `.sqlite3` file (overrides `config/config.json["cleaner"]` in both apps so classifications stay identical; falls back to `config/config.json["cleaner"]` when absent).
3. Run your extraction (with cleaning enabled) so `cleaned_sales_current` and `v_sales_facts_active` are populated.
4. Point **Trade Intelligence**'s first-time setup to that **exact same `.sqlite3` file path**; it will store its own operational tables in `ti_schema_migrations` and read `v_sales_facts_active` live in read-only mode.

### Reconciliation and cancellation behaviour

- **Document-line key (`doc_line_key`):** Prefers SAP internal keys (`sap:{ObjType}:{DocEntry}:{LineNum}`) when `SAP ObjType`, `SAP DocEntry`, and `SAP LineNum` are present in the query output; otherwise falls back to `fb:{Document Type}|{Branch}|{Invoice No}|{Invoice Date}|{Line Num}` with a warning log.
- **Partial runs** (`is_full_fy = 0`) never mark missing rows as cancelled.
- **Full-FY runs** (starting on day 1 of `fy_start_month`, e.g. `1 April`) verify missing `SAP DocEntry` rows via `OINV`/`ORIN WHERE "CANCELED" = 'Y'` when a live HANA connector is available, and enforce `max_unverified_cancellation_pct` (default `10%`) when running snapshot-diff without HANA verification.
- Reconciling an already-completed run is idempotent (no duplicate adjustments or unnecessary writes).
- On the **Data Export** tab, **Export Consolidated FY** exports only `ACTIVE` rows from `sales_documents_current` for the latest financial year.

## Current scope and known limitations

- The export date selector resolves completed extraction runs for the chosen **Report** by overlap of extraction periods; use **Use Latest Dates** for quick selection of a report's newest run, or **Export Consolidated FY** to export active reconciled sales records from `sales_documents_current`.
- When `shared_cleaner_rules.json` is absent, SDSA reads `config/config.json["cleaner"]` and standalone Trade Intelligence reads `sap_sales_cleaner_profile.json` (with a deprecation warning).
- The scheduler entry point (`src/run_scheduled.py`) runs enabled SQL reports for the previous day into SQLite (and cleans Item-wise Sales); Windows Task Scheduler installation/management is not automated yet.
- The database location tab switches to an existing database without merging it. Confirm the selected database is the one you intend to use.
- No business SQL changes are made by this release; the supplied SQL template and current HANA connection behaviour are retained.

## Tests

Run the project unit tests (44 tests covering `sql/` & `sql/no_date/` multi-report discovery, mandatory `@@FROM_DATE@@`/`@@TO_DATE@@` enforcement in `sql/`, `Daily` schedule opt-out persistence, failure-isolated `run_reports()`, report-scoped RAW storage, UTF-8-BOM CSV export, GUI multi-report controls, `shared_cleaner_rules.json` loading/validation, mixed non-ISO date parsing, schema `v3` shared tables, incremental `rules_hash` cleaning, cancellation propagation, cleaner rules, ISO/DMY date parsing, cross-batch export inheritance and duplicates, atomic re-clean rollback, SQLite migrations and pre-migration backups, content-addressed RAW deduplication, incremental FY reconciliation, cancellation guardrails, formula protection, config helpers, SQL date substitution, `run_scheduled.py`, and mocked `HanaConnector` validation) from the project root:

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
