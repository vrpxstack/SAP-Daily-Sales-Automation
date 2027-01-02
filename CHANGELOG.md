# Changelog

## v0.2.6 — Shared SQLite Database Schema v3 & Consolidated Cleaned Sales

- Added `docs/SHARED_DB_CONTRACT.md` defining the shared WAL-mode SQLite contract between **SAP Daily Sales Automation** (sole automated writer for SAP Item-wise Sales) and **Trade Intelligence** (read-only analytics consumer).
- Added schema migration **`v2 → v3`** (`shared_cleaned_sales_current`) in `src/migrations.py` with verified pre-migration online backup:
  - Creates **`cleaned_sales_current`** (typed, indexed sales facts keyed by `doc_line_key`, no duplicate raw JSON blob, analytical & `COLLATE NOCASE` indexes).
  - Creates **`cleaned_sales_validation_current`** (row-level GST, duplicate, and reconciliation flags per `doc_line_key`).
  - Creates **`v_sales_facts_active`** read view (`WHERE status = 'ACTIVE'`).
- Added `CLEANER_VERSION` and deterministic `cleaner_rules_hash()` (sorting sets/tuples before JSON serialization) in `src/cleaner_engine.py` so rule changes automatically trigger re-cleaning.
- Updated `src/sqlite_store.py` (`clean_database_runs()`) to incrementally upsert staged cleaned & validation rows into `cleaned_sales_current` / `cleaned_sales_validation_current` inside the same atomic transaction, skipping unchanged `(payload_hash, cleaned_hash, cleaner_version, rules_hash, status)` rows. Preserved `_import_cleaner_helpers()` as a 3-tuple via `_import_cleaner_metadata()`.
- Updated `src/reconciliation.py` (`reconcile_run()`) to propagate `CANCELLED` and `REINSTATED` status changes to `cleaned_sales_current` inside the same atomic transaction as `sales_documents_current`.
- Added `shared_cleaner_rules.json` loading and type/JSON validation in `src/config.py` (`get_cleaner_rules(config, db_path=...)`) and wired `db_path` in `run_pipeline()` and `src/main.py` so placing one shared rules file beside the SQLite DB overrides `config.json["cleaner"]` across both apps (fallback retained when absent).
- Fixed `parse_invoice_dates()` in `src/cleaner_engine.py` by adding `format="mixed"` on the non-ISO branch (caught by the cross-repo parity test; prevents `"10-Apr-2026"` from becoming `NaT` when mixed with `"10-04-2026"` while keeping ISO dates parsed strictly Y-M-D).
- Bumped `config/config.example.json` version to `0.2.6`.
- Added multi-report SQL discovery in `src/config.py` (`discover_reports()`, `run_reports()`, `set_report_scheduled()`) supporting date-filtered `sql/*.sql` queries and non-date snapshot queries in `sql/no_date/*.sql` (while skipping `*.example.sql` and unlisted subfolders):
  - Queries in `sql/*.sql` strictly require both `@@FROM_DATE@@` and `@@TO_DATE@@` placeholders (enforced in both `prepare_sql()` and the GUI) so tables cannot be exported accidentally without a date range.
  - Intentional date-less queries placed in `sql/no_date/*.sql` (configurable via `report.no_date_sql_directory`) run without requiring date placeholders (substituting tokens if present).
  - Non-sales SQL reports persist RAW history in SQLite (`is_sales=False`, `reconcile=False`, `clean=False`) without altering `sales_documents_current`, `cleaned_sales_current`, `v_sales_facts_active`, or `export_customers`.
- Updated `src/run_scheduled.py` to run all enabled scheduled reports sequentially via `run_reports()`, isolating per-report errors so remaining reports still execute while raising at exit if any scheduled report failed (controlled via `report.disabled_in_schedule`).
- Updated `src/hana_connector.py` (`_prepare_sql()`) to strip an optional trailing `;` after leading comments/`SET SCHEMA` removal.
- Updated `src/sqlite_store.py` with report-scoped run queries (`list_completed_runs(..., report_name=...)`, `list_report_names()`, `get_latest_completed_run()`, and non-creating missing-DB checks) and streaming UTF-8-BOM CSV export (`export_runs_to_csv()` with ISO `YYYY-MM-DD` date normalization and no Excel row cap).
- Updated `src/main.py` with a scrollable multi-report checklist (`Select All`, `Clear`, `Refresh sql/`, per-query `Daily` schedule toggles, and missing-placeholder flags/blocking) on **SAP Extraction**, and renamed **Excel Export** to **Data Export** with a **Report** dropdown, **Use Latest Dates**, **Excel (.xlsx)** / **CSV (.csv)** format selection, and automatic `RAW`-only restriction for non-sales reports.
- Added `.github/workflows/ci.yml` (`windows-latest`, Python `3.12`) running bytecode compilation and the full unit test suite (including Tk GUI tests) on pushes and pull requests to `main`.
- Added `sql/no_date/.gitkeep` and `tests/test_multi_reports.py`, documented `report.sql_directory`, `report.no_date_sql_directory`, and `report.disabled_in_schedule` in `config/config.example.json` and `README.md`, and added `tests/test_shared_v3_schema.py` and `tests/test_shared_rules.py` (44/44 tests passing).

## v0.2.5 — Data Architecture and Document-Level Reconciliation

- Added `src/migrations.py` (`DA-006`, `DA-007`) with forward-only `v1 → v2` schema migrations, `schema_migrations` audit table, and verified online pre-migration SQLite backups (`PRAGMA integrity_check` + temp file atomic replace). Failed backups abort migrations without modifying the database.
- Added `src/reconciliation.py` (`DA-001`–`DA-005`) with Indian FY labeling (`fy_start_month`), deterministic document-line keying (`sap:{ObjType}:{DocEntry}:{LineNum}` primary with warned fallback), canonical payload hashing, idempotent incremental reconciliation (`new`, `updated`, `unchanged`, `cancelled`, `REINSTATED`), duplicate-key rejection, and strict cancellation guardrails (never cancels on partial runs; supports HANA `CANCELED = 'Y'` verification plus configurable `max_unverified_cancellation_pct` threshold).
- Upgraded `src/sqlite_store.py` to store content-addressed RAW JSON once in `raw_payloads` with per-run links in `extraction_run_lines` (avoiding quadratic FY-to-date growth while retaining legacy `v1` `raw_sales_rows` intact as read-only archive after backfill).
- Added typed indexed `sales_documents_current` table and `export_consolidated_fy_to_excel()` / `list_fy_labels()`, sharing one Excel writer helper across run-based and consolidated FY exports.
- Added `HanaConnector.fetch_cancelled_doc_entries()` for parameterized `CANCELED = 'Y'` checks on `OINV` / `ORIN`, and added `SAP ObjType`, `SAP DocEntry`, `SAP LineNum` columns to `sql/Daily_Report_Template.example.sql`.
- Added `reconciliation` settings in `src/config.py` and `config/config.example.json` (bumped to `0.2.5`), updated `src/run_scheduled.py` logging, and added passive schema-version display, reconciliation counts, and **Export Consolidated FY** button to `src/main.py`.
- Fixed a leaked SQLite handle when `SalesDatabase.__init__` fails during migration.
- Expanded automated tests from 21 to 32 passing tests (`tests/test_v025_reconciliation.py`).

## v0.2.4 — Database Location Management, Documentation, and Stabilization

### Step 0 stabilization fixes

- **Cleaner & SQLite integration:**
  - Added `clean_dataframe()` in `src/cleaner_engine.py` and updated `clean_database_runs()` to clean batches directly in memory instead of writing/re-reading temporary `.xlsx` files (fixes `=`-prefixed strings corrupting to `'0'` and improves batch speed).
  - Fixed `Invoice Date` parsing so ISO `YYYY-MM-DD[...]` dates parse strictly as year-month-day while non-ISO strings remain day-first (fixes silent day/month swaps and mixed-batch `NaT` drops).
  - Made re-cleaning atomic per run using SQLite `TEMP` staging tables so mid-run failures leave prior cleaned data and validation records intact.
  - Added per-run export-customer pre-scanning (using `is_export_invoice_no()`) and `NULL`-safe cross-batch duplicate detection so A/R Credit Memo `Export` inheritance and duplicate checks work across batch boundaries.
  - Updated `export_customers` upserts to record `party_name` and touch only export rows seen in the current run (preserving historical `last_seen_date` and `source_run_id` for unrelated customers).
  - Externalized organisation-specific classification rules (export invoice prefixes, inter-branch company prefixes, sample customer names, export-sample suffix, scrap/marketing item prefixes) into the `cleaner` section of `config/config.json` with neutral defaults, and supported both `Pvt Ltd` and `Private Limited` export-sample exclusions from `Inter-Branch Sale`.
  - Added an anonymized `sql/Daily_Report_Template.example.sql` and gitignored local `sql/Daily_Report_Template.sql` and `HANDOFF_TO_CODEX.md` so public pushes contain no organisation-specific schema or notes.
- **Exports & SQLite safety:**
  - Added upfront `MAX_EXCEL_DATA_ROWS` (`1,048,575`) validation, per-run `COMPLETED` status verification, column unioning across RAW runs, and explicit string typing (`data_type = "s"`) for `=`-prefixed cells in `export_runs_to_excel()` to prevent Excel formula injection.
  - Aligned `database_path()` fallback default to `database/sap_daily_sales.sqlite3`, skipped unnecessary `schema_metadata` writes on open, added context-manager support to `SalesDatabase`, validated `HanaConnector` before creating the SQLite file, and protected original extraction errors if marking a run `FAILED` fails.
- **Shared config, HANA connector, GUI, and scheduling:**
  - Extracted headless `src/config.py` (`load_config`, atomic `save_config`, `get_batch_size`, `load_sql`, `prepare_sql`, `run_pipeline`) and repaired `src/run_scheduled.py` (previously failing with `ImportError`).
  - Wired `connect_timeout` (`connectTimeout` in ms), switched to `dotenv_values()` (no global `os.environ` mutation), tightened schema validation, deduplicated `SET SCHEMA` handling (including leading comments), and validated `batch_size >= 1`.
  - Refactored `src/main.py` (~900 → ~450 lines): fixed background-thread state mutation race, disabled all action buttons while busy, moved exports and DB backup off the Tk main thread, backed up to a temp file before `os.replace`, asked confirmation before creating backup parent directories, added `*.sqlite` to the Browse filter, added a shared status/progress bar visible on all tabs, configured rotating file logging (`logs/app.log`), respected `output.base_directory`, and fixed stale UI messages.
  - Removed dead code (`src/cleaner_adapter.py`, unused `DEFAULT_CONFIG`, unused `pandas`/`tkinter`/`numpy`/`datetime` imports, unused `to_text`/`to_number`/`is_zero`/`apply_excel_table`, `execute_query`/`extract`, unreachable `total == 0` check, redundant `except Exception: raise`).
  - Replaced hardcoded internal host/user/schema values in `config/config.example.json` (bumped to `0.2.4`) and `test_hana_connection.py` (reads `config.json` or prompts; exits `1` on failure), and aligned `README.md` and `.env.example`.
  - Expanded the unit test suite from 5 to 20 tests (added `tests/test_config_and_hana.py` and regression tests for dates, formulas, cross-batch rules, rollback, `export_customers`, Excel limits, and mocked `HanaConnector`).

### Original v0.2.4 features

- Changed the example/default SQLite location to `database/sap_daily_sales.sqlite3` in the project-root `database/` directory, outside the source/tools folders.
- Added a **Database Location** GUI tab to display the active database path, browse for another database file, and save the selected location.
- Added support for `.sqlite`, `.sqlite3` and `.db` database file extensions in the location selector.
- When the destination file does not exist, the application can copy the current database using SQLite's online backup API; the source database is retained unchanged.
- When the destination already exists, the application asks for confirmation before switching to it. Existing databases are not overwritten or merged.
- Saves the selected absolute database path in `config/config.json` for subsequent application launches.
- Expanded README with installation, configuration, database-location behaviour, workflow instructions, SQLite schema/table definitions, indexes, security guidance and known limitations.

## v0.2.3 — SQLite Cleaner Integration

- Connected the existing SAP Sales Cleaner v7 transformation and validation rules to SQLite-backed RAW extraction runs.
- Added a **Run Cleaner for Selected Dates** action to the Excel Export tab.
- Cleaner reads RAW records from SQLite and processes them in configured batches (25,000 rows by default); original RAW rows remain unchanged.
- Stores cleaned records in `cleaned_sales_rows` and row-level validation exceptions in `validation_results`.
- Persists export-customer codes in `export_customers` and carries the master across batches and subsequent runs so A/R credit memos can inherit Export classification.
- CLEANED Excel export uses the cleaner's output columns rather than the raw SAP query columns.
- Added an integration test covering cleaning, export-customer persistence and CLEANED Excel export.

## v0.2.2 — Date-range and data-type Excel export

- Added a dedicated Excel Export tab.
- Users can select a from/to date range and RAW or CLEANED export type.
- Export selection is resolved against completed SQLite extraction runs; no SAP query is run for export.
- Excel date-like columns are converted to date-only values and formatted as `DD-MM-YYYY`.
- Retained quick export of the last run for backward compatibility.
- Cleaned export reports clearly when no cleaned rows exist; cleaner-to-SQLite integration was completed in v0.2.3.

## v0.2.0 — SQLite-backed raw extraction

- Added SQLite database initialization and run metadata.
- Added RAW extraction storage with per-row hashes.
- Changed HANA query retrieval to `fetchmany()` batches (25,000 rows by default).
- Added streaming Excel export generated from SQLite using openpyxl write-only mode.
- Added schema foundations for cleaned sales, validation, export customers and cancellation adjustments.
- Preserved the existing SQL template and date substitution behaviour.
- Added SQLite storage/export tests.

## v0.1.0 — Initial release

- Initial SAP HANA date-range extraction and Excel output workflow.
