# Shared SQLite Database Contract (`SAP-Daily-Sales-Automation` ↔ `Trade-Intelligence`)

**Contract version:** `1.0`  
**Producer (sole automated writer for SAP Item-wise Sales):** `SAP-Daily-Sales-Automation` (`schema_version = 3`)  
**Consumer (read-only analytics + ops writer):** `Trade-Intelligence` (`ti_schema_migrations`)

---

## 1. Storage & Concurrency Rules

- Store **one** SQLite file on a **local SSD outside both repositories** (never OneDrive, Google Drive, Dropbox, or a network share).
- The user chooses the exact `.sqlite3` / `.db` path at runtime on the production Windows PC.
- Required PRAGMAs on every connection:
  - `PRAGMA journal_mode = WAL;`
  - `PRAGMA synchronous = NORMAL;`
  - `PRAGMA foreign_keys = ON;`
  - `PRAGMA busy_timeout = 60000;`
- `Trade-Intelligence` opens **read-only URI connections** (`file:<path>?mode=ro&uri=1` + `PRAGMA query_only = ON`) for all sales/transit analytics queries so scheduled HANA pulls are never blocked.
- `Trade-Intelligence` includes SQLite's `PRAGMA data_version` in its cache keys to auto-refresh dashboards on the next click after a background commit from `SAP-Daily-Sales-Automation`.

---

## 2. Migration Table Ownership (No Collisions)

| App | Metadata / Migration Table | Version Type | Owns |
|---|---|---|---|
| `SAP-Daily-Sales-Automation` | `schema_metadata`, `schema_migrations` | `INTEGER` (`1 → 2 → 3`) | `extraction_runs`, `raw_payloads`, `extraction_run_lines`, `sales_documents_current`, `reconciliation_runs`, `cancellation_adjustments`, `export_customers`, `cleaned_sales_rows`, `validation_results`, **`cleaned_sales_current`**, **`cleaned_sales_validation_current`**, **`v_sales_facts_active`** |
| `Trade-Intelligence` | `ti_schema_migrations` | `TEXT` (`002_...`–`007_...`) | `source_batches`, `raw_source_rows`, `sales_sector_mappings`, `invoice_master`, `shipping_bill_records`, `invoice_shipping_reconciliation`, `irm_records`, `utilization_records`, `invoice_irm_allocations`, `insurance_declarations`, `audit_events` |

> **Never** let `Trade-Intelligence` read or write `SAP-Daily-Sales-Automation`'s `schema_migrations` (INTEGER) table. On standalone legacy `export_intelligence.db` files, `Trade-Intelligence` continues using its original `schema_migrations` table.

---

## 3. Canonical Consolidated Tables (Added in SDSA Schema `v3`)

### `cleaned_sales_current`
One typed, indexed row per `doc_line_key`. **No duplicate raw JSON blob** — links to `raw_payloads(payload_hash)`.

| Column | Type | Notes |
|---|---|---|
| `doc_line_key` | `TEXT PRIMARY KEY` | `sap:{ObjType}:{DocEntry}:{LineNum}` (preferred) or `fb:...` fallback |
| `key_source` | `TEXT NOT NULL` | `'sap_internal'` or `'fallback'` |
| `source_origin` | `TEXT NOT NULL DEFAULT 'hana_auto'` | `'hana_auto'` (automated HANA) or `'manual_xls'` (archive fallback) |
| `fy_label` | `TEXT` | e.g. `'FY2026-27'` |
| `status` | `TEXT NOT NULL DEFAULT 'ACTIVE'` | `'ACTIVE'` or `'CANCELLED'` (synced atomically by `reconcile_run()`) |
| `document_type`, `party_code`, `party_name`, `sale_classification`, `branch`, `invoice_no`, `sale_type`, `sale_nature`, `sale_category` | `TEXT` | Cleaner v7 standardized dimensions |
| `invoice_date` | `TEXT` | Strict ISO `YYYY-MM-DD` (ISO parsed Y-M-D; non-ISO parsed day-first) |
| `invoice_month` | `TEXT` | Display month e.g. `'Apr-2026'` |
| `product_code`, `product_family`, `hsn_code`, `serial_batch_no`, `uom`, `division`, `ar_credit_memo` | `TEXT` | Cleaned item/document attributes |
| `quantity`, `line_amount`, `cgst_amount`, `cgst_rate`, `sgst_amount`, `sgst_rate`, `igst_amount`, `igst_rate`, `total_gst_rate`, `total_amount` | `REAL` | `total_amount` includes GST (`Amount + CGST + SGST + IGST`) as supplied by SAP |
| `payload_hash` | `TEXT NOT NULL REFERENCES raw_payloads(payload_hash)` | Source raw payload lineage |
| `cleaned_hash` | `TEXT NOT NULL` | SHA-256 of canonical cleaned row |
| `cleaner_version` | `TEXT NOT NULL` | e.g. `'SAP_Sales_Cleaner_v7_Faster'` |
| `rules_hash` | `TEXT NOT NULL` | SHA-256 of normalized cleaner rule JSON (triggers re-clean when rules change) |
| `last_run_id` | `TEXT REFERENCES extraction_runs(run_id)` | Last extraction run that updated the row |
| `updated_at` | `TEXT NOT NULL` | ISO-8601 timestamp |
| `cancelled_at` | `TEXT` | ISO-8601 timestamp when marked `'CANCELLED'` |

### `cleaned_sales_validation_current`
One row per `doc_line_key` (`REFERENCES cleaned_sales_current(doc_line_key)`):
- `source_excel_row`, `invoice_no`, `invoice_date`, `party_code`, `product_code`, `serial_batch_no`
- `cgst_validation`, `sgst_validation`, `igst_validation`, `validation_status` (`'Pass'` / `'Review'`), `validation_details`
- `duplicate_invoice_item` (`0`/`1`), `reconciliation_difference`
- `original_cgst_rate`, `original_sgst_rate`, `original_igst_rate`
- `cleaner_version`, `rules_hash`, `last_run_id`, `updated_at`

### `v_sales_facts_active`
Read view exposing all columns of `cleaned_sales_current WHERE status = 'ACTIVE'` for `Trade-Intelligence` dashboards and Transit Insurance.

---

## 4. Shared Cleaner Rules JSON (`shared_cleaner_rules.json`)

Both repos standardize on `SAP-Daily-Sales-Automation`'s non-regex rule format stored in the private DB folder (never committed to Git):

```json
{
  "export_invoice_prefixes": ["EXP-"],
  "interbranch_company_prefixes": ["Example Corp"],
  "sample_customer_names": ["sales & distribution"],
  "export_sample_suffix": "export",
  "scrap_item_prefixes": ["SCP"],
  "marketing_item_prefixes": ["MKT"]
}
```
