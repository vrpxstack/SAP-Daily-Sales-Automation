from __future__ import annotations

import json
import logging
import os
import tempfile
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any, Callable, Sequence

try:
    from sqlite_store import clean_database_runs, database_path, extract_query_to_database
except ImportError:
    from .sqlite_store import clean_database_runs, database_path, extract_query_to_database

logger = logging.getLogger(__name__)

PROJECT_ROOT = Path(__file__).resolve().parent.parent
CONFIG_FILE = PROJECT_ROOT / "config" / "config.json"
SHARED_RULES_FILENAME = "shared_cleaner_rules.json"
_LIST_RULE_KEYS = (
    "export_invoice_prefixes",
    "interbranch_company_prefixes",
    "sample_customer_names",
    "scrap_item_prefixes",
    "marketing_item_prefixes",
)


def load_config(config_file: Path = CONFIG_FILE) -> dict[str, Any]:
    if not config_file.exists():
        raise FileNotFoundError(f"Configuration file not found:\n{config_file}")
    with open(config_file, "r", encoding="utf-8") as handle:
        config = json.load(handle)
    if not isinstance(config, dict):
        raise ValueError(f"Configuration file must contain a JSON object:\n{config_file}")
    return config


def save_config(config: dict[str, Any], config_file: Path = CONFIG_FILE) -> None:
    """Write configuration atomically via a temporary file in the same directory."""
    config_file.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        dir=str(config_file.parent),
        prefix=f".{config_file.name}.",
        suffix=".tmp",
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(config, handle, indent=2, ensure_ascii=False)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_name, config_file)
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def get_project_path(configured_path: str | Path, project_root: Path = PROJECT_ROOT) -> Path:
    path = Path(configured_path)
    return path if path.is_absolute() else project_root / path


def get_batch_size(config: dict[str, Any], default: int = 25000) -> int:
    raw = config.get("database", {}).get("batch_size", default)
    try:
        value = int(raw)
    except (TypeError, ValueError) as exc:
        raise ValueError("database.batch_size must be a positive integer.") from exc
    if value < 1:
        raise ValueError("database.batch_size must be at least 1.")
    return value


def _validate_rules_dict(rules: Any, source_label: str) -> dict[str, Any]:
    if not isinstance(rules, dict):
        raise ValueError(f"Cleaner rules in {source_label} must be a JSON object.")
    for key in _LIST_RULE_KEYS:
        if key in rules and rules[key] is not None:
            val = rules[key]
            if not isinstance(val, (list, tuple)) or any(not isinstance(item, str) for item in val):
                raise ValueError(f"Cleaner rule '{key}' in {source_label} must be a list of strings.")
    if "export_sample_suffix" in rules and rules["export_sample_suffix"] is not None:
        if not isinstance(rules["export_sample_suffix"], str):
            raise ValueError(f"Cleaner rule 'export_sample_suffix' in {source_label} must be a string.")
    return rules


def shared_rules_path(db_path: Path | str) -> Path:
    return Path(db_path).parent / SHARED_RULES_FILENAME


def get_cleaner_rules(
    config: dict[str, Any],
    db_path: Path | str | None = None,
    project_root: Path = PROJECT_ROOT,
) -> dict[str, Any]:
    """Load shared_cleaner_rules.json next to the active DB when present; else config['cleaner']."""
    resolved_db = Path(db_path) if db_path is not None else database_path(config, project_root)
    shared_file = shared_rules_path(resolved_db)
    if shared_file.exists():
        try:
            loaded = json.loads(shared_file.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise ValueError(f"Invalid JSON in shared cleaner rules file ({shared_file}): {exc}") from exc
        return _validate_rules_dict(loaded, str(shared_file))
    rules = config.get("cleaner", {})
    return _validate_rules_dict(rules, "config.json[cleaner]")


def get_reconciliation_config(config: dict[str, Any]) -> dict[str, Any]:
    raw = config.get("reconciliation", {})
    if not isinstance(raw, dict):
        raise ValueError("reconciliation configuration section must be a JSON object.")
    fy_start_month = int(raw.get("fy_start_month", 4))
    if not 1 <= fy_start_month <= 12:
        raise ValueError("reconciliation.fy_start_month must be between 1 and 12.")
    max_pct = float(raw.get("max_unverified_cancellation_pct", 10.0))
    if not 0.0 <= max_pct <= 100.0:
        raise ValueError("reconciliation.max_unverified_cancellation_pct must be between 0 and 100.")
    return {
        "fy_start_month": fy_start_month,
        "max_unverified_cancellation_pct": max_pct,
        "backup_before_migration": bool(raw.get("backup_before_migration", True)),
        "backup_directory": raw.get("backup_directory", "database/backups"),
    }


@dataclass(frozen=True)
class ReportDefinition:
    """Metadata describing a configured or auto-discovered SQL report query."""

    key: str
    name: str
    sql_path: Path
    is_sales: bool
    require_date_tokens: bool
    reconcile: bool
    clean: bool
    scheduled: bool
    has_date_tokens: bool = True


def _report_key(sql_path: Path, project_root: Path) -> str:
    resolved_root = project_root.resolve()
    resolved_sql = sql_path.resolve()
    try:
        return resolved_sql.relative_to(resolved_root).as_posix()
    except ValueError:
        return resolved_sql.as_posix()


def _report_identifiers(key: str, sql_path: Path, default_name: str) -> set[str]:
    return {
        key.casefold(),
        sql_path.name.casefold(),
        sql_path.stem.casefold(),
        default_name.casefold(),
    }


def _match_override(
    overrides: dict[str, Any],
    key: str,
    sql_path: Path,
    default_name: str,
) -> dict[str, Any]:
    candidates = (key, sql_path.name, sql_path.stem, default_name)
    for cand in candidates:
        if cand in overrides:
            entry = overrides[cand]
            if not isinstance(entry, dict):
                raise ValueError(f"reports['{cand}'] configuration must be a JSON object.")
            return entry
    folded = {str(k).casefold(): v for k, v in overrides.items()}
    for cand in candidates:
        if cand.casefold() in folded:
            entry = folded[cand.casefold()]
            if not isinstance(entry, dict):
                raise ValueError(f"reports['{cand}'] configuration must be a JSON object.")
            return entry
    return {}


def _has_required_date_tokens(sql_path: Path) -> bool:
    try:
        sql = sql_path.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError):
        return False
    return "@@FROM_DATE@@" in sql and "@@TO_DATE@@" in sql


def _build_report_definition(
    sql_path: Path,
    default_name: str,
    *,
    is_sales: bool,
    require_date_tokens: bool,
    project_root: Path,
    disabled_folded: set[str],
    overrides: dict[str, Any],
    used_names: set[str],
) -> ReportDefinition:
    key = _report_key(sql_path, project_root)
    override = _match_override(overrides, key, sql_path, default_name)
    raw_name = override.get("name", default_name)
    name = str(raw_name).strip() if raw_name is not None else default_name
    if not name:
        name = default_name
    if name.casefold() in used_names:
        candidate = f"{name} ({sql_path.name})"
        name = candidate if candidate.casefold() not in used_names else f"{name} ({key})"
    used_names.add(name.casefold())

    ids = _report_identifiers(key, sql_path, name)
    ids.add(default_name.casefold())
    disabled = any(identifier in disabled_folded for identifier in ids)
    scheduled = bool(override["scheduled"]) if "scheduled" in override else (not disabled)
    reconcile = bool(override["reconcile"]) if "reconcile" in override else is_sales
    clean = bool(override["clean"]) if "clean" in override else is_sales
    return ReportDefinition(
        key=key,
        name=name,
        sql_path=sql_path,
        is_sales=is_sales,
        require_date_tokens=require_date_tokens,
        reconcile=reconcile,
        clean=clean,
        scheduled=scheduled,
        has_date_tokens=_has_required_date_tokens(sql_path),
    )


def discover_reports(
    config: dict[str, Any],
    project_root: Path = PROJECT_ROOT,
) -> list[ReportDefinition]:
    """Discover primary sales SQL, date-required sql/*.sql, and non-date sql/no_date/*.sql queries."""
    report_cfg = config.get("report", {})
    if not isinstance(report_cfg, dict):
        raise ValueError("report configuration section must be a JSON object.")
    overrides = config.get("reports", {})
    if overrides is None:
        overrides = {}
    if not isinstance(overrides, dict):
        raise ValueError("reports configuration section must be a JSON object.")

    disabled_raw = report_cfg.get("disabled_in_schedule", [])
    if disabled_raw is None:
        disabled_raw = []
    if not isinstance(disabled_raw, list) or any(not isinstance(item, str) for item in disabled_raw):
        raise ValueError("report.disabled_in_schedule must be a list of strings.")
    disabled_folded = {item.strip().casefold() for item in disabled_raw if item.strip()}

    primary_sql_cfg = report_cfg.get("sql_file", "sql/Daily_Report_Template.sql")
    primary_path = get_project_path(primary_sql_cfg, project_root=project_root)
    primary_name = str(report_cfg.get("name") or "Daily Sales Report").strip() or "Daily Sales Report"
    sql_dir = get_project_path(report_cfg.get("sql_directory", "sql"), project_root=project_root)
    no_date_cfg = report_cfg.get("no_date_sql_directory")
    no_date_dir = (
        get_project_path(no_date_cfg, project_root=project_root)
        if no_date_cfg
        else sql_dir / "no_date"
    )

    reports: list[ReportDefinition] = []
    used_names: set[str] = set()
    seen_paths: set[Path] = set()

    if primary_path.is_file():
        resolved_primary = primary_path.resolve()
        seen_paths.add(resolved_primary)
        reports.append(
            _build_report_definition(
                primary_path,
                primary_name,
                is_sales=True,
                require_date_tokens=True,
                project_root=project_root,
                disabled_folded=disabled_folded,
                overrides=overrides,
                used_names=used_names,
            )
        )

    for scan_dir, req_tokens in ((sql_dir, True), (no_date_dir, False)):
        if not scan_dir.is_dir():
            continue
        for sql_path in sorted(scan_dir.glob("*.sql"), key=lambda p: p.name.casefold()):
            if not sql_path.is_file():
                continue
            resolved = sql_path.resolve()
            if resolved in seen_paths:
                continue
            if sql_path.name.casefold().endswith(".example.sql"):
                continue
            seen_paths.add(resolved)
            reports.append(
                _build_report_definition(
                    sql_path,
                    sql_path.stem,
                    is_sales=False,
                    require_date_tokens=req_tokens,
                    project_root=project_root,
                    disabled_folded=disabled_folded,
                    overrides=overrides,
                    used_names=used_names,
                )
            )

    return reports


def get_primary_sales_report_name(config: dict[str, Any], project_root: Path = PROJECT_ROOT) -> str:
    for report in discover_reports(config, project_root=project_root):
        if report.is_sales:
            return report.name
    return str(config.get("report", {}).get("name") or "Daily Sales Report").strip() or "Daily Sales Report"


def set_report_scheduled(
    config: dict[str, Any],
    report_key: str,
    scheduled: bool,
    *,
    config_file: Path = CONFIG_FILE,
    project_root: Path = PROJECT_ROOT,
) -> dict[str, Any]:
    """Persist whether a report runs in the daily schedule via report.disabled_in_schedule."""
    updated = json.loads(json.dumps(config))
    report_cfg = dict(updated.get("report") or {})
    disabled_list = [
        str(item).strip()
        for item in (report_cfg.get("disabled_in_schedule") or [])
        if str(item).strip()
    ]

    matched_ids = {report_key.strip().casefold()}
    target_key = report_key.strip()
    for report in discover_reports(updated, project_root=project_root):
        ids = _report_identifiers(report.key, report.sql_path, report.name)
        if report_key.strip().casefold() in ids:
            matched_ids = ids
            target_key = report.key
            break

    cleaned_disabled = [item for item in disabled_list if item.casefold() not in matched_ids]
    if not scheduled:
        cleaned_disabled.append(target_key)
    report_cfg["disabled_in_schedule"] = cleaned_disabled
    updated["report"] = report_cfg

    if isinstance(updated.get("reports"), dict):
        for k, entry in list(updated["reports"].items()):
            if str(k).strip().casefold() in matched_ids and isinstance(entry, dict) and "scheduled" in entry:
                entry = dict(entry)
                entry["scheduled"] = bool(scheduled)
                updated["reports"][k] = entry

    save_config(updated, config_file)
    return updated


def load_sql(
    config: dict[str, Any],
    project_root: Path = PROJECT_ROOT,
    sql_file: str | Path | None = None,
) -> str:
    target = sql_file if sql_file is not None else config.get("report", {}).get("sql_file", "sql/Daily_Report_Template.sql")
    sql_path = get_project_path(target, project_root=project_root)
    if not sql_path.exists():
        raise FileNotFoundError(f"SQL file not found:\n{sql_path}")
    return sql_path.read_text(encoding="utf-8-sig")


def prepare_sql(
    sql: str,
    from_date: date,
    to_date: date,
    *,
    require_date_tokens: bool = True,
) -> str:
    if not isinstance(from_date, date) or not isinstance(to_date, date):
        raise TypeError("from_date and to_date must be date instances.")
    if require_date_tokens:
        if "@@FROM_DATE@@" not in sql:
            raise ValueError("FROM DATE placeholder (@@FROM_DATE@@) was not found in the SQL file.")
        if "@@TO_DATE@@" not in sql:
            raise ValueError("TO DATE placeholder (@@TO_DATE@@) was not found in the SQL file.")
    return (
        sql.replace("@@FROM_DATE@@", from_date.strftime("%Y-%m-%d"))
        .replace("@@TO_DATE@@", to_date.strftime("%Y-%m-%d"))
    )


def run_pipeline(
    from_date: date,
    to_date: date,
    status_callback: Callable[[str], None] | None = None,
    config: dict[str, Any] | None = None,
    project_root: Path = PROJECT_ROOT,
    clean_after_extract: bool = True,
    report: ReportDefinition | None = None,
) -> dict[str, Any]:
    """Run headless SAP HANA extraction into SQLite, optionally reconciling/cleaning sales runs."""
    if from_date > to_date:
        raise ValueError("From Date cannot be later than To Date.")
    notify = status_callback or (lambda _msg: None)
    cfg = config if config is not None else load_config()
    batch_size = get_batch_size(cfg)

    if report is None:
        sql_file = cfg.get("report", {}).get("sql_file", "sql/Daily_Report_Template.sql")
        sql_path = get_project_path(sql_file, project_root=project_root)
        active_report = ReportDefinition(
            key=_report_key(sql_path, project_root),
            name=str(cfg.get("report", {}).get("name") or "Daily Sales Report").strip() or "Daily Sales Report",
            sql_path=sql_path,
            is_sales=True,
            require_date_tokens=True,
            reconcile=True,
            clean=True,
            scheduled=True,
            has_date_tokens=_has_required_date_tokens(sql_path) if sql_path.is_file() else False,
        )
    else:
        active_report = report

    notify(f"Loading SQL report '{active_report.name}'...")
    raw_sql = load_sql(cfg, project_root=project_root, sql_file=active_report.sql_path)
    sql = prepare_sql(
        raw_sql,
        from_date,
        to_date,
        require_date_tokens=active_report.require_date_tokens,
    )
    notify(f"Extracting '{active_report.name}' from SAP HANA into SQLite in {batch_size:,}-row batches...")
    extraction = extract_query_to_database(
        cfg,
        sql,
        from_date,
        to_date,
        project_root,
        batch_size=batch_size,
        reconcile=active_report.reconcile,
        reconciliation_config=get_reconciliation_config(cfg),
        progress_callback=lambda count: notify(f"Stored {count:,} raw records for '{active_report.name}'..."),
        report_name=active_report.name,
        is_sales=active_report.is_sales,
    )
    cleaning = None
    if clean_after_extract and active_report.clean:
        db_path = database_path(cfg, project_root)
        notify(f"Cleaning extracted RAW records for '{active_report.name}' in SQLite...")
        cleaning = clean_database_runs(
            db_path,
            [extraction["run_id"]],
            batch_size=batch_size,
            cleaner_rules=get_cleaner_rules(cfg, db_path=db_path, project_root=project_root),
            progress_callback=lambda _run_id, totals: notify(
                f"Cleaning: {totals['source_rows']:,} rows processed | "
                f"{totals['cleaned_rows']:,} cleaned | {totals['review_rows']:,} review rows"
            ),
        )
    return {
        "report_name": active_report.name,
        "report_key": active_report.key,
        "is_sales": active_report.is_sales,
        "extraction": extraction,
        "cleaning": cleaning,
    }


def run_reports(
    from_date: date,
    to_date: date,
    *,
    status_callback: Callable[[str], None] | None = None,
    config: dict[str, Any] | None = None,
    project_root: Path = PROJECT_ROOT,
    reports: Sequence[ReportDefinition] | None = None,
    scheduled_only: bool = False,
    clean_sales: bool = True,
) -> dict[str, Any]:
    """Execute one or more SQL reports sequentially, isolating failures per report."""
    if from_date > to_date:
        raise ValueError("From Date cannot be later than To Date.")
    notify = status_callback or (lambda _msg: None)
    cfg = config if config is not None else load_config()
    selected = list(reports) if reports is not None else discover_reports(cfg, project_root=project_root)
    if scheduled_only:
        selected = [report for report in selected if report.scheduled]
    if not selected:
        raise FileNotFoundError("No SQL reports are available or enabled to run.")

    results: list[dict[str, Any]] = []
    succeeded: list[dict[str, Any]] = []
    failed: list[dict[str, Any]] = []
    total = len(selected)

    for index, report in enumerate(selected, start=1):
        notify(f"[{index}/{total}] Running '{report.name}' ({report.sql_path.name})...")
        try:
            outcome = run_pipeline(
                from_date,
                to_date,
                status_callback=notify,
                config=cfg,
                project_root=project_root,
                clean_after_extract=clean_sales,
                report=report,
            )
            entry = {**outcome, "status": "COMPLETED"}
            results.append(entry)
            succeeded.append(entry)
            notify(
                f"[{index}/{total}] Completed '{report.name}': "
                f"{outcome['extraction']['row_count']:,} rows stored."
            )
        except Exception as exc:
            logger.exception("Execution failed for report '%s' (%s).", report.name, report.sql_path)
            err_msg = f"{type(exc).__name__}: {exc}"
            entry = {
                "report_name": report.name,
                "report_key": report.key,
                "is_sales": report.is_sales,
                "status": "FAILED",
                "error": err_msg,
            }
            results.append(entry)
            failed.append(entry)
            notify(f"[{index}/{total}] Failed '{report.name}': {err_msg}")

    return {"results": results, "succeeded": succeeded, "failed": failed}
