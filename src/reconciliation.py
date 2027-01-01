from __future__ import annotations

import hashlib
import json
import logging
import re
import sqlite3
import uuid
from datetime import date, datetime
from decimal import Decimal
from typing import Any, Callable

logger = logging.getLogger(__name__)

_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}")


def json_value(value: Any):
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, bytes):
        return value.hex()
    return str(value)


def _norm_header(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(name).strip().lower())


def _lookup(row: dict[str, Any], norm_target: str) -> Any:
    for key, value in row.items():
        if _norm_header(key) == norm_target:
            return value
    return None


def _clean_str(value: Any) -> str | None:
    if value is None:
        return None
    text = re.sub(r"\s+", " ", str(value).strip())
    return text or None


def _to_float(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("₹", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _normalize_iso_date(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    if not text:
        return None
    if _ISO_DATE_RE.match(text):
        try:
            return date.fromisoformat(text[:10]).isoformat()
        except ValueError:
            return None
    for fmt in ("%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text[:10], fmt).date().isoformat()
        except ValueError:
            continue
    return None


def canonical_payload_hash(row: dict[str, Any]) -> tuple[str, str]:
    """Return (canonical_json, sha256_hex) independent of dict key insertion order."""
    serialized = json.dumps(
        row, ensure_ascii=False, separators=(",", ":"), sort_keys=True, default=json_value
    )
    return serialized, hashlib.sha256(serialized.encode("utf-8")).hexdigest()


def fy_label_for_date(target: date, fy_start_month: int = 4) -> str:
    if not 1 <= fy_start_month <= 12:
        raise ValueError("fy_start_month must be between 1 and 12.")
    start_year = target.year if target.month >= fy_start_month else target.year - 1
    end_suffix = (start_year + 1) % 100
    return f"FY{start_year}-{end_suffix:02d}"


def compute_fy_label(from_date: date, to_date: date, fy_start_month: int = 4) -> str | None:
    """Return the FY label when [from_date, to_date] lies inside one financial year."""
    start_fy = fy_label_for_date(from_date, fy_start_month)
    end_fy = fy_label_for_date(to_date, fy_start_month)
    return start_fy if start_fy == end_fy else None


def is_full_fy_range(from_date: date, to_date: date, fy_start_month: int = 4) -> bool:
    """True only when extraction starts on day 1 of the FY and stays within that FY."""
    return (
        from_date.month == fy_start_month
        and from_date.day == 1
        and compute_fy_label(from_date, to_date, fy_start_month) is not None
    )


def build_doc_line_key(row: dict[str, Any]) -> tuple[str, str]:
    """Build a deterministic document-line key and report its source ('sap_internal' or 'fallback')."""
    obj_type = _clean_str(_lookup(row, "sapobjtype"))
    doc_entry = _clean_str(_lookup(row, "sapdocentry"))
    line_num = _clean_str(_lookup(row, "saplinenum"))
    if obj_type is not None and doc_entry is not None and line_num is not None:
        return f"sap:{obj_type}:{doc_entry}:{line_num}", "sap_internal"

    doc_type = (_clean_str(_lookup(row, "documenttype")) or "").casefold()
    branch = (_clean_str(_lookup(row, "branch")) or "").casefold()
    invoice_no = (_clean_str(_lookup(row, "invoiceno")) or "").casefold()
    invoice_date = _normalize_iso_date(_lookup(row, "invoicedate")) or ""
    fallback_line = _clean_str(_lookup(row, "linenum")) or ""
    return f"fb:{doc_type}|{branch}|{invoice_no}|{invoice_date}|{fallback_line}", "fallback"


def parse_sap_doc_key(doc_line_key: str) -> tuple[int, int, int] | None:
    if not doc_line_key.startswith("sap:"):
        return None
    parts = doc_line_key.split(":")
    if len(parts) != 4:
        return None
    try:
        return int(parts[1]), int(parts[2]), int(parts[3])
    except ValueError:
        return None


def _extract_typed_fields(row: dict[str, Any], default_fy_label: str | None, fy_start_month: int) -> dict[str, Any]:
    invoice_date_iso = _normalize_iso_date(_lookup(row, "invoicedate"))
    row_fy = (
        fy_label_for_date(date.fromisoformat(invoice_date_iso), fy_start_month)
        if invoice_date_iso
        else default_fy_label
    )
    return {
        "fy_label": row_fy,
        "doc_type": _clean_str(_lookup(row, "documenttype")),
        "invoice_no": _clean_str(_lookup(row, "invoiceno")),
        "invoice_date": invoice_date_iso,
        "party_code": _clean_str(_lookup(row, "partycode")),
        "party_name": _clean_str(_lookup(row, "partyname")),
        "branch": _clean_str(_lookup(row, "branch")),
        "item_code": _clean_str(_lookup(row, "code")),
        "serial_batch": _clean_str(_lookup(row, "serialbatchno")),
        "quantity": _to_float(_lookup(row, "quantity")),
        "amount": _to_float(_lookup(row, "amount")),
        "cgst_amt": _to_float(_lookup(row, "cgstamt")),
        "sgst_amt": _to_float(_lookup(row, "sgstamt")),
        "igst_amt": _to_float(_lookup(row, "igstamt")),
        "total_amount": _to_float(_lookup(row, "totalamount")),
    }


def _record_failed_reconciliation(
    connection: sqlite3.Connection,
    recon_id: str,
    run_id: str,
    fy_label: str | None,
    mode: str,
    started_at: str,
    duplicate_key_count: int,
    error_text: str,
) -> None:
    completed_at = datetime.now().astimezone().isoformat()
    with connection:
        connection.execute(
            """
            INSERT INTO reconciliation_runs(
                recon_id, run_id, fy_label, mode, new_count, updated_count,
                unchanged_count, cancelled_count, duplicate_key_count,
                started_at, completed_at, status, error_text
            ) VALUES(?,?,?,?,0,0,0,0,?,?,?,'FAILED',?)
            """,
            (recon_id, run_id, fy_label, mode, duplicate_key_count, started_at, completed_at, error_text),
        )


def reconcile_run(
    connection: sqlite3.Connection,
    run_id: str,
    *,
    fy_start_month: int = 4,
    max_unverified_cancellation_pct: float = 10.0,
    cancelled_checker: Callable[[dict[int, set[int]]], set[tuple[int, int]]] | None = None,
    force: bool = False,
) -> dict[str, Any]:
    """Incrementally reconcile one COMPLETED extraction run into sales_documents_current."""
    if max_unverified_cancellation_pct < 0 or max_unverified_cancellation_pct > 100:
        raise ValueError("max_unverified_cancellation_pct must be between 0 and 100.")

    if not force:
        existing = connection.execute(
            """
            SELECT recon_id, fy_label, mode, new_count, updated_count,
                   unchanged_count, cancelled_count, duplicate_key_count
            FROM reconciliation_runs
            WHERE run_id=? AND status='COMPLETED'
            ORDER BY completed_at DESC LIMIT 1
            """,
            (run_id,),
        ).fetchone()
        if existing:
            return {
                "recon_id": existing[0],
                "run_id": run_id,
                "fy_label": existing[1],
                "mode": existing[2],
                "new_count": existing[3],
                "updated_count": existing[4],
                "unchanged_count": existing[5],
                "cancelled_count": existing[6],
                "duplicate_key_count": existing[7],
                "skipped": True,
            }

    run = connection.execute(
        "SELECT from_date, to_date, status, fy_label, is_full_fy FROM extraction_runs WHERE run_id=?",
        (run_id,),
    ).fetchone()
    if not run or run[2] != "COMPLETED":
        raise ValueError(f"Run {run_id} is not a completed extraction.")

    from_date = date.fromisoformat(run[0])
    to_date = date.fromisoformat(run[1])
    fy_label = run[3] or compute_fy_label(from_date, to_date, fy_start_month)
    is_full_fy = bool(run[4]) if run[4] is not None else is_full_fy_range(from_date, to_date, fy_start_month)
    mode = "FULL_FY" if is_full_fy else "PARTIAL"
    started_at = datetime.now().astimezone().isoformat()
    recon_id = uuid.uuid4().hex

    dup_count = connection.execute(
        """
        SELECT COUNT(*) FROM (
            SELECT doc_line_key
            FROM extraction_run_lines
            WHERE run_id=?
            GROUP BY doc_line_key
            HAVING COUNT(*) > 1
        )
        """,
        (run_id,),
    ).fetchone()[0]
    if dup_count > 0:
        err = f"Detected {dup_count} duplicate document-line key(s) within run {run_id}."
        _record_failed_reconciliation(connection, recon_id, run_id, fy_label, mode, started_at, dup_count, err)
        raise ValueError(err)

    seen_lines = connection.execute(
        """
        SELECT l.doc_line_key, l.key_source, l.payload_hash, p.row_json
        FROM extraction_run_lines l
        JOIN raw_payloads p ON p.payload_hash = l.payload_hash
        WHERE l.run_id=?
        ORDER BY l.source_row_number
        """,
        (run_id,),
    ).fetchall()

    fallback_used = any(key_source == "fallback" for _, key_source, _, _ in seen_lines)
    if fallback_used:
        logger.warning(
            "Run %s reconciled using fallback document-line keys; add SAP ObjType/DocEntry/LineNum for permanent keys.",
            run_id,
        )

    existing_rows = {
        row[0]: (row[1], row[2])
        for row in connection.execute(
            "SELECT doc_line_key, payload_hash, status FROM sales_documents_current"
        ).fetchall()
    }

    now_iso = datetime.now().astimezone().isoformat()
    seen_keys: set[str] = set()
    inserts = []
    updates = []
    reinstatements = []
    unchanged_count = 0

    for doc_line_key, key_source, payload_hash, row_json in seen_lines:
        seen_keys.add(doc_line_key)
        prev = existing_rows.get(doc_line_key)
        if prev is not None and prev[0] == payload_hash and prev[1] == "ACTIVE":
            unchanged_count += 1
            continue

        row_dict = json.loads(row_json)
        typed = _extract_typed_fields(row_dict, fy_label, fy_start_month)
        if prev is None:
            inserts.append((
                doc_line_key, key_source, typed["fy_label"], typed["doc_type"],
                typed["invoice_no"], typed["invoice_date"], typed["party_code"],
                typed["party_name"], typed["branch"], typed["item_code"],
                typed["serial_batch"], typed["quantity"], typed["amount"],
                typed["cgst_amt"], typed["sgst_amt"], typed["igst_amt"],
                typed["total_amount"], "ACTIVE", payload_hash,
                run_id, run_id, now_iso, None, None,
            ))
        else:
            updates.append((
                key_source, typed["fy_label"], typed["doc_type"],
                typed["invoice_no"], typed["invoice_date"], typed["party_code"],
                typed["party_name"], typed["branch"], typed["item_code"],
                typed["serial_batch"], typed["quantity"], typed["amount"],
                typed["cgst_amt"], typed["sgst_amt"], typed["igst_amt"],
                typed["total_amount"], "ACTIVE", payload_hash,
                run_id, now_iso, None, None, doc_line_key,
            ))
            if prev[1] == "CANCELLED":
                reinstatements.append((
                    run_id, typed["doc_type"], typed["invoice_no"] or doc_line_key,
                    typed["invoice_date"], "REINSTATED", now_iso,
                    json.dumps({"doc_line_key": doc_line_key, "previous_hash": prev[0], "new_hash": payload_hash}),
                    doc_line_key, run_id,
                ))

    # Determine cancellation candidates strictly on FULL_FY non-empty runs.
    cancellations = []
    cancellation_updates = []
    if mode == "FULL_FY" and fy_label is not None and seen_lines:
        active_fy_rows = connection.execute(
            """
            SELECT doc_line_key, key_source, doc_type, invoice_no, invoice_date, payload_hash
            FROM sales_documents_current
            WHERE fy_label=? AND status='ACTIVE'
              AND (invoice_date IS NULL OR invoice_date <= ?)
            """,
            (fy_label, to_date.isoformat()),
        ).fetchall()
        candidates = [r for r in active_fy_rows if r[0] not in seen_keys]

        if candidates:
            verified_keys: set[str] | None = None
            if cancelled_checker is not None:
                by_obj_type: dict[int, set[int]] = {}
                for cand in candidates:
                    parsed = parse_sap_doc_key(cand[0])
                    if parsed is not None:
                        by_obj_type.setdefault(parsed[0], set()).add(parsed[1])
                if by_obj_type:
                    confirmed = cancelled_checker(by_obj_type)
                    verified_keys = set()
                    for cand in candidates:
                        parsed = parse_sap_doc_key(cand[0])
                        if parsed is not None and (parsed[0], parsed[1]) in confirmed:
                            verified_keys.add(cand[0])

            if verified_keys is not None:
                to_cancel = [c for c in candidates if c[0] in verified_keys]
                method = "hana_verified"
            else:
                pct = (len(candidates) * 100.0) / max(len(active_fy_rows), 1)
                if pct > max_unverified_cancellation_pct:
                    err = (
                        f"Cancellation safety threshold exceeded: {len(candidates)} of {len(active_fy_rows)} "
                        f"active {fy_label} rows ({pct:.1f}%) are missing from run {run_id} "
                        f"(limit: {max_unverified_cancellation_pct:.1f}%)."
                    )
                    _record_failed_reconciliation(
                        connection, recon_id, run_id, fy_label, mode, started_at, 0, err
                    )
                    raise ValueError(err)
                to_cancel = candidates
                method = "full_fy_snapshot_diff"

            for doc_line_key, _key_source, doc_type, invoice_no, invoice_date, payload_hash in to_cancel:
                cancellation_updates.append(("CANCELLED", now_iso, run_id, doc_line_key))
                cancellations.append((
                    run_id, doc_type, invoice_no or doc_line_key,
                    invoice_date, "CANCELLED", now_iso,
                    json.dumps({
                        "doc_line_key": doc_line_key,
                        "payload_hash": payload_hash,
                        "detection_method": method,
                    }),
                    doc_line_key, run_id,
                ))

    completed_at = datetime.now().astimezone().isoformat()
    with connection:
        if inserts:
            connection.executemany(
                """
                INSERT INTO sales_documents_current(
                    doc_line_key, key_source, fy_label, doc_type, invoice_no, invoice_date,
                    party_code, party_name, branch, item_code, serial_batch, quantity,
                    amount, cgst_amt, sgst_amt, igst_amt, total_amount, status,
                    payload_hash, first_run_id, last_run_id, last_seen_at,
                    cancelled_at, cancellation_run_id
                ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                """,
                inserts,
            )
        if updates:
            connection.executemany(
                """
                UPDATE sales_documents_current
                SET key_source=?, fy_label=?, doc_type=?, invoice_no=?, invoice_date=?,
                    party_code=?, party_name=?, branch=?, item_code=?, serial_batch=?,
                    quantity=?, amount=?, cgst_amt=?, sgst_amt=?, igst_amt=?,
                    total_amount=?, status=?, payload_hash=?, last_run_id=?,
                    last_seen_at=?, cancelled_at=?, cancellation_run_id=?
                WHERE doc_line_key=?
                """,
                updates,
            )
        if cancellation_updates:
            connection.executemany(
                """
                UPDATE sales_documents_current
                SET status=?, cancelled_at=?, cancellation_run_id=?
                WHERE doc_line_key=?
                """,
                cancellation_updates,
            )
            cleaned_cancel_exists = connection.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='cleaned_sales_current'"
            ).fetchone()
            if cleaned_cancel_exists:
                connection.executemany(
                    """
                    UPDATE cleaned_sales_current
                    SET status=?, cancelled_at=?, updated_at=?
                    WHERE doc_line_key=?
                    """,
                    [(status, ts, now_iso, key) for status, ts, _rid, key in cancellation_updates],
                )
        if reinstatements:
            cleaned_exists = connection.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='cleaned_sales_current'"
            ).fetchone()
            if cleaned_exists:
                connection.executemany(
                    """
                    UPDATE cleaned_sales_current
                    SET status='ACTIVE', cancelled_at=NULL, updated_at=?
                    WHERE doc_line_key=?
                    """,
                    [(now_iso, item[7]) for item in reinstatements],
                )
        adjustments = reinstatements + cancellations
        if adjustments:
            connection.executemany(
                """
                INSERT OR IGNORE INTO cancellation_adjustments(
                    source_run_id, document_type, document_number, document_date,
                    adjustment_type, detected_at, details_json, doc_line_key, reversal_run_id
                ) VALUES(?,?,?,?,?,?,?,?,?)
                """,
                adjustments,
            )
        connection.execute(
            """
            INSERT INTO reconciliation_runs(
                recon_id, run_id, fy_label, mode, new_count, updated_count,
                unchanged_count, cancelled_count, duplicate_key_count,
                started_at, completed_at, status, error_text
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,'COMPLETED',NULL)
            """,
            (
                recon_id, run_id, fy_label, mode, len(inserts), len(updates),
                unchanged_count, len(cancellations), 0,
                started_at, completed_at,
            ),
        )

    return {
        "recon_id": recon_id,
        "run_id": run_id,
        "fy_label": fy_label,
        "mode": mode,
        "new_count": len(inserts),
        "updated_count": len(updates),
        "unchanged_count": unchanged_count,
        "cancelled_count": len(cancellations),
        "duplicate_key_count": 0,
        "skipped": False,
        "fallback_key_used": fallback_used,
    }
