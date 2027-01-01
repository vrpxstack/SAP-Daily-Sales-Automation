import logging
import sys
from datetime import date, timedelta
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from config import PROJECT_ROOT, run_pipeline


def main():
    logs_dir = PROJECT_ROOT / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=logs_dir / "scheduled.log",
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
    )
    # Scheduled run defaults to the previous calendar day. Change this policy if needed.
    target = date.today() - timedelta(days=1)
    try:
        result = run_pipeline(
            target,
            target,
            status_callback=lambda message: logging.info(message),
            clean_after_extract=True,
        )
        extraction = result["extraction"]
        cleaning = result["cleaning"]
        recon = extraction.get("reconciliation") or {}
        logging.info(
            "Completed run_id=%s raw_rows=%s recon_new=%s recon_updated=%s recon_unchanged=%s recon_cancelled=%s cleaned_rows=%s review_rows=%s db=%s",
            extraction["run_id"],
            extraction["row_count"],
            recon.get("new_count", 0),
            recon.get("updated_count", 0),
            recon.get("unchanged_count", 0),
            recon.get("cancelled_count", 0),
            cleaning["cleaned_rows"] if cleaning else 0,
            cleaning["review_rows"] if cleaning else 0,
            extraction["database_path"],
        )
    except Exception:
        logging.exception("Scheduled extraction failed")
        raise


if __name__ == "__main__":
    main()
