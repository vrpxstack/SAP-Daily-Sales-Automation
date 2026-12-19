"""Adapter boundary for the separately maintained SAP Sales Cleaner.

Do not copy or modify the cleaner source here until its reuse and licence terms
have been confirmed and its callable interface has been inspected.
"""
from pathlib import Path


def run_cleaner(raw_excel: Path) -> Path:
    """Run the existing cleaner and return the cleaned output path.

    TODO: Implement after verifying the existing cleaner's supported invocation
    method, required arguments, output naming, and validation behaviour.
    """
    raise NotImplementedError(
        "SAP Sales Cleaner integration is not wired yet. "
        "Verify the cleaner interface before implementing this adapter."
    )
