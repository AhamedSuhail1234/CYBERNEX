"""Evidence import pipeline connecting reader, mapper, and cleaner.

No hashing, database, UI, or AI code lives in this module.
"""

from __future__ import annotations

import os
from typing import Any

from .cleaner import clean_sheets
from .mapper import map_sheets
from .reader import read_file


def import_file(
    vault_path: str | os.PathLike[str],
    evidence_ref: str,
) -> dict[str, Any]:
    """Read, map, and clean an evidence file into plain lists of dictionaries.

    Args:
        vault_path: Path to a .csv, .xlsx, or .xls evidence file.
        evidence_ref: Caller-supplied reference label for this evidence file.

    Returns:
        A dictionary with keys ``evidence_ref``, ``records``, ``rejected_rows``,
        and ``warnings``.
    """
    if not isinstance(evidence_ref, str) or not evidence_ref.strip():
        raise ValueError("evidence_ref must be a non-empty string.")

    sheets = read_file(vault_path)
    mapped_sheets = map_sheets(sheets)
    cleaned = clean_sheets(mapped_sheets)

    return {
        "evidence_ref": evidence_ref,
        "records": cleaned["records"],
        "rejected_rows": cleaned["rejected_rows"],
        "warnings": cleaned["warnings"],
    }
