# Evidence Import Integration Guide (for Member 2)

This guide explains how to call the `evidence_import` pipeline and consume its output. The module is read-only on input files and does **not** perform SHA-256 hashing, database writes, UI rendering, or AI analysis.

---

## 1. Quick Start

Run inside `D:\CYBERNIX\nexus-ci` using the project virtual environment:

```python
from evidence_import.pipeline import import_file
from evidence_import.reader import EvidenceImportError

try:
    result = import_file(r"sample_data\cdr_sample.csv", evidence_ref="EV-001")
except EvidenceImportError as exc:
    # File-level failure: missing, unsupported, empty, unreadable, or headerless
    print(f"Import failed: {exc}")
    raise
except ValueError as exc:
    # Invalid caller argument (e.g. blank evidence_ref)
    print(f"Invalid argument: {exc}")
    raise

records = result["records"]
rejected_rows = result["rejected_rows"]
warnings = result["warnings"]
```

---

## 2. Inputs

`import_file(vault_path, evidence_ref)`

| Parameter | Type | Description |
|---|---|---|
| `vault_path` | `str \| os.PathLike[str]` | Path to a `.csv`, `.xlsx`, or `.xls` file. Opened read-only; never modified. |
| `evidence_ref` | `str` | Non-empty caller-supplied identifier for this evidence file (e.g., `"EV-2026-001"`). |

Supported file details:
- **Extensions:** `.csv`, `.xlsx`, `.xls` (case-insensitive).
- **CSV delimiters:** `,`, `;`, `\t`, `|` (auto-selected across rows `1..20`).
- **CSV encodings:** `utf-8`, `utf-8-sig`, `utf-16` (with BOM), `cp1252`. Full-file validation rejects binary/NUL bytes, control characters, `\ufffd`, and invalid sequences.
- **Header detection:** Scans rows `1..20` only; skips metadata and blank lines. Requires at least 2 distinct known `CDR`/`IPDR`/`CAF` column aliases.
- **Excel multi-sheet:** Sheets with no recognizable header row (e.g., cover/notes sheets) are skipped as long as at least one other sheet matches.

---

## 3. Return Structure

`import_file` returns a plain Python `dict` containing plain lists of dictionaries (no DataFrames):

```python
{
    "evidence_ref": str,           # Echoes the supplied evidence_ref
    "records": list[dict],         # Validated, accepted rows across all sheets
    "rejected_rows": list[dict],   # Rows (or empty UNKNOWN sheets) rejected with reason
    "warnings": list[dict],        # Non-fatal warnings (kept separate from rejections)
}
```

### Accepted Record Fields (`result["records"]`)

Every accepted record includes:
- `source_row` (`int`): 1-based row number in the original file (accounts for metadata, blank lines, and quoted multiline CSV fields).
- `sheet_name` (`str | None`): Excel sheet name, or `None` for CSV.
- `dataset_type` (`"CDR" | "IPDR" | "CAF"`).
- `unmapped_values` (`dict[str, str]`): Raw values for any extra or conflicted columns (never silently discarded).

#### `CDR` fields
| Field | Type | Required | Notes |
|---|---|---|---|
| `caller_number` | `str` | Yes | Text, leading zeros kept. Spaces/hyphens/brackets stripped (with warning). Rejects letters & scientific notation. |
| `called_number` | `str` | Yes | Same rules as `caller_number`. |
| `start_time` | `str` | Yes | ISO-8601 `YYYY-MM-DDTHH:MM:SS±HH:MM`. Adds `+05:30` (with warning) if no timezone. |
| `start_time_original` | `str` | — | Raw input (or combined `date time` helper string) before parsing. |
| `duration_seconds` | `int \| None` | No | Non-negative integer. Invalid values become `None` with warning. |
| `call_type` | `str \| None` | No | Trimmed text. |
| `imei` | `str \| None` | No | Text, 14–16 digits, leading zeros kept. Rejects scientific notation (`None` + warning). |
| `imsi` | `str \| None` | No | Text, 14–15 digits, leading zeros kept. Rejects scientific notation (`None` + warning). |
| `cell_id` | `str \| None` | No | Text, leading zeros kept. Rejects scientific notation (`None` + warning). |

#### `IPDR` fields
| Field | Type | Required | Notes |
|---|---|---|---|
| `subscriber_id` | `str \| None` | No | Text, leading zeros kept. Rejects scientific notation (`None` + warning). |
| `source_ip` | `str` | Yes | Validated IPv4 or IPv6 via `ipaddress.ip_address`. |
| `source_port` | `int \| None` | No | Integer `0..65535`. Invalid values become `None` with warning. |
| `destination_ip` | `str` | Yes | Validated IPv4 or IPv6 via `ipaddress.ip_address`. |
| `destination_port` | `int \| None` | No | Integer `0..65535`. Invalid values become `None` with warning. |
| `start_time` | `str` | Yes | ISO-8601 `YYYY-MM-DDTHH:MM:SS±HH:MM`. Adds `+05:30` (with warning) if no timezone. |
| `start_time_original` | `str` | — | Raw input before parsing. |
| `end_time` | `str \| None` | No | ISO-8601 timestamp. Warns (does **not** reject) if `end_time < start_time`. |
| `end_time_original` | `str \| None` | — | Raw input before parsing (kept even when `end_time` is invalidated). |
| `bytes_up` | `int \| None` | No | Non-negative integer. |
| `bytes_down` | `int \| None` | No | Non-negative integer. |

> **Important:** Packet counts (`Packets`, `Packet Count`) and total-byte columns (`Total Bytes`, `Bytes`, `Data Volume`, `Volume`) are **never** mapped to `bytes_up` or `bytes_down`. They trigger an unmapped-column warning and remain in `unmapped_values`.

#### `CAF` fields
| Field | Type | Required | Notes |
|---|---|---|---|
| `phone_number` | `str` | Yes | Mobile/phone variants map here. Spaces/hyphens/brackets stripped (with warning). Rejects letters & scientific notation. |
| `customer_name` | `str \| None` | No | Trimmed text. |
| `address` | `str \| None` | No | Trimmed text. |
| `activation_date` | `str \| None` | No | Date-only stays `YYYY-MM-DD`; datetime gets ISO-8601 with timezone (`+05:30` + warning if naive). |
| `activation_date_original` | `str \| None` | — | Raw input before parsing. |
| `id_type` | `str \| None` | No | Trimmed text. |

### Rejected Rows (`result["rejected_rows"]`)

```python
{
    "sheet_name": str | None,      # Excel sheet name or None for CSV
    "source_row": int | None,      # 1-based row number (None for empty UNKNOWN sheet)
    "dataset_type": str,           # "CDR" | "IPDR" | "CAF" | "UNKNOWN"
    "reason": str,                 # Semicolon-joined rejection reason(s)
}
```

### Warnings (`result["warnings"]`)

```python
{
    "sheet_name": str | None,
    "source_row": int | None,      # None for sheet-level mapper warnings
    "field": str | None,           # Standard field name, or None for sheet-level warnings
    "original_value": Any,         # Offending raw value when applicable
    "message": str,                # Human-readable warning message
}
```

*Note:* The mapper also emits Python `UserWarning`s via `warnings.warn(...)` for unmapped columns, ambiguous column conflicts, and `UNKNOWN` sheets.

---

## 4. Errors vs Rejections vs Warnings

- **Raises `EvidenceImportError`:** file not found, path is a directory, unsupported extension, empty/BOM-only file, unreadable/corrupt/binary file, unreliable text encoding, invalid Excel date serial, or no recognizable header in rows `1..20`.
- **Raises `ValueError`:** blank or non-string `evidence_ref`.
- **Goes to `rejected_rows` (row skipped):** missing or invalid required field (`CDR`: `caller_number`/`called_number`/`start_time`; `IPDR`: `source_ip`/`destination_ip`/`start_time`; `CAF`: `phone_number`), or `UNKNOWN` sheet type (including ties between dataset types).
- **Goes to `warnings` (row still accepted):**
  - Unmapped extra columns or conflicting duplicate columns (left as `None`; raw values preserved in `unmapped_values`).
  - Missing timezone on timestamp (assumed `+05:30`).
  - Spaces, hyphens, or brackets stripped from phone numbers.
  - Invalid optional field (set to `None`; original value recorded).
  - `IPDR` `end_time` earlier than `start_time`.
  - Conflicting separate date helper when main datetime already has a full date.

---

## 5. Date & Number Rules

- **ISO dates (`YYYY-MM-DD...`)** are parsed strictly as ISO.
- **All other dates** are parsed strictly as day-first (`DD-MM-YYYY`, `DD/MM/YYYY`, `DD.MM.YYYY`). `MM-DD-YYYY` is never guessed.
- **Separate date and time columns** (including time-only `start_time` / `end_time` paired with `_start_date` / `_end_date`) are combined automatically. A time-only value with no date is rejected (required) or set to `None` + warned (optional).
- **Scientific notation** (e.g., `9.19E+11`, `1.23E+14`, `4.04E+14`) is **never repaired**; it is treated as invalid.

---

## 6. Sample Data

Synthetic test files (100% fake data, including valid and invalid rows) are in `sample_data/`:
- `cdr_sample.csv` / `cdr_sample.xlsx`
- `ipdr_sample.csv` / `ipdr_sample.xlsx`
- `caf_sample.csv` / `caf_sample.xlsx`

---

## 7. Known Limitations

- **Real binary `.xls` files** have only been verified with mocked `xlrd` workbooks and corrupt `.xls` inputs (no `.xls` writer is installed in `.venv`).
- **`.xls` custom zero-padded numeric formats** are not read because `xlrd` runs with `formatting_info=False` to save memory; only text-formatted cells keep leading zeros in `.xls`.
- **Mixed-encoding CSVs** combining valid UTF-8 sequences with stray `cp1252` bytes may fall back to `cp1252` without raising.
- **Exact normalized column aliases only** — operator-specific names outside the alias tables remain unmapped (reported via warnings and kept in `unmapped_values`).
- **Date formats** like two-digit years (`05-01-26`) or month names (`05-Jan-2026`) are rejected rather than guessed.
- **Phone length** accepts optional leading `+` and `3..15` digits after stripping spaces, hyphens, and brackets; other punctuation (e.g., `.` or `/`) and letters are rejected.
- **Memory:** Very large multi-hundred-MB files have not been benchmarked on the target `3.88 GB` RAM machine.
- **No SHA-256 / DB / UI / AI** is included in this package by design; Member 2 should handle evidence hashing and SQLite persistence around `import_file`.
