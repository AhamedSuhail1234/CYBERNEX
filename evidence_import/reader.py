"""Read-only file reader for CDR, IPDR, and CAF evidence files.

Supports .csv, .xlsx, and .xls files without modifying inputs or cleaning values.
"""

from __future__ import annotations

import codecs
import csv
import datetime as dt
import os
import re
import struct
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException
import xlrd
from xlrd.biffh import XLRDError

SUPPORTED_EXTENSIONS: frozenset[str] = frozenset({".csv", ".xlsx", ".xls"})
SUPPORTED_CSV_DELIMITERS: tuple[str, ...] = (",", ";", "\t", "|")
MAX_HEADER_SCAN_ROWS: int = 20
MIN_HEADER_MATCHES: int = 2
_CSV_CHUNK_SIZE: int = 65536
_DISALLOWED_CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffd]")

_NORMALIZE_RE = re.compile(r"[^a-z0-9]+")
_ZERO_PAD_FMT_RE = re.compile(r"^0+$")

# Normalized column names and common telecom variants for CDR, IPDR, and CAF files.
_KNOWN_HEADER_ALIASES: frozenset[str] = frozenset(
    {
        # --- CDR (Call Detail Record) ---
        "calling no",
        "calling number",
        "calling num",
        "calling party",
        "calling party no",
        "calling party number",
        "calling party num",
        "a party",
        "a party no",
        "a party number",
        "a number",
        "a no",
        "caller",
        "caller no",
        "caller number",
        "caller id",
        "originating no",
        "originating number",
        "source no",
        "source number",
        "msisdn",
        "target no",
        "target number",
        "mobile no",
        "mobile number",
        "phone no",
        "phone number",
        "service no",
        "service number",
        "subscriber no",
        "subscriber number",
        "called no",
        "called number",
        "called num",
        "called party",
        "called party no",
        "called party number",
        "called party num",
        "b party",
        "b party no",
        "b party number",
        "b number",
        "b no",
        "destination no",
        "destination number",
        "terminating no",
        "terminating number",
        "other party",
        "dialed no",
        "dialed number",
        "dialled no",
        "dialled number",
        "call date",
        "call time",
        "call date time",
        "call datetime",
        "date",
        "time",
        "date time",
        "datetime",
        "timestamp",
        "start date",
        "start time",
        "start date time",
        "start datetime",
        "end date",
        "end time",
        "end date time",
        "end datetime",
        "duration",
        "call duration",
        "dur",
        "duration sec",
        "duration secs",
        "duration seconds",
        "call type",
        "service type",
        "direction",
        "call direction",
        "event type",
        "record type",
        "toc",
        "type of call",
        "call status",
        "roaming",
        "roaming circle",
        "circle",
        "imei",
        "calling imei",
        "called imei",
        "a imei",
        "b imei",
        "first imei",
        "last imei",
        "imsi",
        "calling imsi",
        "called imsi",
        "a imsi",
        "b imsi",
        "cell id",
        "first cell id",
        "last cell id",
        "first cgi",
        "last cgi",
        "cgi",
        "lac",
        "ci",
        "tac",
        "tower id",
        "bts id",
        "cell location",
        "site id",
        "site address",
        "location",
        "azimuth",
        "latitude",
        "longitude",
        "lat",
        "lon",
        "lng",
        "smsc",
        "smsc no",
        "smsc number",
        "lrn",
        "trunk",
        "in trunk",
        "out trunk",
        "operator",
        "service provider",
        "tsp",
        # --- IPDR (Internet Protocol Detail Record) ---
        "source ip",
        "src ip",
        "public ip",
        "private ip",
        "translated ip",
        "nat ip",
        "destination ip",
        "dst ip",
        "dest ip",
        "ip address",
        "ip",
        "client ip",
        "server ip",
        "user ip",
        "framed ip",
        "assigned ip",
        "pgw ip",
        "ggsn ip",
        "nas ip",
        "source port",
        "src port",
        "public port",
        "private port",
        "translated port",
        "nat port",
        "destination port",
        "dst port",
        "dest port",
        "nas port",
        "port",
        "protocol",
        "session id",
        "session start",
        "session end",
        "session start time",
        "session end time",
        "start timestamp",
        "end timestamp",
        "access start time",
        "access end time",
        "uplink",
        "downlink",
        "uplink volume",
        "downlink volume",
        "upload",
        "download",
        "bytes",
        "bytes sent",
        "bytes received",
        "bytes up",
        "bytes down",
        "total volume",
        "data volume",
        "volume",
        "packets",
        "apn",
        "rat",
        "rat type",
        "user id",
        "username",
        "calling station id",
        "url",
        "domain",
        "sni",
        "mac address",
        "mac",
        # --- CAF (Customer Application Form) ---
        "caf id",
        "caf no",
        "caf number",
        "form no",
        "form number",
        "application no",
        "application number",
        "subscriber name",
        "customer name",
        "name",
        "full name",
        "applicant name",
        "father name",
        "father s name",
        "husband name",
        "guardian name",
        "care of",
        "c o",
        "dob",
        "date of birth",
        "gender",
        "address",
        "present address",
        "permanent address",
        "billing address",
        "correspondence address",
        "installation address",
        "local address",
        "pin code",
        "pincode",
        "postal code",
        "city",
        "district",
        "state",
        "nationality",
        "id proof",
        "id type",
        "id no",
        "id number",
        "poi",
        "poi type",
        "poi no",
        "poa",
        "poa type",
        "poa no",
        "address proof",
        "document type",
        "document no",
        "alternate no",
        "alternate number",
        "alt mobile",
        "contact no",
        "contact number",
        "email",
        "email id",
        "activation date",
        "date of activation",
        "doa",
        "connection date",
        "connection type",
        "plan",
        "tariff",
        "account no",
        "account number",
        "customer id",
        "sim no",
        "sim number",
        "iccid",
        "pos code",
        "pos name",
        "agent code",
        "retailer name",
        "status",
        "connection status",
        "operator name",
    }
)


class EvidenceImportError(Exception):
    """Raised when an evidence file cannot be read or parsed."""


@dataclass(frozen=True)
class SourceRow:
    """A single raw data row paired with its 1-based row number in the source file."""

    source_row: int
    values: dict[str, str]


@dataclass(frozen=True)
class SheetData:
    """Raw contents read from a single sheet (or CSV file when sheet_name is None)."""

    sheet_name: str | None
    header_row: int
    headers: list[str]
    rows: list[SourceRow]


def _normalize_header(text: str) -> str:
    """Normalize a header cell strictly for matching against known column names."""
    return _NORMALIZE_RE.sub(" ", text.lower()).strip()


def _cell_to_text(value: Any, number_format: str | None = None) -> str:
    """Convert a cell value to text while preserving leading zeros."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        if number_format and _ZERO_PAD_FMT_RE.match(number_format):
            return f"{value:0{len(number_format)}d}"
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            int_val = int(value)
            if number_format and _ZERO_PAD_FMT_RE.match(number_format):
                return f"{int_val:0{len(number_format)}d}"
            return str(int_val)
        return str(value)
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, dt.date):
        return f"{value.isoformat()} 00:00:00"
    if isinstance(value, dt.time):
        return value.strftime("%H:%M:%S")
    return str(value)


def _match_header_score(cells: list[str]) -> int:
    """Count distinct known CDR, IPDR, or CAF column names in a row."""
    matched: set[str] = set()
    for cell in cells:
        norm = _normalize_header(cell)
        if norm and norm in _KNOWN_HEADER_ALIASES:
            matched.add(norm)
    return len(matched)


def _find_header_index(candidate_rows: list[tuple[int, list[str]]]) -> tuple[int, int] | None:
    """Find the best matching header row within the scanned rows.

    Returns (list_index, source_row_number) or None if no row meets the threshold.
    """
    best_idx: int | None = None
    best_row_num: int = -1
    best_score: int = 0

    for idx, (source_row, cells) in enumerate(candidate_rows):
        if source_row > MAX_HEADER_SCAN_ROWS:
            break
        score = _match_header_score(cells)
        if score >= MIN_HEADER_MATCHES and score > best_score:
            best_score = score
            best_idx = idx
            best_row_num = source_row

    if best_idx is None:
        return None
    return best_idx, best_row_num


def _build_column_keys(raw_headers: list[str]) -> tuple[list[str], list[str]]:
    """Build original header list and collision-free mapping keys."""
    # Trim only trailing blank cells from the header row.
    end = len(raw_headers)
    while end > 0 and raw_headers[end - 1].strip() == "":
        end -= 1
    headers = raw_headers[:end]

    keys: list[str] = []
    used_keys: set[str] = set()
    for col_idx, raw_name in enumerate(headers, start=1):
        base = raw_name if raw_name.strip() != "" else f"column_{col_idx}"
        candidate = base
        suffix = 2
        while candidate in used_keys:
            candidate = f"{base}__{suffix}"
            suffix += 1
        used_keys.add(candidate)
        keys.append(candidate)
    return headers, keys


def _row_to_source_row(
    source_row: int,
    cells: list[str],
    keys: list[str],
) -> SourceRow | None:
    """Map raw text cells to header keys; return None if the row is completely blank."""
    if not any(cell.strip() != "" for cell in cells):
        return None

    values: dict[str, str] = {}
    for idx, key in enumerate(keys):
        values[key] = cells[idx] if idx < len(cells) else ""

    # Preserve extra values if a data row extends past the header width.
    if len(cells) > len(keys):
        for idx in range(len(keys), len(cells)):
            if cells[idx].strip() != "":
                extra_key = f"column_{idx + 1}"
                if extra_key in values:
                    suffix = 2
                    while f"{extra_key}__{suffix}" in values:
                        suffix += 1
                    extra_key = f"{extra_key}__{suffix}"
                values[extra_key] = cells[idx]

    return SourceRow(source_row=source_row, values=values)


def _extract_sheet_data(
    sheet_name: str | None,
    raw_rows: list[tuple[int, list[str]]],
    path: Path,
) -> tuple[SheetData | None, bool]:
    """Extract SheetData from (source_row, cells) pairs.

    Returns (sheet_data_or_none, has_any_non_blank_content).
    """
    has_content = any(
        any(cell.strip() != "" for cell in cells) for _, cells in raw_rows
    )
    if not has_content:
        return None, False

    scan_rows = [item for item in raw_rows if item[0] <= MAX_HEADER_SCAN_ROWS]
    header_match = _find_header_index(scan_rows)
    if header_match is None:
        return None, True

    header_scan_idx, header_row_num = header_match
    header_cells = scan_rows[header_scan_idx][1]
    headers, keys = _build_column_keys(header_cells)

    data_rows: list[SourceRow] = []
    for source_row, cells in raw_rows:
        if source_row <= header_row_num:
            continue
        mapped = _row_to_source_row(source_row, cells, keys)
        if mapped is not None:
            data_rows.append(mapped)

    return (
        SheetData(
            sheet_name=sheet_name,
            header_row=header_row_num,
            headers=headers,
            rows=data_rows,
        ),
        True,
    )


def _validate_csv_encoding(
    path: Path, encoding: str
) -> tuple[bool, bool, str | None, bool]:
    """Validate an entire CSV stream under the given encoding without loading it into RAM.

    Returns (is_valid, has_non_whitespace_content, error_reason, is_content_error).
    """
    decoder = codecs.getincrementaldecoder(encoding)(errors="strict")
    has_content = False
    try:
        with open(path, "rb") as fh:
            while True:
                chunk = fh.read(_CSV_CHUNK_SIZE)
                if not chunk:
                    text = decoder.decode(b"", final=True)
                else:
                    text = decoder.decode(chunk, final=False)
                if text:
                    if _DISALLOWED_CONTROL_RE.search(text):
                        return (
                            False,
                            has_content,
                            "decoded text contains control or replacement characters",
                            True,
                        )
                    if not has_content and text.strip() != "":
                        has_content = True
                if not chunk:
                    break
    except UnicodeDecodeError as exc:
        return False, has_content, str(exc), False
    except OSError as exc:
        raise EvidenceImportError(f"Could not read '{path.name}': {exc}") from exc

    return True, has_content, None, False


def _detect_csv_encoding(path: Path) -> tuple[str, bool]:
    """Detect a reliable CSV encoding among utf-8, utf-8-sig, utf-16, and cp1252.

    Returns (encoding, has_non_whitespace_content).
    """
    try:
        with open(path, "rb") as fh:
            prefix = fh.read(4)
    except OSError as exc:
        raise EvidenceImportError(f"Could not read '{path.name}': {exc}") from exc

    if prefix.startswith(b"\xef\xbb\xbf"):
        candidates: tuple[str, ...] = ("utf-8-sig",)
    elif prefix.startswith((b"\xff\xfe", b"\xfe\xff")):
        candidates = ("utf-16",)
    else:
        candidates = ("utf-8", "cp1252")

    reasons: list[str] = []
    for encoding in candidates:
        valid, has_content, reason, is_content_error = _validate_csv_encoding(
            path, encoding
        )
        if valid:
            return encoding, has_content
        reasons.append(f"{encoding}: {reason}")
        if is_content_error:
            # Valid bytes under this encoding already contain unreliable characters;
            # do not fall back to a looser single-byte encoding like cp1252.
            break

    detail = "; ".join(reasons)
    raise EvidenceImportError(
        f"File '{path.name}' is unreadable: reliable text decoding failed ({detail})."
    )


def _select_csv_delimiter(path: Path, encoding: str) -> str:
    """Choose the best CSV delimiter from comma, semicolon, tab, and pipe."""
    best_delim = ","
    best_score = 0

    for delim in SUPPORTED_CSV_DELIMITERS:
        try:
            with open(path, "r", encoding=encoding, newline="") as fh:
                reader = csv.reader(fh, delimiter=delim)
                prev_line = 0
                delim_best = 0
                for row in reader:
                    source_row = prev_line + 1
                    prev_line = reader.line_num
                    if source_row > MAX_HEADER_SCAN_ROWS:
                        break
                    score = _match_header_score(row)
                    if score > delim_best:
                        delim_best = score
        except csv.Error:
            continue
        except OSError as exc:
            raise EvidenceImportError(
                f"Could not read CSV file '{path.name}': {exc}"
            ) from exc

        if delim_best >= MIN_HEADER_MATCHES and delim_best > best_score:
            best_score = delim_best
            best_delim = delim

    return best_delim


def _read_csv(path: Path) -> list[SheetData]:
    """Read a CSV file strictly in read-only mode."""
    encoding, has_stream_content = _detect_csv_encoding(path)
    if not has_stream_content:
        raise EvidenceImportError(f"File '{path.name}' is empty.")

    delimiter = _select_csv_delimiter(path, encoding)
    raw_rows: list[tuple[int, list[str]]] = []

    try:
        with open(path, "r", encoding=encoding, newline="") as fh:
            reader = csv.reader(fh, delimiter=delimiter)
            prev_line = 0
            for row in reader:
                source_row = prev_line + 1
                prev_line = reader.line_num
                raw_rows.append((source_row, row))
    except UnicodeDecodeError as exc:
        raise EvidenceImportError(
            f"File '{path.name}' is unreadable: text decoding failed ({exc})."
        ) from exc
    except (csv.Error, OSError) as exc:
        raise EvidenceImportError(f"Could not read CSV file '{path.name}': {exc}") from exc

    sheet_data, has_content = _extract_sheet_data(None, raw_rows, path)
    if not has_content:
        raise EvidenceImportError(f"File '{path.name}' is empty.")
    if sheet_data is None:
        raise EvidenceImportError(
            f"No recognizable CDR, IPDR, or CAF header row found in the first "
            f"{MAX_HEADER_SCAN_ROWS} rows of '{path.name}'."
        )
    return [sheet_data]


def _read_xlsx(path: Path) -> list[SheetData]:
    """Read an .xlsx workbook strictly in read-only mode."""
    results: list[SheetData] = []
    any_content = False

    try:
        with open(path, "rb") as fh:
            workbook = openpyxl.load_workbook(fh, read_only=True, data_only=True)
            try:
                if not workbook.sheetnames:
                    raise EvidenceImportError(f"Workbook '{path.name}' contains no sheets.")

                for sheet_name in workbook.sheetnames:
                    ws = workbook[sheet_name]
                    raw_rows: list[tuple[int, list[str]]] = []
                    for row_num, row_cells in enumerate(ws.iter_rows(), start=1):
                        text_cells = [
                            _cell_to_text(
                                cell.value,
                                getattr(cell, "number_format", None),
                            )
                            for cell in row_cells
                        ]
                        raw_rows.append((row_num, text_cells))

                    sheet_data, has_content = _extract_sheet_data(
                        sheet_name, raw_rows, path
                    )
                    if has_content:
                        any_content = True
                    if sheet_data is not None:
                        results.append(sheet_data)
            finally:
                workbook.close()
    except EvidenceImportError:
        raise
    except (InvalidFileException, zipfile.BadZipFile, ET.ParseError, KeyError, ValueError, OSError) as exc:
        raise EvidenceImportError(
            f"Could not read Excel file '{path.name}': {exc}"
        ) from exc

    if not any_content:
        raise EvidenceImportError(f"File '{path.name}' is empty.")
    if not results:
        raise EvidenceImportError(
            f"No recognizable CDR, IPDR, or CAF header row found in the first "
            f"{MAX_HEADER_SCAN_ROWS} rows of any sheet in '{path.name}'."
        )
    return results


def _xlrd_cell_to_text(cell: xlrd.sheet.Cell, datemode: int) -> str:
    """Convert an xlrd cell object to text while preserving leading zeros."""
    ctype = cell.ctype
    if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return ""
    if ctype == xlrd.XL_CELL_TEXT:
        return str(cell.value)
    if ctype == xlrd.XL_CELL_NUMBER:
        return _cell_to_text(cell.value)
    if ctype == xlrd.XL_CELL_DATE:
        try:
            parsed = xlrd.xldate_as_datetime(cell.value, datemode)
        except (XLRDError, ValueError, OverflowError) as exc:
            raise EvidenceImportError(
                f"Invalid Excel date serial value '{cell.value}': {exc}"
            ) from exc
        return parsed.strftime("%Y-%m-%d %H:%M:%S")
    if ctype == xlrd.XL_CELL_BOOLEAN:
        return "TRUE" if cell.value else "FALSE"
    if ctype == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(cell.value, "")
    return str(cell.value)


def _read_xls(path: Path) -> list[SheetData]:
    """Read a legacy .xls workbook strictly in read-only mode."""
    results: list[SheetData] = []
    any_content = False

    try:
        workbook = xlrd.open_workbook(filename=str(path), on_demand=True)
        try:
            sheet_names = workbook.sheet_names()
            if not sheet_names:
                raise EvidenceImportError(f"Workbook '{path.name}' contains no sheets.")

            for sheet_name in sheet_names:
                sheet = workbook.sheet_by_name(sheet_name)
                try:
                    raw_rows: list[tuple[int, list[str]]] = []
                    for row_idx in range(sheet.nrows):
                        text_cells = [
                            _xlrd_cell_to_text(
                                sheet.cell(row_idx, col_idx),
                                workbook.datemode,
                            )
                            for col_idx in range(sheet.ncols)
                        ]
                        raw_rows.append((row_idx + 1, text_cells))
                finally:
                    workbook.unload_sheet(sheet_name)

                sheet_data, has_content = _extract_sheet_data(
                    sheet_name, raw_rows, path
                )
                if has_content:
                    any_content = True
                if sheet_data is not None:
                    results.append(sheet_data)
        finally:
            workbook.release_resources()
    except EvidenceImportError:
        raise
    except (XLRDError, OSError, ValueError, struct.error, IndexError) as exc:
        raise EvidenceImportError(
            f"Could not read legacy Excel file '{path.name}': {exc}"
        ) from exc

    if not any_content:
        raise EvidenceImportError(f"File '{path.name}' is empty.")
    if not results:
        raise EvidenceImportError(
            f"No recognizable CDR, IPDR, or CAF header row found in the first "
            f"{MAX_HEADER_SCAN_ROWS} rows of any sheet in '{path.name}'."
        )
    return results


def read_file(vault_path: str | os.PathLike[str]) -> list[SheetData]:
    """Read a CDR, IPDR, or CAF evidence file without modifying it.

    Args:
        vault_path: Path to a .csv, .xlsx, or .xls file.

    Returns:
        A list of SheetData objects (one per sheet containing a detected header
        row). For CSV files, SheetData.sheet_name is None.

    Raises:
        EvidenceImportError: If the file is missing, unreadable, unsupported,
            empty, or has no recognizable header row within the first 20 rows.
    """
    path = Path(vault_path)
    if not path.exists():
        raise EvidenceImportError(f"File not found: '{path}'.")
    if not path.is_file():
        raise EvidenceImportError(f"Path is not a file: '{path}'.")

    ext = path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        supported = ", ".join(sorted(SUPPORTED_EXTENSIONS))
        raise EvidenceImportError(
            f"Unsupported file type '{ext or '<none>'}' for '{path.name}'. "
            f"Supported types: {supported}."
        )

    try:
        file_size = path.stat().st_size
    except OSError as exc:
        raise EvidenceImportError(f"Could not access '{path.name}': {exc}") from exc

    if file_size == 0:
        raise EvidenceImportError(f"File '{path.name}' is empty.")

    if ext == ".csv":
        return _read_csv(path)
    if ext == ".xlsx":
        return _read_xlsx(path)
    return _read_xls(path)
