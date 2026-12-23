"""Data cleaner and validator for mapped CDR, IPDR, and CAF sheets.

Uses pandas internally and returns plain Python lists of dictionaries.
Does not hash files, touch databases, or run UI/AI logic.
"""

from __future__ import annotations

import datetime as dt
import ipaddress
import math
import re
from typing import Any

import pandas as pd

IST = dt.timezone(dt.timedelta(hours=5, minutes=30))

REQUIRED_FIELDS: dict[str, tuple[str, ...]] = {
    "CDR": ("caller_number", "called_number", "start_time"),
    "IPDR": ("source_ip", "destination_ip", "start_time"),
    "CAF": ("phone_number",),
}

_SCIENTIFIC_RE = re.compile(r"^[+-]?\d+(?:\.\d+)?[eE][+-]?\d+$")
_DIGITS_ONLY_RE = re.compile(r"^\d+$")
_PHONE_SEPARATORS_RE = re.compile(r"[\s\-()\[\]]+")
_PHONE_RE = re.compile(r"^\+?\d{3,15}$")
_IMEI_RE = re.compile(r"^\d{14,16}$")
_IMSI_RE = re.compile(r"^\d{14,15}$")
_ISO_DATE_PREFIX_RE = re.compile(r"^\d{4}-\d{2}-\d{2}(?:$|[T\s])")
_TIME_ONLY_RE = re.compile(r"^\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?$")

# Explicit non-ISO day-first formats (never silently swapped to MM-DD-YYYY).
_NON_ISO_DATETIME_FORMATS: tuple[str, ...] = (
    "%d-%m-%Y %H:%M:%S.%f",
    "%d-%m-%Y %H:%M:%S",
    "%d-%m-%Y %H:%M",
    "%d-%m-%Y %I:%M:%S %p",
    "%d-%m-%Y %I:%M %p",
    "%d/%m/%Y %H:%M:%S.%f",
    "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%d/%m/%Y %I:%M:%S %p",
    "%d/%m/%Y %I:%M %p",
    "%d.%m.%Y %H:%M:%S.%f",
    "%d.%m.%Y %H:%M:%S",
    "%d.%m.%Y %H:%M",
)
_NON_ISO_DATE_FORMATS: tuple[str, ...] = (
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%d.%m.%Y",
)
_TZ_SUFFIX_RE = re.compile(
    r"^(.+\d:\d{2}(?::\d{2}(?:\.\d+)?)?(?:\s*[AaPp][Mm])?)\s*(Z|[+-]\d{2}:?\d{2})$",
    re.IGNORECASE,
)


def _is_missing(value: Any) -> bool:
    """Return True for None, pandas NA/NaN, or blank whitespace strings."""
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    if isinstance(value, str) and value.strip() == "":
        return True
    return False


def _as_raw_text(value: Any) -> str | None:
    """Convert non-missing values to stripped text without repairing format."""
    if _is_missing(value):
        return None
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()


def _is_scientific_notation(text: str) -> bool:
    return bool(_SCIENTIFIC_RE.match(text))


def _make_warning(
    sheet_name: str | None,
    source_row: int | None,
    field: str | None,
    original_value: Any,
    message: str,
) -> dict[str, Any]:
    return {
        "sheet_name": sheet_name,
        "source_row": source_row,
        "field": field,
        "original_value": original_value,
        "message": message,
    }


def _parse_tz(tz_text: str) -> dt.tzinfo | None:
    if tz_text.upper() == "Z":
        return dt.timezone.utc
    sign = 1 if tz_text[0] == "+" else -1
    digits = tz_text[1:].replace(":", "")
    if len(digits) != 4 or not digits.isdigit():
        return None
    hours = int(digits[:2])
    minutes = int(digits[2:])
    if hours > 23 or minutes > 59:
        return None
    return dt.timezone(dt.timedelta(hours=sign * hours, minutes=sign * minutes))


def _parse_datetime_string(raw: str) -> tuple[dt.datetime | None, bool, bool]:
    """Parse ISO dates as ISO and all others strictly as DD-MM-YYYY.

    Returns ``(parsed_datetime_or_none, has_timezone, has_time_component)``.
    """
    text = raw.strip()
    if not text or _is_scientific_notation(text):
        return None, False, False

    if _ISO_DATE_PREFIX_RE.match(text):
        if len(text) == 10:
            try:
                parsed_date = dt.date.fromisoformat(text)
            except ValueError:
                return None, False, False
            return dt.datetime(parsed_date.year, parsed_date.month, parsed_date.day), False, False
        try:
            parsed = dt.datetime.fromisoformat(text)
        except ValueError:
            return None, False, False
        return parsed, parsed.tzinfo is not None, True

    # Non-ISO: parse strictly as day-first (DD-MM-YYYY / DD/MM/YYYY / DD.MM.YYYY).
    tzinfo: dt.tzinfo | None = None
    body = text
    tz_match = _TZ_SUFFIX_RE.match(text)
    if tz_match and tz_match.group(1).strip():
        candidate_tz = _parse_tz(tz_match.group(2))
        if candidate_tz is not None:
            body = tz_match.group(1).strip()
            tzinfo = candidate_tz

    for fmt in _NON_ISO_DATETIME_FORMATS:
        try:
            parsed = dt.datetime.strptime(body, fmt)
            if tzinfo is not None:
                parsed = parsed.replace(tzinfo=tzinfo)
            return parsed, tzinfo is not None, True
        except ValueError:
            continue

    if tzinfo is None:
        for fmt in _NON_ISO_DATE_FORMATS:
            try:
                parsed = dt.datetime.strptime(body, fmt)
                return parsed, False, False
            except ValueError:
                continue

    return None, False, False


def _combine_date_time(
    main_val: Any,
    date_helper: Any,
    time_helper: Any,
    field_name: str,
    sheet_name: str | None,
    source_row: int,
    row_warnings: list[dict[str, Any]],
) -> tuple[str | None, str | None]:
    """Combine optional split date/time helpers into a raw datetime string.

    Returns ``(combined_candidate_or_none, original_value_or_none)``.
    """
    main_text = _as_raw_text(main_val)
    date_text = _as_raw_text(date_helper)
    time_text = _as_raw_text(time_helper)

    if main_text is None and date_text is None and time_text is None:
        return None, None

    if main_text is not None:
        if _TIME_ONLY_RE.match(main_text):
            if date_text is not None:
                combined = f"{date_text} {main_text}"
                return combined, combined
            return main_text, main_text
        if date_text is not None:
            parsed_main, _, _ = _parse_datetime_string(main_text)
            parsed_date, _, _ = _parse_datetime_string(date_text)
            if (
                parsed_main is not None
                and parsed_date is not None
                and parsed_main.date() != parsed_date.date()
            ):
                row_warnings.append(
                    _make_warning(
                        sheet_name,
                        source_row,
                        field_name,
                        f"{date_text} | {main_text}",
                        f"Conflicting separate date '{date_text}' ignored because "
                        f"'{field_name}' already contains full datetime '{main_text}'.",
                    )
                )
        return main_text, main_text

    if date_text is not None and time_text is not None:
        combined = f"{date_text} {time_text}"
        return combined, combined
    if date_text is not None:
        return date_text, date_text
    return time_text, time_text


def _clean_datetime(
    candidate: str | None,
    field_name: str,
    sheet_name: str | None,
    source_row: int,
    row_warnings: list[dict[str, Any]],
    *,
    date_only_without_tz: bool = False,
) -> tuple[str | None, str | None]:
    """Validate and format a date/datetime value.

    Returns ``(cleaned_iso_or_none, error_message_or_none)``.
    """
    if candidate is None:
        return None, None
    if _TIME_ONLY_RE.match(candidate):
        return None, f"Invalid {field_name}: time-only value '{candidate}' has no date."

    parsed, has_tz, has_time = _parse_datetime_string(candidate)
    if parsed is None:
        return None, f"Invalid {field_name}: could not parse '{candidate}'."

    if date_only_without_tz and not has_time and not has_tz:
        return parsed.date().isoformat(), None

    if not has_tz:
        parsed = parsed.replace(tzinfo=IST)
        row_warnings.append(
            _make_warning(
                sheet_name,
                source_row,
                field_name,
                candidate,
                f"No timezone in {field_name} '{candidate}'; assumed +05:30.",
            )
        )

    return parsed.isoformat(timespec="seconds"), None


def _clean_phone(
    value: Any,
    field_name: str,
    sheet_name: str | None = None,
    source_row: int | None = None,
    row_warnings: list[dict[str, Any]] | None = None,
) -> tuple[str | None, str | None]:
    text = _as_raw_text(value)
    if text is None:
        return None, None
    if _is_scientific_notation(text):
        return None, f"Invalid {field_name}: scientific notation '{text}' is not allowed."
    cleaned = _PHONE_SEPARATORS_RE.sub("", text)
    if _is_scientific_notation(cleaned):
        return None, f"Invalid {field_name}: scientific notation '{text}' is not allowed."
    if not _PHONE_RE.match(cleaned):
        return None, f"Invalid {field_name}: '{text}' is not a valid phone number."
    if cleaned != text and row_warnings is not None:
        row_warnings.append(
            _make_warning(
                sheet_name,
                source_row,
                field_name,
                text,
                f"Removed spaces, hyphens, or brackets from {field_name} '{text}' -> '{cleaned}'.",
            )
        )
    return cleaned, None


def _clean_id_digits(
    value: Any, field_name: str, pattern: re.Pattern[str]
) -> tuple[str | None, str | None]:
    text = _as_raw_text(value)
    if text is None:
        return None, None
    if _is_scientific_notation(text):
        return None, f"Invalid {field_name}: scientific notation '{text}' is not allowed."
    if not pattern.match(text):
        return None, f"Invalid {field_name}: '{text}' is invalid."
    return text, None


def _clean_id_text(value: Any, field_name: str) -> tuple[str | None, str | None]:
    text = _as_raw_text(value)
    if text is None:
        return None, None
    if _is_scientific_notation(text):
        return None, f"Invalid {field_name}: scientific notation '{text}' is not allowed."
    return text, None


def _clean_ip(value: Any, field_name: str) -> tuple[str | None, str | None]:
    text = _as_raw_text(value)
    if text is None:
        return None, None
    if _is_scientific_notation(text):
        return None, f"Invalid {field_name}: scientific notation '{text}' is not allowed."
    try:
        ip_obj = ipaddress.ip_address(text)
    except ValueError:
        return None, f"Invalid {field_name}: '{text}' is not a valid IP address."
    return str(ip_obj), None


def _clean_non_neg_int(
    value: Any, field_name: str, *, max_value: int | None = None
) -> tuple[int | None, str | None]:
    text = _as_raw_text(value)
    if text is None:
        return None, None
    if _is_scientific_notation(text):
        return None, f"Invalid {field_name}: scientific notation '{text}' is not allowed."
    if not _DIGITS_ONLY_RE.match(text):
        return None, f"Invalid {field_name}: '{text}' is not a valid non-negative integer."
    num = int(text)
    if max_value is not None and num > max_value:
        return None, f"Invalid {field_name}: '{text}' exceeds maximum {max_value}."
    return num, None


def _clean_plain_text(value: Any) -> str | None:
    return _as_raw_text(value)


def _handle_optional_error(
    error: str | None,
    raw_value: Any,
    field_name: str,
    sheet_name: str | None,
    source_row: int,
    row_warnings: list[dict[str, Any]],
) -> None:
    if error is not None:
        row_warnings.append(
            _make_warning(
                sheet_name,
                source_row,
                field_name,
                raw_value,
                f"{error} Set to None.",
            )
        )


def _clean_cdr_row(
    raw: dict[str, Any], sheet_name: str | None, source_row: int
) -> tuple[dict[str, Any] | None, list[str], list[dict[str, Any]]]:
    row_warnings: list[dict[str, Any]] = []
    reject_reasons: list[str] = []

    caller_number, err = _clean_phone(
        raw.get("caller_number"), "caller_number", sheet_name, source_row, row_warnings
    )
    if caller_number is None:
        reject_reasons.append(err or "Missing required field 'caller_number'.")

    called_number, err = _clean_phone(
        raw.get("called_number"), "called_number", sheet_name, source_row, row_warnings
    )
    if called_number is None:
        reject_reasons.append(err or "Missing required field 'called_number'.")

    start_candidate, start_original = _combine_date_time(
        raw.get("start_time"),
        raw.get("_start_date"),
        raw.get("_start_time"),
        "start_time",
        sheet_name,
        source_row,
        row_warnings,
    )
    start_time, err = _clean_datetime(
        start_candidate, "start_time", sheet_name, source_row, row_warnings
    )
    if start_time is None:
        reject_reasons.append(err or "Missing required field 'start_time'.")

    if reject_reasons:
        return None, reject_reasons, row_warnings

    duration_raw = raw.get("duration_seconds")
    duration_seconds, err = _clean_non_neg_int(duration_raw, "duration_seconds")
    _handle_optional_error(err, duration_raw, "duration_seconds", sheet_name, source_row, row_warnings)

    imei_raw = raw.get("imei")
    imei, err = _clean_id_digits(imei_raw, "imei", _IMEI_RE)
    _handle_optional_error(err, imei_raw, "imei", sheet_name, source_row, row_warnings)

    imsi_raw = raw.get("imsi")
    imsi, err = _clean_id_digits(imsi_raw, "imsi", _IMSI_RE)
    _handle_optional_error(err, imsi_raw, "imsi", sheet_name, source_row, row_warnings)

    cell_id_raw = raw.get("cell_id")
    cell_id, err = _clean_id_text(cell_id_raw, "cell_id")
    _handle_optional_error(err, cell_id_raw, "cell_id", sheet_name, source_row, row_warnings)

    unmapped = raw.get("unmapped_values")
    record: dict[str, Any] = {
        "source_row": source_row,
        "sheet_name": sheet_name,
        "dataset_type": "CDR",
        "caller_number": caller_number,
        "called_number": called_number,
        "start_time": start_time,
        "start_time_original": start_original,
        "duration_seconds": duration_seconds,
        "call_type": _clean_plain_text(raw.get("call_type")),
        "imei": imei,
        "imsi": imsi,
        "cell_id": cell_id,
        "unmapped_values": dict(unmapped) if isinstance(unmapped, dict) else {},
    }
    return record, [], row_warnings


def _clean_ipdr_row(
    raw: dict[str, Any], sheet_name: str | None, source_row: int
) -> tuple[dict[str, Any] | None, list[str], list[dict[str, Any]]]:
    row_warnings: list[dict[str, Any]] = []
    reject_reasons: list[str] = []

    source_ip, err = _clean_ip(raw.get("source_ip"), "source_ip")
    if source_ip is None:
        reject_reasons.append(err or "Missing required field 'source_ip'.")

    destination_ip, err = _clean_ip(raw.get("destination_ip"), "destination_ip")
    if destination_ip is None:
        reject_reasons.append(err or "Missing required field 'destination_ip'.")

    start_candidate, start_original = _combine_date_time(
        raw.get("start_time"),
        raw.get("_start_date"),
        raw.get("_start_time"),
        "start_time",
        sheet_name,
        source_row,
        row_warnings,
    )
    start_time, err = _clean_datetime(
        start_candidate, "start_time", sheet_name, source_row, row_warnings
    )
    if start_time is None:
        reject_reasons.append(err or "Missing required field 'start_time'.")

    if reject_reasons:
        return None, reject_reasons, row_warnings

    sub_raw = raw.get("subscriber_id")
    subscriber_id, err = _clean_id_text(sub_raw, "subscriber_id")
    _handle_optional_error(err, sub_raw, "subscriber_id", sheet_name, source_row, row_warnings)

    sport_raw = raw.get("source_port")
    source_port, err = _clean_non_neg_int(sport_raw, "source_port", max_value=65535)
    _handle_optional_error(err, sport_raw, "source_port", sheet_name, source_row, row_warnings)

    dport_raw = raw.get("destination_port")
    destination_port, err = _clean_non_neg_int(
        dport_raw, "destination_port", max_value=65535
    )
    _handle_optional_error(
        err, dport_raw, "destination_port", sheet_name, source_row, row_warnings
    )

    end_candidate, end_original = _combine_date_time(
        raw.get("end_time"),
        raw.get("_end_date"),
        None,
        "end_time",
        sheet_name,
        source_row,
        row_warnings,
    )
    end_time, err = _clean_datetime(
        end_candidate, "end_time", sheet_name, source_row, row_warnings
    )
    _handle_optional_error(
        err, end_original, "end_time", sheet_name, source_row, row_warnings
    )
    if end_time is not None and start_time is not None:
        start_dt = dt.datetime.fromisoformat(start_time)
        end_dt = dt.datetime.fromisoformat(end_time)
        if end_dt < start_dt:
            row_warnings.append(
                _make_warning(
                    sheet_name,
                    source_row,
                    "end_time",
                    end_original,
                    f"end_time '{end_time}' is before start_time '{start_time}'.",
                )
            )

    up_raw = raw.get("bytes_up")
    bytes_up, err = _clean_non_neg_int(up_raw, "bytes_up")
    _handle_optional_error(err, up_raw, "bytes_up", sheet_name, source_row, row_warnings)

    down_raw = raw.get("bytes_down")
    bytes_down, err = _clean_non_neg_int(down_raw, "bytes_down")
    _handle_optional_error(err, down_raw, "bytes_down", sheet_name, source_row, row_warnings)

    unmapped = raw.get("unmapped_values")
    record: dict[str, Any] = {
        "source_row": source_row,
        "sheet_name": sheet_name,
        "dataset_type": "IPDR",
        "subscriber_id": subscriber_id,
        "source_ip": source_ip,
        "source_port": source_port,
        "destination_ip": destination_ip,
        "destination_port": destination_port,
        "start_time": start_time,
        "start_time_original": start_original,
        "end_time": end_time,
        "end_time_original": end_original,
        "bytes_up": bytes_up,
        "bytes_down": bytes_down,
        "unmapped_values": dict(unmapped) if isinstance(unmapped, dict) else {},
    }
    return record, [], row_warnings


def _clean_caf_row(
    raw: dict[str, Any], sheet_name: str | None, source_row: int
) -> tuple[dict[str, Any] | None, list[str], list[dict[str, Any]]]:
    row_warnings: list[dict[str, Any]] = []
    reject_reasons: list[str] = []

    phone_number, err = _clean_phone(
        raw.get("phone_number"), "phone_number", sheet_name, source_row, row_warnings
    )
    if phone_number is None:
        reject_reasons.append(err or "Missing required field 'phone_number'.")

    if reject_reasons:
        return None, reject_reasons, row_warnings

    act_raw = raw.get("activation_date")
    activation_original = _as_raw_text(act_raw)
    activation_date, err = _clean_datetime(
        activation_original,
        "activation_date",
        sheet_name,
        source_row,
        row_warnings,
        date_only_without_tz=True,
    )
    _handle_optional_error(
        err, activation_original, "activation_date", sheet_name, source_row, row_warnings
    )

    unmapped = raw.get("unmapped_values")
    record: dict[str, Any] = {
        "source_row": source_row,
        "sheet_name": sheet_name,
        "dataset_type": "CAF",
        "phone_number": phone_number,
        "customer_name": _clean_plain_text(raw.get("customer_name")),
        "address": _clean_plain_text(raw.get("address")),
        "activation_date": activation_date,
        "activation_date_original": activation_original,
        "id_type": _clean_plain_text(raw.get("id_type")),
        "unmapped_values": dict(unmapped) if isinstance(unmapped, dict) else {},
    }
    return record, [], row_warnings


def _dataframe_to_records(df: pd.DataFrame) -> list[dict[str, Any]]:
    """Convert a pandas DataFrame into plain Python dicts with None for missing values."""
    if df.empty:
        return []
    cleaned_rows: list[dict[str, Any]] = []
    for raw_dict in df.to_dict(orient="records"):
        normalized: dict[str, Any] = {}
        for key, value in raw_dict.items():
            if isinstance(value, (dict, list)):
                normalized[key] = value
            elif _is_missing(value) and not isinstance(value, str):
                normalized[key] = None
            else:
                normalized[key] = value
        cleaned_rows.append(normalized)
    return cleaned_rows


def clean_sheet(mapped_sheet: dict[str, Any]) -> dict[str, list[dict[str, Any]]]:
    """Clean and validate a single mapped sheet dictionary.

    Uses pandas internally and returns plain lists of dictionaries under
    ``records``, ``rejected_rows``, and ``warnings``.
    """
    sheet_name: str | None = mapped_sheet.get("sheet_name")
    dataset_type: str = mapped_sheet.get("dataset_type", "UNKNOWN")
    raw_rows: list[dict[str, Any]] = mapped_sheet.get("rows", [])

    all_warnings: list[dict[str, Any]] = []
    for msg in mapped_sheet.get("warnings", []):
        all_warnings.append(
            _make_warning(sheet_name, None, None, None, str(msg))
        )

    rejected: list[dict[str, Any]] = []
    accepted: list[dict[str, Any]] = []

    if dataset_type == "UNKNOWN":
        reason = "Unknown dataset type; cannot validate required fields."
        if not raw_rows:
            rejected.append(
                {
                    "sheet_name": sheet_name,
                    "source_row": None,
                    "dataset_type": "UNKNOWN",
                    "reason": reason,
                }
            )
        else:
            df = pd.DataFrame(raw_rows, dtype=object)
            for row in df.to_dict(orient="records"):
                rejected.append(
                    {
                        "sheet_name": row.get("sheet_name", sheet_name),
                        "source_row": row.get("source_row"),
                        "dataset_type": "UNKNOWN",
                        "reason": reason,
                    }
                )
        return {
            "records": [],
            "rejected_rows": _dataframe_to_records(pd.DataFrame(rejected, dtype=object)),
            "warnings": all_warnings,
        }

    if not raw_rows:
        return {"records": [], "rejected_rows": [], "warnings": all_warnings}

    cleaner_fn = {
        "CDR": _clean_cdr_row,
        "IPDR": _clean_ipdr_row,
        "CAF": _clean_caf_row,
    }.get(dataset_type)

    if cleaner_fn is None:
        reason = f"Unsupported dataset type '{dataset_type}'."
        for row in raw_rows:
            rejected.append(
                {
                    "sheet_name": row.get("sheet_name", sheet_name),
                    "source_row": row.get("source_row"),
                    "dataset_type": dataset_type,
                    "reason": reason,
                }
            )
        return {
            "records": [],
            "rejected_rows": _dataframe_to_records(pd.DataFrame(rejected, dtype=object)),
            "warnings": all_warnings,
        }

    df = pd.DataFrame(raw_rows, dtype=object)
    for row in df.to_dict(orient="records"):
        row_sheet = row.get("sheet_name", sheet_name)
        source_row = row.get("source_row")
        record, reasons, row_warnings = cleaner_fn(row, row_sheet, source_row)
        all_warnings.extend(row_warnings)
        if reasons:
            rejected.append(
                {
                    "sheet_name": row_sheet,
                    "source_row": source_row,
                    "dataset_type": dataset_type,
                    "reason": "; ".join(reasons),
                }
            )
        elif record is not None:
            accepted.append(record)

    records_df = pd.DataFrame(accepted, dtype=object)
    rejected_df = pd.DataFrame(rejected, dtype=object)
    return {
        "records": _dataframe_to_records(records_df),
        "rejected_rows": _dataframe_to_records(rejected_df),
        "warnings": all_warnings,
    }


def clean_sheets(
    mapped_sheets: list[dict[str, Any]],
) -> dict[str, list[dict[str, Any]]]:
    """Clean and validate all mapped sheets returned by ``map_sheets``."""
    records: list[dict[str, Any]] = []
    rejected_rows: list[dict[str, Any]] = []
    all_warnings: list[dict[str, Any]] = []

    for mapped_sheet in mapped_sheets:
        cleaned = clean_sheet(mapped_sheet)
        records.extend(cleaned["records"])
        rejected_rows.extend(cleaned["rejected_rows"])
        all_warnings.extend(cleaned["warnings"])

    return {
        "records": records,
        "rejected_rows": rejected_rows,
        "warnings": all_warnings,
    }
