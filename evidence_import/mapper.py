"""Schema detection and column mapper for parsed evidence sheets.

Accepts the output of ``evidence_import.reader.read_file`` (``list[SheetData]``).
Performs no value cleaning, normalization of row contents, or row rejection.
"""

from __future__ import annotations

import re
import warnings
from typing import Any

from .reader import SheetData

DATASET_TYPES: tuple[str, ...] = ("CDR", "IPDR", "CAF", "UNKNOWN")

_NORMALIZE_RE = re.compile(r"[^a-z0-9]+")

# Agreed standard fields per dataset type.
STANDARD_FIELDS: dict[str, tuple[str, ...]] = {
    "CDR": (
        "caller_number",
        "called_number",
        "start_time",
        "duration_seconds",
        "call_type",
        "imei",
        "imsi",
        "cell_id",
    ),
    "IPDR": (
        "subscriber_id",
        "source_ip",
        "source_port",
        "destination_ip",
        "destination_port",
        "start_time",
        "end_time",
        "bytes_up",
        "bytes_down",
    ),
    "CAF": (
        "phone_number",
        "customer_name",
        "address",
        "activation_date",
        "id_type",
    ),
}

# Temporary helper fields kept solely so the cleaning stage can combine split date/time.
TEMP_HELPER_FIELDS: dict[str, tuple[str, ...]] = {
    "CDR": ("_start_date", "_start_time"),
    "IPDR": ("_start_date", "_start_time", "_end_date"),
    "CAF": (),
}

# Exact normalized header alias -> standard or temporary helper field name.
FIELD_ALIASES: dict[str, dict[str, str]] = {
    "CDR": {
        "calling no": "caller_number",
        "calling number": "caller_number",
        "calling num": "caller_number",
        "calling party": "caller_number",
        "calling party no": "caller_number",
        "calling party number": "caller_number",
        "calling party num": "caller_number",
        "a party": "caller_number",
        "a party no": "caller_number",
        "a party number": "caller_number",
        "a number": "caller_number",
        "a no": "caller_number",
        "caller": "caller_number",
        "caller no": "caller_number",
        "caller number": "caller_number",
        "caller id": "caller_number",
        "originating no": "caller_number",
        "originating number": "caller_number",
        "source no": "caller_number",
        "source number": "caller_number",
        "msisdn": "caller_number",
        "target no": "caller_number",
        "target number": "caller_number",
        "mobile no": "caller_number",
        "mobile number": "caller_number",
        "phone no": "caller_number",
        "phone number": "caller_number",
        "service no": "caller_number",
        "service number": "caller_number",
        "subscriber no": "caller_number",
        "subscriber number": "caller_number",
        "called no": "called_number",
        "called number": "called_number",
        "called num": "called_number",
        "called party": "called_number",
        "called party no": "called_number",
        "called party number": "called_number",
        "called party num": "called_number",
        "b party": "called_number",
        "b party no": "called_number",
        "b party number": "called_number",
        "b number": "called_number",
        "b no": "called_number",
        "destination no": "called_number",
        "destination number": "called_number",
        "terminating no": "called_number",
        "terminating number": "called_number",
        "other party": "called_number",
        "dialed no": "called_number",
        "dialed number": "called_number",
        "dialled no": "called_number",
        "dialled number": "called_number",
        "call date time": "start_time",
        "call datetime": "start_time",
        "date time": "start_time",
        "datetime": "start_time",
        "timestamp": "start_time",
        "start date time": "start_time",
        "start datetime": "start_time",
        "start timestamp": "start_time",
        "start time": "start_time",
        # Separate date/time columns kept as temporary helpers for cleaning.
        "call date": "_start_date",
        "date": "_start_date",
        "start date": "_start_date",
        "call time": "_start_time",
        "time": "_start_time",
        "duration": "duration_seconds",
        "call duration": "duration_seconds",
        "dur": "duration_seconds",
        "duration sec": "duration_seconds",
        "duration secs": "duration_seconds",
        "duration seconds": "duration_seconds",
        "call type": "call_type",
        "service type": "call_type",
        "direction": "call_type",
        "call direction": "call_type",
        "event type": "call_type",
        "record type": "call_type",
        "toc": "call_type",
        "type of call": "call_type",
        "call status": "call_type",
        "imei": "imei",
        "calling imei": "imei",
        "a imei": "imei",
        "first imei": "imei",
        "imsi": "imsi",
        "calling imsi": "imsi",
        "a imsi": "imsi",
        "cell id": "cell_id",
        "first cell id": "cell_id",
        "cgi": "cell_id",
        "first cgi": "cell_id",
        "tower id": "cell_id",
        "bts id": "cell_id",
        "site id": "cell_id",
    },
    "IPDR": {
        "subscriber id": "subscriber_id",
        "user id": "subscriber_id",
        "username": "subscriber_id",
        "msisdn": "subscriber_id",
        "mobile no": "subscriber_id",
        "mobile number": "subscriber_id",
        "calling no": "subscriber_id",
        "calling number": "subscriber_id",
        "subscriber no": "subscriber_id",
        "subscriber number": "subscriber_id",
        "phone no": "subscriber_id",
        "phone number": "subscriber_id",
        "target no": "subscriber_id",
        "target number": "subscriber_id",
        "calling station id": "subscriber_id",
        "source ip": "source_ip",
        "src ip": "source_ip",
        "ip address": "source_ip",
        "ip": "source_ip",
        "client ip": "source_ip",
        "user ip": "source_ip",
        "framed ip": "source_ip",
        "assigned ip": "source_ip",
        "source port": "source_port",
        "src port": "source_port",
        "destination ip": "destination_ip",
        "dst ip": "destination_ip",
        "dest ip": "destination_ip",
        "server ip": "destination_ip",
        "destination port": "destination_port",
        "dst port": "destination_port",
        "dest port": "destination_port",
        "port": "destination_port",
        "session start": "start_time",
        "session start time": "start_time",
        "start timestamp": "start_time",
        "access start time": "start_time",
        "start date time": "start_time",
        "start datetime": "start_time",
        "date time": "start_time",
        "datetime": "start_time",
        "timestamp": "start_time",
        "start time": "start_time",
        # Separate date/time columns kept as temporary helpers for cleaning.
        "start date": "_start_date",
        "date": "_start_date",
        "time": "_start_time",
        "session end": "end_time",
        "session end time": "end_time",
        "end timestamp": "end_time",
        "access end time": "end_time",
        "end date time": "end_time",
        "end datetime": "end_time",
        "end time": "end_time",
        "end date": "_end_date",
        # Only directional byte counts map to bytes_up / bytes_down.
        # Packet counts and total-byte columns are intentionally left unmapped.
        "bytes up": "bytes_up",
        "bytes sent": "bytes_up",
        "uplink": "bytes_up",
        "uplink bytes": "bytes_up",
        "uplink volume": "bytes_up",
        "upload": "bytes_up",
        "upload bytes": "bytes_up",
        "bytes down": "bytes_down",
        "bytes received": "bytes_down",
        "downlink": "bytes_down",
        "downlink bytes": "bytes_down",
        "downlink volume": "bytes_down",
        "download": "bytes_down",
        "download bytes": "bytes_down",
    },
    "CAF": {
        "phone no": "phone_number",
        "phone number": "phone_number",
        "mobile no": "phone_number",
        "mobile number": "phone_number",
        "msisdn": "phone_number",
        "service no": "phone_number",
        "service number": "phone_number",
        "subscriber no": "phone_number",
        "subscriber number": "phone_number",
        "calling no": "phone_number",
        "calling number": "phone_number",
        "customer name": "customer_name",
        "subscriber name": "customer_name",
        "name": "customer_name",
        "full name": "customer_name",
        "applicant name": "customer_name",
        "address": "address",
        "present address": "address",
        "billing address": "address",
        "correspondence address": "address",
        "installation address": "address",
        "local address": "address",
        "activation date": "activation_date",
        "date of activation": "activation_date",
        "doa": "activation_date",
        "connection date": "activation_date",
        "id type": "id_type",
        "id proof": "id_type",
        "id proof type": "id_type",
        "poi": "id_type",
        "poi type": "id_type",
        "document type": "id_type",
    },
}

# Distinctive normalized header aliases used solely for dataset_type detection.
# Extra columns listed here (e.g. public_ip, protocol, caf_id, total_bytes, packets)
# help detect the dataset type while still remaining unmapped in the output.
_DETECTION_SIGNALS: dict[str, frozenset[str]] = {
    "CDR": frozenset(
        {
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
            "call date time",
            "call datetime",
            "call date",
            "call time",
            "call type",
            "call direction",
            "toc",
            "type of call",
            "call status",
            "called imei",
            "called imsi",
            "cell id",
            "first cell id",
            "last cell id",
            "cgi",
            "first cgi",
            "last cgi",
            "tower id",
            "bts id",
            "lac",
            "ci",
            "smsc",
            "smsc no",
            "smsc number",
        }
    ),
    "IPDR": frozenset(
        {
            "source ip",
            "src ip",
            "ip address",
            "ip",
            "client ip",
            "user ip",
            "framed ip",
            "assigned ip",
            "public ip",
            "private ip",
            "nat ip",
            "translated ip",
            "source port",
            "src port",
            "public port",
            "private port",
            "translated port",
            "nat port",
            "destination ip",
            "dst ip",
            "dest ip",
            "server ip",
            "destination port",
            "dst port",
            "dest port",
            "port",
            "protocol",
            "session id",
            "session start",
            "session start time",
            "session end",
            "session end time",
            "bytes up",
            "bytes sent",
            "uplink",
            "uplink bytes",
            "uplink volume",
            "upload",
            "upload bytes",
            "bytes down",
            "bytes received",
            "downlink",
            "downlink bytes",
            "downlink volume",
            "download",
            "download bytes",
            "bytes",
            "total bytes",
            "total volume",
            "data volume",
            "volume",
            "packets",
            "packet count",
            "apn",
            "rat",
            "rat type",
            "nas ip",
            "pgw ip",
            "ggsn ip",
            "nas port",
            "url",
            "domain",
            "sni",
            "mac address",
            "mac",
        }
    ),
    "CAF": frozenset(
        {
            "caf id",
            "caf no",
            "caf number",
            "form no",
            "form number",
            "application no",
            "application number",
            "customer name",
            "subscriber name",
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
            "id type",
            "id proof",
            "id proof type",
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
            "activation date",
            "date of activation",
            "doa",
            "connection date",
            "sim no",
            "sim number",
            "iccid",
            "pos code",
            "pos name",
            "agent code",
            "retailer name",
        }
    ),
}


def _normalize_header(text: str) -> str:
    """Normalize a header label solely for alias lookup."""
    return _NORMALIZE_RE.sub(" ", text.lower()).strip()


def _header_key_pairs(sheet: SheetData) -> list[tuple[str, str]]:
    """Pair each reader-assigned row key with its original header label."""
    pairs: list[tuple[str, str]] = []
    used_keys: set[str] = set()

    for col_idx, raw_name in enumerate(sheet.headers, start=1):
        base = raw_name if raw_name.strip() != "" else f"column_{col_idx}"
        candidate = base
        suffix = 2
        while candidate in used_keys:
            candidate = f"{base}__{suffix}"
            suffix += 1
        used_keys.add(candidate)
        pairs.append((candidate, raw_name))

    # Include any extra keys present only on data rows beyond header width.
    for row in sheet.rows:
        for key in row.values:
            if key not in used_keys:
                used_keys.add(key)
                pairs.append((key, ""))

    return pairs


def _match_type_fields(
    pairs: list[tuple[str, str]], dataset_type: str
) -> tuple[dict[str, list[str]], list[str]]:
    """Group source keys by matching target field for a given dataset type."""
    aliases = FIELD_ALIASES[dataset_type]
    field_to_keys: dict[str, list[str]] = {}
    unmapped: list[str] = []

    for key, raw_name in pairs:
        norm = _normalize_header(raw_name)
        target_field = aliases.get(norm) if norm else None
        if target_field is None:
            unmapped.append(key)
        else:
            field_to_keys.setdefault(target_field, []).append(key)

    return field_to_keys, unmapped


def detect_dataset_type(headers: list[str]) -> str:
    """Detect whether headers belong to a CDR, IPDR, CAF, or UNKNOWN sheet.

    Returns ``"UNKNOWN"`` whenever no distinctive signal matches or when the
    top candidate types are tied (never guesses).
    """
    normalized = {_normalize_header(h) for h in headers if _normalize_header(h)}
    scores: list[tuple[int, str]] = [
        (len(normalized & _DETECTION_SIGNALS[dtype]), dtype)
        for dtype in ("CDR", "IPDR", "CAF")
    ]
    scores.sort(key=lambda item: item[0], reverse=True)
    best_hits, best_type = scores[0]
    second_hits, _ = scores[1]

    if best_hits == 0 or best_hits == second_hits:
        return "UNKNOWN"
    return best_type


def _emit_warning(messages: list[str], message: str) -> None:
    """Record a warning message and emit it through Python's warnings module."""
    messages.append(message)
    warnings.warn(message, UserWarning, stacklevel=3)


def map_sheet(sheet: SheetData) -> dict[str, Any]:
    """Map a single ``SheetData`` into a typed sheet dictionary with mapped rows."""
    label = f"sheet '{sheet.sheet_name}'" if sheet.sheet_name is not None else "CSV file"
    pairs = _header_key_pairs(sheet)
    dataset_type = detect_dataset_type([raw_name for _, raw_name in pairs])

    sheet_warnings: list[str] = []
    column_map: dict[str, str] = {}
    conflicts: dict[str, list[str]] = {}
    unmapped_columns: list[str] = []
    mapped_rows: list[dict[str, Any]] = []

    if dataset_type == "UNKNOWN":
        unmapped_columns = [key for key, _ in pairs]
        _emit_warning(
            sheet_warnings,
            f"Could not reliably determine dataset type for {label}; "
            f"marked as UNKNOWN (columns: {unmapped_columns}).",
        )
        for row in sheet.rows:
            mapped_rows.append(
                {
                    "source_row": row.source_row,
                    "sheet_name": sheet.sheet_name,
                    "dataset_type": dataset_type,
                    "unmapped_values": dict(row.values),
                }
            )
        return {
            "sheet_name": sheet.sheet_name,
            "header_row": sheet.header_row,
            "dataset_type": dataset_type,
            "column_map": column_map,
            "unmapped_columns": unmapped_columns,
            "conflicts": conflicts,
            "warnings": sheet_warnings,
            "rows": mapped_rows,
        }

    field_to_keys, unmapped_columns = _match_type_fields(pairs, dataset_type)

    # Separate clean 1-to-1 mappings from collisions (never guess on conflicts).
    unmapped_or_conflict_keys: set[str] = set(unmapped_columns)
    for target_field, keys in field_to_keys.items():
        if len(keys) == 1:
            column_map[keys[0]] = target_field
        else:
            conflicts[target_field] = list(keys)
            unmapped_or_conflict_keys.update(keys)
            _emit_warning(
                sheet_warnings,
                f"Ambiguous mapping in {label} ({dataset_type}): multiple columns "
                f"{keys} match field '{target_field}'; leaving it as None.",
            )

    if unmapped_columns:
        _emit_warning(
            sheet_warnings,
            f"Unmapped columns in {label} ({dataset_type}): {unmapped_columns}.",
        )

    output_fields = STANDARD_FIELDS[dataset_type] + TEMP_HELPER_FIELDS[dataset_type]
    for row in sheet.rows:
        mapped: dict[str, Any] = {
            "source_row": row.source_row,
            "sheet_name": sheet.sheet_name,
            "dataset_type": dataset_type,
        }
        for field in output_fields:
            mapped[field] = None

        for source_key, target_field in column_map.items():
            if source_key in row.values:
                mapped[target_field] = row.values[source_key]

        mapped["unmapped_values"] = {
            key: row.values[key]
            for key in row.values
            if key in unmapped_or_conflict_keys
        }
        mapped_rows.append(mapped)

    return {
        "sheet_name": sheet.sheet_name,
        "header_row": sheet.header_row,
        "dataset_type": dataset_type,
        "column_map": column_map,
        "unmapped_columns": unmapped_columns,
        "conflicts": conflicts,
        "warnings": sheet_warnings,
        "rows": mapped_rows,
    }


def map_sheets(sheets: list[SheetData]) -> list[dict[str, Any]]:
    """Map the list of ``SheetData`` returned by ``read_file`` into lists of dicts."""
    return [map_sheet(sheet) for sheet in sheets]
