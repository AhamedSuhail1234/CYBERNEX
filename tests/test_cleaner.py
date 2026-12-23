"""Synthetic tests for evidence_import.cleaner."""

from __future__ import annotations

import pytest

from evidence_import.cleaner import clean_sheet, clean_sheets


def test_clean_cdr_combines_date_time_adds_ist_and_validates_optionals() -> None:
    mapped = {
        "sheet_name": "CDR_1",
        "dataset_type": "CDR",
        "warnings": [],
        "rows": [
            {
                "source_row": 2,
                "sheet_name": "CDR_1",
                "dataset_type": "CDR",
                "caller_number": "009876543210",
                "called_number": "+919876501234",
                "start_time": None,
                "_start_date": "05-01-2026",  # DD-MM-YYYY -> 2026-01-05
                "_start_time": "14:20:30",
                "duration_seconds": "0045",
                "call_type": " OUT ",
                "imei": "001234567890123",
                "imsi": "004041234567890",
                "cell_id": "00404-10-1234",
                "unmapped_values": {"LAC": "5501"},
            },
            # Invalid optional values -> set None and warn with original value
            {
                "source_row": 3,
                "sheet_name": "CDR_1",
                "dataset_type": "CDR",
                "caller_number": "00111222333",
                "called_number": "00444555666",
                "start_time": "2026-01-02 09:00:00Z",  # ISO with TZ -> keep UTC
                "_start_date": None,
                "_start_time": None,
                "duration_seconds": "-10",
                "call_type": "",
                "imei": "1.23E+14",  # scientific notation -> invalid, never repaired
                "imsi": "ABC123",
                "cell_id": "4.04E+14",
                "unmapped_values": {},
            },
            # Missing/invalid required fields -> rejected
            {
                "source_row": 4,
                "sheet_name": "CDR_1",
                "dataset_type": "CDR",
                "caller_number": "9.19E+11",
                "called_number": "",
                "start_time": "01-13-2026 10:00:00",  # invalid DD-MM-YYYY
                "_start_date": None,
                "_start_time": None,
                "duration_seconds": "30",
                "call_type": "IN",
                "imei": None,
                "imsi": None,
                "cell_id": None,
                "unmapped_values": {},
            },
        ],
    }

    result = clean_sheet(mapped)

    assert len(result["records"]) == 2
    assert len(result["rejected_rows"]) == 1

    rec0 = result["records"][0]
    assert rec0["dataset_type"] == "CDR"
    assert rec0["caller_number"] == "009876543210"
    assert rec0["called_number"] == "+919876501234"
    assert rec0["start_time"] == "2026-01-05T14:20:30+05:30"
    assert rec0["start_time_original"] == "05-01-2026 14:20:30"
    assert rec0["duration_seconds"] == 45
    assert rec0["call_type"] == "OUT"
    assert rec0["imei"] == "001234567890123"
    assert rec0["imsi"] == "004041234567890"
    assert rec0["cell_id"] == "00404-10-1234"
    assert rec0["unmapped_values"] == {"LAC": "5501"}

    rec1 = result["records"][1]
    assert rec1["start_time"] == "2026-01-02T09:00:00+00:00"  # kept UTC, no IST added
    assert rec1["start_time_original"] == "2026-01-02 09:00:00Z"
    assert rec1["duration_seconds"] is None
    assert rec1["call_type"] is None
    assert rec1["imei"] is None
    assert rec1["imsi"] is None
    assert rec1["cell_id"] is None

    # Rejected row details (warnings stay separate!)
    rej = result["rejected_rows"][0]
    assert rej["sheet_name"] == "CDR_1"
    assert rej["source_row"] == 4
    assert "scientific notation" in rej["reason"]
    assert "caller_number" in rej["reason"]
    assert "called_number" in rej["reason"]
    assert "start_time" in rej["reason"]

    # Warnings include IST assumption for row 2 and original values for row 3 optionals
    assert any(
        w["source_row"] == 2 and w["field"] == "start_time" and "+05:30" in w["message"]
        for w in result["warnings"]
    )
    assert any(
        w["source_row"] == 3 and w["field"] == "duration_seconds" and w["original_value"] == "-10"
        for w in result["warnings"]
    )
    assert any(
        w["source_row"] == 3 and w["field"] == "imei" and w["original_value"] == "1.23E+14"
        for w in result["warnings"]
    )
    assert any(
        w["source_row"] == 3 and w["field"] == "imsi" and w["original_value"] == "ABC123"
        for w in result["warnings"]
    )
    assert any(
        w["source_row"] == 3 and w["field"] == "cell_id" and w["original_value"] == "4.04E+14"
        for w in result["warnings"]
    )
    # Row 3 had explicit 'Z' timezone -> no +05:30 warning for row 3 start_time
    assert not any(
        w["source_row"] == 3 and w["field"] == "start_time"
        for w in result["warnings"]
    )


def test_iso_vs_ddmmyyyy_date_disambiguation() -> None:
    mapped = {
        "sheet_name": None,
        "dataset_type": "CDR",
        "warnings": [],
        "rows": [
            {
                "source_row": 2,
                "sheet_name": None,
                "dataset_type": "CDR",
                "caller_number": "00111",
                "called_number": "00222",
                "start_time": "2026-01-02 10:00:00+02:00",  # ISO -> Jan 2, keep +02:00
                "_start_date": None,
                "_start_time": None,
            },
            {
                "source_row": 3,
                "sheet_name": None,
                "dataset_type": "CDR",
                "caller_number": "00111",
                "called_number": "00222",
                "start_time": "01-02-2026 10:00:00+05:30",  # DD-MM-YYYY -> Feb 1
                "_start_date": None,
                "_start_time": None,
            },
            {
                "source_row": 4,
                "sheet_name": None,
                "dataset_type": "CDR",
                "caller_number": "00111",
                "called_number": "00222",
                "start_time": "2026-13-01 10:00:00",  # Invalid ISO month -> reject
                "_start_date": None,
                "_start_time": None,
            },
        ],
    }

    result = clean_sheet(mapped)

    assert len(result["records"]) == 2
    assert result["records"][0]["start_time"] == "2026-01-02T10:00:00+02:00"
    assert result["records"][1]["start_time"] == "2026-02-01T10:00:00+05:30"
    assert len(result["rejected_rows"]) == 1
    assert result["rejected_rows"][0]["source_row"] == 4
    # Both accepted rows already had timezones -> zero timezone warnings
    assert result["warnings"] == []


def test_clean_ipdr_time_only_start_end_ips_ports_and_bytes() -> None:
    mapped = {
        "sheet_name": "IPDR_1",
        "dataset_type": "IPDR",
        "warnings": [],
        "rows": [
            {
                "source_row": 2,
                "sheet_name": "IPDR_1",
                "dataset_type": "IPDR",
                "subscriber_id": "009876543210",
                "source_ip": "198.51.100.10",
                "source_port": "443",
                "destination_ip": "2001:db8::1",
                "destination_port": "8080",
                "_start_date": "10-02-2026",
                "start_time": "08:15:00",  # time-only combined with _start_date
                "_start_time": None,
                "_end_date": "10-02-2026",
                "end_time": "08:45:00",  # time-only combined with _end_date
                "bytes_up": "1024",
                "bytes_down": "2048",
                "unmapped_values": {"Packets": "19", "Total Bytes": "3072"},
            },
            # Invalid optional fields -> None + warnings with original values
            {
                "source_row": 3,
                "sheet_name": "IPDR_1",
                "dataset_type": "IPDR",
                "subscriber_id": "9.19E+11",
                "source_ip": "10.0.0.1",
                "source_port": "70000",  # > 65535
                "destination_ip": "10.0.0.2",
                "destination_port": "1.2E+3",
                "_start_date": None,
                "start_time": "2026-02-10T09:00:00+05:30",
                "_start_time": None,
                "_end_date": None,
                "end_time": "09:30:00",  # time-only with no date -> None + warn
                "bytes_up": "-5",
                "bytes_down": "12.5",
                "unmapped_values": {},
            },
            # Bad IP -> reject row
            {
                "source_row": 4,
                "sheet_name": "IPDR_1",
                "dataset_type": "IPDR",
                "subscriber_id": "00111",
                "source_ip": "999.1.1.1",
                "source_port": "80",
                "destination_ip": "not-an-ip",
                "destination_port": "80",
                "_start_date": None,
                "start_time": "2026-02-10T09:00:00+05:30",
                "_start_time": None,
                "_end_date": None,
                "end_time": None,
                "bytes_up": "0",
                "bytes_down": "0",
                "unmapped_values": {},
            },
        ],
    }

    result = clean_sheet(mapped)

    assert len(result["records"]) == 2
    assert len(result["rejected_rows"]) == 1

    rec0 = result["records"][0]
    assert rec0["subscriber_id"] == "009876543210"
    assert rec0["source_ip"] == "198.51.100.10"
    assert rec0["source_port"] == 443
    assert rec0["destination_ip"] == "2001:db8::1"
    assert rec0["destination_port"] == 8080
    assert rec0["start_time"] == "2026-02-10T08:15:00+05:30"
    assert rec0["start_time_original"] == "10-02-2026 08:15:00"
    assert rec0["end_time"] == "2026-02-10T08:45:00+05:30"
    assert rec0["end_time_original"] == "10-02-2026 08:45:00"
    assert rec0["bytes_up"] == 1024
    assert rec0["bytes_down"] == 2048
    assert rec0["unmapped_values"] == {"Packets": "19", "Total Bytes": "3072"}

    rec1 = result["records"][1]
    assert rec1["subscriber_id"] is None
    assert rec1["source_port"] is None
    assert rec1["destination_port"] is None
    assert rec1["end_time"] is None
    assert rec1["end_time_original"] == "09:30:00"
    assert rec1["bytes_up"] is None
    assert rec1["bytes_down"] is None

    for field, orig in [
        ("subscriber_id", "9.19E+11"),
        ("source_port", "70000"),
        ("destination_port", "1.2E+3"),
        ("end_time", "09:30:00"),
        ("bytes_up", "-5"),
        ("bytes_down", "12.5"),
    ]:
        assert any(
            w["source_row"] == 3 and w["field"] == field and w["original_value"] == orig
            for w in result["warnings"]
        )

    rej = result["rejected_rows"][0]
    assert rej["sheet_name"] == "IPDR_1"
    assert rej["source_row"] == 4
    assert "source_ip" in rej["reason"]
    assert "destination_ip" in rej["reason"]


def test_clean_caf_phone_required_and_activation_date_original() -> None:
    mapped = {
        "sheet_name": "CAF_1",
        "dataset_type": "CAF",
        "warnings": [],
        "rows": [
            {
                "source_row": 2,
                "sheet_name": "CAF_1",
                "dataset_type": "CAF",
                "phone_number": "009988776655",
                "customer_name": " Test User ",
                "address": "12 Synthetic Lane",
                "activation_date": "01-11-2025",  # DD-MM-YYYY date-only
                "id_type": "Passport",
                "unmapped_values": {"CAF ID": "00042"},
            },
            {
                "source_row": 3,
                "sheet_name": "CAF_1",
                "dataset_type": "CAF",
                "phone_number": "009988776656",
                "customer_name": "Timestamp User",
                "address": None,
                "activation_date": "2025-11-01 10:00:00",  # naive datetime -> +05:30 + warn
                "id_type": None,
                "unmapped_values": {},
            },
            {
                "source_row": 4,
                "sheet_name": "CAF_1",
                "dataset_type": "CAF",
                "phone_number": "9.19e+11",  # scientific notation -> reject
                "customer_name": "Bad Phone",
                "address": None,
                "activation_date": "2025-11-01",
                "id_type": None,
                "unmapped_values": {},
            },
        ],
    }

    result = clean_sheet(mapped)

    assert len(result["records"]) == 2
    assert result["records"][0]["phone_number"] == "009988776655"
    assert result["records"][0]["customer_name"] == "Test User"
    assert result["records"][0]["activation_date"] == "2025-11-01"
    assert result["records"][0]["activation_date_original"] == "01-11-2025"

    assert result["records"][1]["activation_date"] == "2025-11-01T10:00:00+05:30"
    assert result["records"][1]["activation_date_original"] == "2025-11-01 10:00:00"
    assert any(
        w["source_row"] == 3 and w["field"] == "activation_date" and "+05:30" in w["message"]
        for w in result["warnings"]
    )

    assert len(result["rejected_rows"]) == 1
    assert result["rejected_rows"][0]["source_row"] == 4
    assert "scientific notation" in result["rejected_rows"][0]["reason"]


def test_clean_unknown_sheet_rejects_rows_with_reason() -> None:
    mapped_sheets = [
        {
            "sheet_name": "Mystery_With_Rows",
            "dataset_type": "UNKNOWN",
            "warnings": ["Could not reliably determine dataset type."],
            "rows": [
                {
                    "source_row": 2,
                    "sheet_name": "Mystery_With_Rows",
                    "dataset_type": "UNKNOWN",
                    "unmapped_values": {"A": "1"},
                }
            ],
        },
        {
            "sheet_name": "Mystery_Empty",
            "dataset_type": "UNKNOWN",
            "warnings": [],
            "rows": [],
        },
    ]

    result = clean_sheets(mapped_sheets)

    assert result["records"] == []
    assert len(result["rejected_rows"]) == 2
    assert result["rejected_rows"][0]["sheet_name"] == "Mystery_With_Rows"
    assert result["rejected_rows"][0]["source_row"] == 2
    assert "Unknown dataset type" in result["rejected_rows"][0]["reason"]
    assert result["rejected_rows"][1]["sheet_name"] == "Mystery_Empty"
    assert result["rejected_rows"][1]["source_row"] is None
    assert "Unknown dataset type" in result["rejected_rows"][1]["reason"]
    assert len(result["warnings"]) == 1


def test_clean_phone_strips_spaces_hyphens_brackets_and_warns() -> None:
    mapped = {
        "sheet_name": "CDR_Phone",
        "dataset_type": "CDR",
        "warnings": [],
        "rows": [
            {
                "source_row": 2,
                "sheet_name": "CDR_Phone",
                "dataset_type": "CDR",
                "caller_number": "+91 98000-00001",
                "called_number": "(022) [2300]-0002",
                "start_time": "2026-01-05T14:20:30+05:30",
                "_start_date": None,
                "_start_time": None,
            },
            # Letters still rejected even with spaces/hyphens/brackets
            {
                "source_row": 3,
                "sheet_name": "CDR_Phone",
                "dataset_type": "CDR",
                "caller_number": "+91 98000-ABCD",
                "called_number": "009800000003",
                "start_time": "2026-01-05T14:21:00+05:30",
                "_start_date": None,
                "_start_time": None,
            },
            # Scientific notation (including with space) still rejected
            {
                "source_row": 4,
                "sheet_name": "CDR_Phone",
                "dataset_type": "CDR",
                "caller_number": "9.19 E+11",
                "called_number": "9.19E+11",
                "start_time": "2026-01-05T14:22:00+05:30",
                "_start_date": None,
                "_start_time": None,
            },
            # Separators only -> empty -> rejected
            {
                "source_row": 5,
                "sheet_name": "CDR_Phone",
                "dataset_type": "CDR",
                "caller_number": "( - ) ",
                "called_number": "009800000003",
                "start_time": "2026-01-05T14:23:00+05:30",
                "_start_date": None,
                "_start_time": None,
            },
        ],
    }

    result = clean_sheet(mapped)

    assert len(result["records"]) == 1
    assert result["records"][0]["caller_number"] == "+919800000001"
    assert result["records"][0]["called_number"] == "02223000002"
    assert any(
        w["source_row"] == 2
        and w["field"] == "caller_number"
        and w["original_value"] == "+91 98000-00001"
        for w in result["warnings"]
    )
    assert any(
        w["source_row"] == 2
        and w["field"] == "called_number"
        and w["original_value"] == "(022) [2300]-0002"
        for w in result["warnings"]
    )

    assert [r["source_row"] for r in result["rejected_rows"]] == [3, 4, 5]
    assert "not a valid phone number" in result["rejected_rows"][0]["reason"]
    assert "scientific notation" in result["rejected_rows"][1]["reason"]
    assert "not a valid phone number" in result["rejected_rows"][2]["reason"]


def test_clean_ipdr_warns_when_end_time_before_start_time() -> None:
    mapped = {
        "sheet_name": "IPDR_Order",
        "dataset_type": "IPDR",
        "warnings": [],
        "rows": [
            {
                "source_row": 2,
                "sheet_name": "IPDR_Order",
                "dataset_type": "IPDR",
                "source_ip": "192.0.2.1",
                "destination_ip": "198.51.100.2",
                "start_time": "2026-02-10T10:00:00+05:30",  # 04:30 UTC
                "end_time": "2026-02-10T04:00:00+00:00",    # 04:00 UTC -> before start!
                "_start_date": None,
                "_start_time": None,
                "_end_date": None,
            },
            {
                "source_row": 3,
                "sheet_name": "IPDR_Order",
                "dataset_type": "IPDR",
                "source_ip": "192.0.2.1",
                "destination_ip": "198.51.100.2",
                "start_time": "2026-02-10T10:00:00+05:30",  # 04:30 UTC
                "end_time": "2026-02-10T05:00:00+00:00",    # 05:00 UTC -> after start!
                "_start_date": None,
                "_start_time": None,
                "_end_date": None,
            },
        ],
    }

    result = clean_sheet(mapped)

    # Row 2 MUST be accepted (warn, don't reject).
    assert len(result["records"]) == 2
    assert result["rejected_rows"] == []
    assert result["records"][0]["end_time"] == "2026-02-10T04:00:00+00:00"
    assert any(
        w["source_row"] == 2
        and w["field"] == "end_time"
        and "before start_time" in w["message"]
        for w in result["warnings"]
    )
    assert not any(
        w["source_row"] == 3 and "before start_time" in w["message"]
        for w in result["warnings"]
    )
