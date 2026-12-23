"""Synthetic tests for evidence_import.mapper using read_file output."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from evidence_import.mapper import (
    STANDARD_FIELDS,
    TEMP_HELPER_FIELDS,
    detect_dataset_type,
    map_sheets,
)
from evidence_import.reader import SheetData, SourceRow, read_file


def _write_csv(path: Path, lines: list[str]) -> Path:
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def test_map_cdr_csv_with_separate_date_and_time(tmp_path: Path) -> None:
    csv_path = _write_csv(
        tmp_path / "synthetic_cdr.csv",
        [
            "Operator: Synthetic Telecom",
            "",
            "Calling No,Called No,Call Date,Call Time,Duration,Call Type,IMEI,IMSI,Cell ID",
            "009876543210,001234567890,2026-01-05,14:20:30,0045,OUT,001234567890123,004041234567890,404-10-1234",
            "000011112222,000033334444,2026-01-06,09:00:00,0000,IN,009876543210987,004049999999999,",
        ],
    )

    result = map_sheets(read_file(csv_path))

    assert len(result) == 1
    sheet = result[0]
    assert sheet["sheet_name"] is None
    assert sheet["header_row"] == 3
    assert sheet["dataset_type"] == "CDR"
    assert sheet["unmapped_columns"] == []
    assert sheet["conflicts"] == {}
    assert sheet["warnings"] == []
    assert sheet["column_map"] == {
        "Calling No": "caller_number",
        "Called No": "called_number",
        "Call Date": "_start_date",
        "Call Time": "_start_time",
        "Duration": "duration_seconds",
        "Call Type": "call_type",
        "IMEI": "imei",
        "IMSI": "imsi",
        "Cell ID": "cell_id",
    }

    assert STANDARD_FIELDS["CDR"] == (
        "caller_number",
        "called_number",
        "start_time",
        "duration_seconds",
        "call_type",
        "imei",
        "imsi",
        "cell_id",
    )
    assert len(sheet["rows"]) == 2
    row0 = sheet["rows"][0]
    assert row0["source_row"] == 4
    assert row0["sheet_name"] is None
    assert row0["dataset_type"] == "CDR"
    assert row0["caller_number"] == "009876543210"
    assert row0["called_number"] == "001234567890"
    # Separate date and time kept as temporary helpers; combined start_time is None.
    assert row0["_start_date"] == "2026-01-05"
    assert row0["_start_time"] == "14:20:30"
    assert row0["start_time"] is None
    assert row0["duration_seconds"] == "0045"
    assert row0["call_type"] == "OUT"
    assert row0["imei"] == "001234567890123"
    assert row0["imsi"] == "004041234567890"
    assert row0["cell_id"] == "404-10-1234"
    assert row0["unmapped_values"] == {}

    # No cleaning or row rejection: zero-duration row and empty cell stay intact.
    row1 = sheet["rows"][1]
    assert row1["source_row"] == 5
    assert row1["dataset_type"] == "CDR"
    assert row1["duration_seconds"] == "0000"
    assert row1["cell_id"] == ""


def test_map_cdr_reports_extra_fields_without_deleting_values(tmp_path: Path) -> None:
    csv_path = _write_csv(
        tmp_path / "cdr_extras.csv",
        [
            "Calling No,Called No,Call DateTime,LAC,Operator",
            "00111,00222,2026-01-05 14:20:30,5501,SyntheticTel",
        ],
    )

    with pytest.warns(UserWarning, match="Unmapped columns"):
        result = map_sheets(read_file(csv_path))

    sheet = result[0]
    assert sheet["dataset_type"] == "CDR"
    assert sheet["unmapped_columns"] == ["LAC", "Operator"]
    row = sheet["rows"][0]
    assert row["dataset_type"] == "CDR"
    assert row["start_time"] == "2026-01-05 14:20:30"
    assert row["_start_date"] is None
    assert row["_start_time"] is None
    assert row["duration_seconds"] is None
    assert row["unmapped_values"] == {"LAC": "5501", "Operator": "SyntheticTel"}


def test_map_ipdr_xlsx_agreed_fields_and_unmapped_packets_total_bytes(
    tmp_path: Path,
) -> None:
    xlsx_path = tmp_path / "synthetic_ipdr.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "IPDR_Sheet"
    ws.append(["Synthetic IPDR Export"])
    ws.append(
        [
            "Subscriber ID",
            "Source IP",
            "Src Port",
            "Dst IP",
            "Dst Port",
            "Start Date",
            "Start Time",
            "End Time",
            "Uplink Bytes",
            "Downlink Bytes",
            "Total Bytes",
            "Packets",
            "Protocol",
        ]
    )
    ws.append(
        [
            "009876543210",
            "198.51.100.10",
            "00443",
            "203.0.113.20",
            "8080",
            "2026-02-10",
            "08:15:00",
            "2026-02-10 08:45:00",
            "1024",
            "2048",
            "3072",
            "19",
            "TCP",
        ]
    )
    wb.save(xlsx_path)
    wb.close()

    with pytest.warns(UserWarning, match="Unmapped columns"):
        result = map_sheets(read_file(xlsx_path))

    assert len(result) == 1
    sheet = result[0]
    assert sheet["sheet_name"] == "IPDR_Sheet"
    assert sheet["header_row"] == 2
    assert sheet["dataset_type"] == "IPDR"
    assert STANDARD_FIELDS["IPDR"] == (
        "subscriber_id",
        "source_ip",
        "source_port",
        "destination_ip",
        "destination_port",
        "start_time",
        "end_time",
        "bytes_up",
        "bytes_down",
    )
    # Total Bytes, Packets, and Protocol must remain unmapped and preserved.
    assert sheet["unmapped_columns"] == ["Total Bytes", "Packets", "Protocol"]
    assert sheet["conflicts"] == {}

    row = sheet["rows"][0]
    assert row["source_row"] == 3
    assert row["sheet_name"] == "IPDR_Sheet"
    assert row["dataset_type"] == "IPDR"
    assert row["subscriber_id"] == "009876543210"
    assert row["source_ip"] == "198.51.100.10"
    assert row["source_port"] == "00443"
    assert row["destination_ip"] == "203.0.113.20"
    assert row["destination_port"] == "8080"
    assert row["_start_date"] == "2026-02-10"
    assert row["start_time"] == "08:15:00"
    assert row["_start_time"] is None
    assert row["end_time"] == "2026-02-10 08:45:00"
    assert row["_end_date"] is None
    assert row["bytes_up"] == "1024"
    assert row["bytes_down"] == "2048"
    assert row["unmapped_values"] == {
        "Total Bytes": "3072",
        "Packets": "19",
        "Protocol": "TCP",
    }


def test_map_ipdr_total_bytes_and_packets_never_map_to_bytes_up_or_down(
    tmp_path: Path,
) -> None:
    csv_path = _write_csv(
        tmp_path / "ipdr_totals_only.csv",
        [
            "Source IP,Destination IP,Total Bytes,Data Volume,Bytes,Packets,Packet Count",
            "10.0.0.1,198.51.100.2,9000,9000,9000,42,42",
        ],
    )

    with pytest.warns(UserWarning, match="Unmapped columns"):
        result = map_sheets(read_file(csv_path))

    sheet = result[0]
    assert sheet["dataset_type"] == "IPDR"
    assert sheet["unmapped_columns"] == [
        "Total Bytes",
        "Data Volume",
        "Bytes",
        "Packets",
        "Packet Count",
    ]
    row = sheet["rows"][0]
    assert row["dataset_type"] == "IPDR"
    assert row["bytes_up"] is None
    assert row["bytes_down"] is None
    assert row["unmapped_values"] == {
        "Total Bytes": "9000",
        "Data Volume": "9000",
        "Bytes": "9000",
        "Packets": "42",
        "Packet Count": "42",
    }


def test_map_caf_csv_mobile_maps_to_phone_number_and_preserves_extras(
    tmp_path: Path,
) -> None:
    csv_path = _write_csv(
        tmp_path / "synthetic_caf.csv",
        [
            "CAF ID,Customer Name,Mobile No,Address,Activation Date,ID Type,Pin Code",
            "00042,Test Subscriber,009988776655,12 Synthetic Lane,2025-11-01,Passport,005601",
        ],
    )

    with pytest.warns(UserWarning, match="Unmapped columns"):
        result = map_sheets(read_file(csv_path))

    assert len(result) == 1
    sheet = result[0]
    assert sheet["dataset_type"] == "CAF"
    assert STANDARD_FIELDS["CAF"] == (
        "phone_number",
        "customer_name",
        "address",
        "activation_date",
        "id_type",
    )
    assert TEMP_HELPER_FIELDS["CAF"] == ()
    assert sheet["unmapped_columns"] == ["CAF ID", "Pin Code"]

    row = sheet["rows"][0]
    assert row["source_row"] == 2
    assert row["sheet_name"] is None
    assert row["dataset_type"] == "CAF"
    assert row["phone_number"] == "009988776655"
    assert row["customer_name"] == "Test Subscriber"
    assert row["address"] == "12 Synthetic Lane"
    assert row["activation_date"] == "2025-11-01"
    assert row["id_type"] == "Passport"
    assert row["unmapped_values"] == {"CAF ID": "00042", "Pin Code": "005601"}


def test_map_caf_missing_standard_fields_are_none(tmp_path: Path) -> None:
    csv_path = _write_csv(
        tmp_path / "caf_partial.csv",
        [
            "Mobile No,Customer Name,Address",
            "009988776655,Partial Subscriber,9 Test Street",
        ],
    )

    result = map_sheets(read_file(csv_path))
    row = result[0]["rows"][0]
    assert row["dataset_type"] == "CAF"
    assert row["phone_number"] == "009988776655"
    assert row["activation_date"] is None
    assert row["id_type"] is None
    assert row["unmapped_values"] == {}


def test_map_unknown_sheet_warns_and_preserves_raw_values() -> None:
    generic_sheet = SheetData(
        sheet_name="Generic_Sheet",
        header_row=1,
        headers=["Operator", "Circle", "Custom Note"],
        rows=[
            SourceRow(
                source_row=2,
                values={
                    "Operator": "SyntheticTel",
                    "Circle": "TestCircle",
                    "Custom Note": "Unclassified",
                },
            )
        ],
    )

    with pytest.warns(UserWarning, match="UNKNOWN"):
        result = map_sheets([generic_sheet])

    assert len(result) == 1
    sheet = result[0]
    assert sheet["dataset_type"] == "UNKNOWN"
    assert sheet["column_map"] == {}
    assert sheet["unmapped_columns"] == ["Operator", "Circle", "Custom Note"]
    assert len(sheet["warnings"]) == 1
    assert sheet["rows"] == [
        {
            "source_row": 2,
            "sheet_name": "Generic_Sheet",
            "dataset_type": "UNKNOWN",
            "unmapped_values": {
                "Operator": "SyntheticTel",
                "Circle": "TestCircle",
                "Custom Note": "Unclassified",
            },
        }
    ]


def test_detect_dataset_type_tie_and_generic_return_unknown() -> None:
    assert detect_dataset_type(["Calling No", "Source IP"]) == "UNKNOWN"
    assert detect_dataset_type(["Alpha", "Beta"]) == "UNKNOWN"
    assert detect_dataset_type(["Operator", "Circle"]) == "UNKNOWN"


def test_warns_on_unmapped_and_conflicting_columns_without_guessing(
    tmp_path: Path,
) -> None:
    csv_path = _write_csv(
        tmp_path / "conflict_cdr.csv",
        [
            "Calling No,A Party,Called No,Calling No,Custom Flag",
            "00111,00222,00333,00444,KEEP_ME",
        ],
    )

    with pytest.warns(UserWarning) as caught:
        result = map_sheets(read_file(csv_path))

    assert len(caught) == 2
    sheet = result[0]
    assert sheet["dataset_type"] == "CDR"
    assert sheet["conflicts"] == {
        "caller_number": ["Calling No", "A Party", "Calling No__2"]
    }
    assert sheet["unmapped_columns"] == ["Custom Flag"]
    assert sheet["column_map"] == {"Called No": "called_number"}
    assert len(sheet["warnings"]) == 2
    assert any("Ambiguous mapping" in w for w in sheet["warnings"])
    assert any("Unmapped columns" in w for w in sheet["warnings"])

    row = sheet["rows"][0]
    assert row["source_row"] == 2
    assert row["dataset_type"] == "CDR"
    assert row["caller_number"] is None
    assert row["called_number"] == "00333"
    assert row["unmapped_values"] == {
        "Calling No": "00111",
        "A Party": "00222",
        "Calling No__2": "00444",
        "Custom Flag": "KEEP_ME",
    }


def test_map_multiple_sheets_end_to_end_from_read_file(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "multi_evidence.xlsx"
    wb = openpyxl.Workbook()

    cdr = wb.active
    cdr.title = "CDR"
    cdr.append(["Calling No", "Called No", "Call DateTime"])
    cdr.append(["00111", "00222", "2026-03-01 10:00:00"])

    ipdr = wb.create_sheet("IPDR")
    ipdr.append(["Source IP", "Destination IP", "Protocol"])
    ipdr.append(["10.0.0.1", "198.51.100.5", "UDP"])

    caf = wb.create_sheet("CAF")
    caf.append(["CAF ID", "Customer Name", "Mobile No", "Address"])
    caf.append(["0099", "Synthetic User", "00999", "1 Test Way"])

    wb.save(xlsx_path)
    wb.close()

    with pytest.warns(UserWarning, match="Unmapped columns"):
        mapped = map_sheets(read_file(xlsx_path))

    assert [s["sheet_name"] for s in mapped] == ["CDR", "IPDR", "CAF"]
    assert [s["dataset_type"] for s in mapped] == ["CDR", "IPDR", "CAF"]
    assert mapped[0]["rows"][0]["dataset_type"] == "CDR"
    assert mapped[0]["rows"][0]["caller_number"] == "00111"
    assert mapped[1]["rows"][0]["dataset_type"] == "IPDR"
    assert mapped[1]["rows"][0]["source_ip"] == "10.0.0.1"
    assert mapped[1]["rows"][0]["unmapped_values"] == {"Protocol": "UDP"}
    assert mapped[2]["rows"][0]["dataset_type"] == "CAF"
    assert mapped[2]["rows"][0]["phone_number"] == "00999"
    assert mapped[2]["rows"][0]["unmapped_values"] == {"CAF ID": "0099"}
