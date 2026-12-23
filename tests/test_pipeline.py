"""Synthetic end-to-end tests for evidence_import.pipeline.import_file."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from evidence_import.pipeline import import_file


def test_import_file_multi_sheet_xlsx_end_to_end(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "synthetic_bundle.xlsx"
    wb = openpyxl.Workbook()

    cdr = wb.active
    cdr.title = "CDR"
    cdr.append(["Calling No", "Called No", "Call Date", "Call Time", "Duration", "IMEI"])
    cdr.append(["009876543210", "001234567890", "05-01-2026", "14:20:30", "0045", "001234567890123"])
    cdr.append(["9.19E+11", "001234567890", "05-01-2026", "14:25:00", "10", "001234567890123"])

    ipdr = wb.create_sheet("IPDR")
    ipdr.append(["Source IP", "Destination IP", "Start Date", "Start Time", "Bytes Up", "Bytes Down", "Packets"])
    ipdr.append(["10.0.0.1", "198.51.100.5", "10-02-2026", "08:15:00", "512", "1024", "7"])

    caf = wb.create_sheet("CAF")
    caf.append(["Mobile No", "Customer Name", "Activation Date", "ID Type"])
    caf.append(["009988776655", "Test Subscriber", "01-11-2025", "Passport"])

    wb.save(xlsx_path)
    wb.close()

    with pytest.warns(UserWarning, match="Unmapped columns"):
        result = import_file(xlsx_path, "EV-TEST-001")

    assert set(result.keys()) == {
        "evidence_ref",
        "records",
        "rejected_rows",
        "warnings",
    }
    assert result["evidence_ref"] == "EV-TEST-001"
    assert isinstance(result["records"], list)
    assert isinstance(result["rejected_rows"], list)
    assert isinstance(result["warnings"], list)

    assert len(result["records"]) == 3
    assert [r["dataset_type"] for r in result["records"]] == ["CDR", "IPDR", "CAF"]

    # Verify CDR record
    cdr_rec = result["records"][0]
    assert cdr_rec["sheet_name"] == "CDR"
    assert cdr_rec["source_row"] == 2
    assert cdr_rec["caller_number"] == "009876543210"
    assert cdr_rec["start_time"] == "2026-01-05T14:20:30+05:30"
    assert cdr_rec["start_time_original"] == "05-01-2026 14:20:30"
    assert cdr_rec["duration_seconds"] == 45

    # Verify IPDR record keeps Packets unmapped
    ipdr_rec = result["records"][1]
    assert ipdr_rec["sheet_name"] == "IPDR"
    assert ipdr_rec["source_row"] == 2
    assert ipdr_rec["start_time"] == "2026-02-10T08:15:00+05:30"
    assert ipdr_rec["bytes_up"] == 512
    assert ipdr_rec["bytes_down"] == 1024
    assert ipdr_rec["unmapped_values"] == {"Packets": "7"}

    # Verify CAF record
    caf_rec = result["records"][2]
    assert caf_rec["sheet_name"] == "CAF"
    assert caf_rec["source_row"] == 2
    assert caf_rec["phone_number"] == "009988776655"
    assert caf_rec["activation_date"] == "2025-11-01"
    assert caf_rec["activation_date_original"] == "01-11-2025"

    # Verify rejected scientific-notation row
    assert len(result["rejected_rows"]) == 1
    rej = result["rejected_rows"][0]
    assert rej["sheet_name"] == "CDR"
    assert rej["source_row"] == 3
    assert "scientific notation" in rej["reason"]

    # Warnings kept separate (unmapped Packets + +05:30 assumed on CDR & IPDR)
    assert any("Unmapped columns" in w["message"] for w in result["warnings"])
    assert any(
        w["sheet_name"] == "CDR" and w["source_row"] == 2 and "+05:30" in w["message"]
        for w in result["warnings"]
    )
    assert any(
        w["sheet_name"] == "IPDR" and w["source_row"] == 2 and "+05:30" in w["message"]
        for w in result["warnings"]
    )


def test_import_file_rejects_blank_evidence_ref(tmp_path: Path) -> None:
    csv_path = tmp_path / "dummy.csv"
    csv_path.write_text("Calling No,Called No,Call DateTime\n00111,00222,2026-01-01 00:00:00\n", encoding="utf-8")

    with pytest.raises(ValueError, match="evidence_ref"):
        import_file(csv_path, "   ")


def test_import_file_csv_with_unknown_type_rejected(tmp_path: Path) -> None:
    csv_path = tmp_path / "ambiguous.csv"
    csv_path.write_text("Calling No,Source IP\n00111,10.0.0.1\n", encoding="utf-8")

    with pytest.warns(UserWarning, match="UNKNOWN"):
        result = import_file(csv_path, "EV-UNK-001")

    assert result["evidence_ref"] == "EV-UNK-001"
    assert result["records"] == []
    assert len(result["rejected_rows"]) == 1
    assert result["rejected_rows"][0]["sheet_name"] is None
    assert result["rejected_rows"][0]["source_row"] == 2
    assert "Unknown dataset type" in result["rejected_rows"][0]["reason"]
    assert any("UNKNOWN" in w["message"] for w in result["warnings"])


SAMPLE_DIR = Path(__file__).resolve().parent.parent / "sample_data"


@pytest.mark.parametrize(
    ("filename", "expected_accepted", "expected_rejected"),
    [
        ("cdr_sample.csv", 2, 3),
        ("cdr_sample.xlsx", 2, 2),
        ("ipdr_sample.csv", 3, 2),
        ("ipdr_sample.xlsx", 2, 2),
        ("caf_sample.csv", 2, 3),
        ("caf_sample.xlsx", 2, 2),
    ],
)
def test_import_all_sample_files(
    filename: str, expected_accepted: int, expected_rejected: int
) -> None:
    sample_path = SAMPLE_DIR / filename
    assert sample_path.is_file(), f"Missing sample file: {sample_path}"

    with pytest.warns(UserWarning):
        result = import_file(sample_path, f"SAMPLE-{filename}")

    assert result["evidence_ref"] == f"SAMPLE-{filename}"
    assert len(result["records"]) == expected_accepted
    assert len(result["rejected_rows"]) == expected_rejected
    for rej in result["rejected_rows"]:
        assert "sheet_name" in rej
        assert "source_row" in rej
        assert rej["reason"]
    assert isinstance(result["warnings"], list)
    assert len(result["warnings"]) >= 1
