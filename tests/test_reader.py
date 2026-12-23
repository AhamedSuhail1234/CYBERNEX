"""Synthetic tests for evidence_import.reader."""

from __future__ import annotations

import datetime as dt
import hashlib
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest
import xlrd

from evidence_import import EvidenceImportError, SheetData, read_file


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _write_csv(path: Path, lines: list[str], encoding: str = "utf-8") -> Path:
    path.write_text("\n".join(lines) + "\n", encoding=encoding)
    return path


def test_csv_metadata_blank_lines_and_leading_zeros(tmp_path: Path) -> None:
    csv_path = _write_csv(
        tmp_path / "synthetic_cdr.csv",
        [
            "Operator: Synthetic Telecom",
            "Report Period: 2026-01-01 to 2026-01-31",
            "",
            "Calling No,Called No,Call Date,Duration,IMEI",
            "",
            "009876543210,001234567890,2026-01-05,0045,001234567890123",
            "00001234,0099887766,2026-01-06,0120,009876543210987",
        ],
    )
    before_hash = _sha256(csv_path)
    before_mtime = csv_path.stat().st_mtime_ns

    sheets = read_file(csv_path)

    assert len(sheets) == 1
    sheet = sheets[0]
    assert isinstance(sheet, SheetData)
    assert sheet.sheet_name is None
    assert sheet.header_row == 4
    assert sheet.headers == [
        "Calling No",
        "Called No",
        "Call Date",
        "Duration",
        "IMEI",
    ]
    assert len(sheet.rows) == 2

    # Row 5 is blank, so data starts at row 6 and continues at row 7.
    assert sheet.rows[0].source_row == 6
    assert sheet.rows[0].values["Calling No"] == "009876543210"
    assert sheet.rows[0].values["Called No"] == "001234567890"
    assert sheet.rows[0].values["Duration"] == "0045"
    assert sheet.rows[0].values["IMEI"] == "001234567890123"

    assert sheet.rows[1].source_row == 7
    assert sheet.rows[1].values["Calling No"] == "00001234"
    assert sheet.rows[1].values["IMEI"] == "009876543210987"

    assert _sha256(csv_path) == before_hash
    assert csv_path.stat().st_mtime_ns == before_mtime


def test_csv_header_on_row_20_is_detected(tmp_path: Path) -> None:
    lines = [f"Metadata line {i}" for i in range(1, 20)]
    lines.append("Source IP,Destination IP,Source Port,Protocol")
    lines.append("10.0.0.1,192.0.2.10,00080,TCP")
    csv_path = _write_csv(tmp_path / "ipdr_row20.csv", lines)

    sheets = read_file(csv_path)

    assert len(sheets) == 1
    assert sheets[0].sheet_name is None
    assert sheets[0].header_row == 20
    assert sheets[0].rows[0].source_row == 21
    assert sheets[0].rows[0].values["Source Port"] == "00080"


def test_csv_header_on_row_21_raises_headerless(tmp_path: Path) -> None:
    lines = [f"Metadata line {i}" for i in range(1, 21)]
    lines.append("Calling No,Called No,Duration")
    lines.append("0987654321,0123456789,30")
    csv_path = _write_csv(tmp_path / "cdr_row21.csv", lines)

    with pytest.raises(EvidenceImportError, match="first 20 rows"):
        read_file(csv_path)


def test_xlsx_multiple_sheets_metadata_blank_lines_and_leading_zeros(
    tmp_path: Path,
) -> None:
    xlsx_path = tmp_path / "synthetic_evidence.xlsx"
    wb = openpyxl.Workbook()

    # Sheet 1: cover/metadata sheet with no recognizable header row (should be skipped)
    cover = wb.active
    cover.title = "Cover"
    cover.append(["Synthetic Evidence Export"])
    cover.append(["Generated for automated test"])

    # Sheet 2: CDR sheet with metadata, blank rows, text leading zeros, and zero-padded int
    cdr = wb.create_sheet("CDR_Data")
    cdr.append(["Case Ref: TEST-001"])
    cdr.append([None, None, None])
    cdr.append(["Calling No", "Called No", "IMSI", "Pin Code"])
    cdr.append([None, None, None, None])
    cdr.append(["0987654321", "00123456", "004041234567890", 5601])
    cdr["D5"].number_format = "000000"

    # Sheet 3: CAF sheet with different columns and metadata
    caf = wb.create_sheet("CAF_Info")
    caf.append(["CAF Summary"])
    caf.append(["CAF ID", "Subscriber Name", "Address", "Mobile No"])
    caf.append(["00042", "Test Subscriber", "12 Synthetic Street", "009988776655"])

    wb.save(xlsx_path)
    wb.close()

    before_hash = _sha256(xlsx_path)
    before_mtime = xlsx_path.stat().st_mtime_ns

    sheets = read_file(xlsx_path)

    assert len(sheets) == 2

    cdr_sheet, caf_sheet = sheets
    assert cdr_sheet.sheet_name == "CDR_Data"
    assert cdr_sheet.header_row == 3
    assert len(cdr_sheet.rows) == 1
    assert cdr_sheet.rows[0].source_row == 5
    assert cdr_sheet.rows[0].values == {
        "Calling No": "0987654321",
        "Called No": "00123456",
        "IMSI": "004041234567890",
        "Pin Code": "005601",
    }

    assert caf_sheet.sheet_name == "CAF_Info"
    assert caf_sheet.header_row == 2
    assert len(caf_sheet.rows) == 1
    assert caf_sheet.rows[0].source_row == 3
    assert caf_sheet.rows[0].values["CAF ID"] == "00042"
    assert caf_sheet.rows[0].values["Mobile No"] == "009988776655"

    assert _sha256(xlsx_path) == before_hash
    assert xlsx_path.stat().st_mtime_ns == before_mtime


def test_xls_reads_multiple_sheets_and_preserves_text_leading_zeros(
    tmp_path: Path,
) -> None:
    # No .xls writer package is installed in .venv, so mock xlrd's workbook API.
    xls_path = tmp_path / "synthetic_legacy.xls"
    xls_path.write_bytes(b"placeholder-non-empty-xls")
    before_hash = _sha256(xls_path)

    class _FakeCell:
        def __init__(self, ctype: int, value: object) -> None:
            self.ctype = ctype
            self.value = value

    class _FakeSheet:
        def __init__(self, rows: list[list[_FakeCell]]) -> None:
            self._rows = rows
            self.nrows = len(rows)
            self.ncols = max((len(r) for r in rows), default=0)

        def cell(self, row_idx: int, col_idx: int) -> _FakeCell:
            row = self._rows[row_idx]
            if col_idx < len(row):
                return row[col_idx]
            return _FakeCell(xlrd.XL_CELL_EMPTY, "")

    class _FakeBook:
        datemode = 0

        def __init__(self) -> None:
            self.released = False
            self.unloaded: list[str] = []
            self._sheets = {
                "Notes": _FakeSheet(
                    [[_FakeCell(xlrd.XL_CELL_TEXT, "Synthetic notes only")]]
                ),
                "IPDR": _FakeSheet(
                    [
                        [_FakeCell(xlrd.XL_CELL_TEXT, "Metadata: Export 1")],
                        [_FakeCell(xlrd.XL_CELL_EMPTY, "")],
                        [
                            _FakeCell(xlrd.XL_CELL_TEXT, "Source IP"),
                            _FakeCell(xlrd.XL_CELL_TEXT, "Destination IP"),
                            _FakeCell(xlrd.XL_CELL_TEXT, "Source Port"),
                            _FakeCell(xlrd.XL_CELL_TEXT, "Calling No"),
                        ],
                        [
                            _FakeCell(xlrd.XL_CELL_TEXT, "10.1.2.3"),
                            _FakeCell(xlrd.XL_CELL_TEXT, "198.51.100.7"),
                            _FakeCell(xlrd.XL_CELL_NUMBER, 443.0),
                            _FakeCell(xlrd.XL_CELL_TEXT, "0009123456"),
                        ],
                    ]
                ),
            }

        def sheet_names(self) -> list[str]:
            return list(self._sheets.keys())

        def sheet_by_name(self, name: str) -> _FakeSheet:
            return self._sheets[name]

        def unload_sheet(self, name: str) -> None:
            self.unloaded.append(name)

        def release_resources(self) -> None:
            self.released = True

    fake_book = _FakeBook()
    with patch("evidence_import.reader.xlrd.open_workbook", return_value=fake_book) as mock_open:
        sheets = read_file(xls_path)

    mock_open.assert_called_once_with(filename=str(xls_path), on_demand=True)
    assert fake_book.released is True
    assert fake_book.unloaded == ["Notes", "IPDR"]
    assert len(sheets) == 1
    assert sheets[0].sheet_name == "IPDR"
    assert sheets[0].header_row == 3
    assert sheets[0].rows[0].source_row == 4
    assert sheets[0].rows[0].values == {
        "Source IP": "10.1.2.3",
        "Destination IP": "198.51.100.7",
        "Source Port": "443",
        "Calling No": "0009123456",
    }
    assert _sha256(xls_path) == before_hash


def test_errors_unsupported_missing_directory(tmp_path: Path) -> None:
    txt_path = tmp_path / "notes.txt"
    txt_path.write_text("Calling No,Called No\n1,2\n", encoding="utf-8")

    with pytest.raises(EvidenceImportError, match="Unsupported file type"):
        read_file(txt_path)

    with pytest.raises(EvidenceImportError, match="File not found"):
        read_file(tmp_path / "does_not_exist.csv")

    with pytest.raises(EvidenceImportError, match="not a file"):
        read_file(tmp_path)


def test_errors_empty_files(tmp_path: Path) -> None:
    zero_csv = tmp_path / "zero.csv"
    zero_csv.write_bytes(b"")
    with pytest.raises(EvidenceImportError, match="empty"):
        read_file(zero_csv)

    blank_csv = tmp_path / "blank.csv"
    blank_csv.write_text("\n   \n\t\n", encoding="utf-8")
    with pytest.raises(EvidenceImportError, match="empty"):
        read_file(blank_csv)

    empty_xlsx = tmp_path / "empty.xlsx"
    wb = openpyxl.Workbook()
    wb.save(empty_xlsx)
    wb.close()
    with pytest.raises(EvidenceImportError, match="empty"):
        read_file(empty_xlsx)


def test_errors_unreadable_corrupt_files(tmp_path: Path) -> None:
    binary_csv = tmp_path / "binary.csv"
    binary_csv.write_bytes(b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR")
    with pytest.raises(EvidenceImportError, match="unreadable"):
        read_file(binary_csv)

    corrupt_xlsx = tmp_path / "corrupt.xlsx"
    corrupt_xlsx.write_bytes(b"not a valid zip archive")
    with pytest.raises(EvidenceImportError, match="Could not read Excel"):
        read_file(corrupt_xlsx)

    corrupt_xls = tmp_path / "corrupt.xls"
    corrupt_xls.write_bytes(b"not a valid legacy xls file")
    with pytest.raises(EvidenceImportError, match="Could not read legacy Excel"):
        read_file(corrupt_xls)


def test_errors_headerless_xlsx(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "headerless.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Unknown"
    ws.append(["Alpha", "Beta", "Gamma"])
    ws.append(["1", "2", "3"])
    wb.save(xlsx_path)
    wb.close()

    with pytest.raises(EvidenceImportError, match="No recognizable"):
        read_file(xlsx_path)


@pytest.mark.parametrize(
    "delimiter",
    [",", ";", "\t", "|"],
    ids=["comma", "semicolon", "tab", "pipe"],
)
def test_csv_supported_delimiters_with_decoy_commas(
    tmp_path: Path, delimiter: str
) -> None:
    decoy_address = '"12 Main St, Block B"' if delimiter == "," else "12 Main St, Block B"
    header = delimiter.join(["Calling No", "Called No", "Address", "Duration"])
    data = delimiter.join(["009876543210", "001234567890", decoy_address, "0045"])
    csv_path = _write_csv(
        tmp_path / f"delim_{ord(delimiter)}.csv",
        [
            "Operator: Synthetic, Telecom, Ltd.",
            header,
            data,
        ],
    )
    before_hash = _sha256(csv_path)
    before_mtime = csv_path.stat().st_mtime_ns

    sheets = read_file(csv_path)

    assert len(sheets) == 1
    sheet = sheets[0]
    assert sheet.sheet_name is None
    assert sheet.header_row == 2
    assert sheet.headers == ["Calling No", "Called No", "Address", "Duration"]
    assert sheet.rows[0].source_row == 3
    assert sheet.rows[0].values == {
        "Calling No": "009876543210",
        "Called No": "001234567890",
        "Address": "12 Main St, Block B",
        "Duration": "0045",
    }
    assert _sha256(csv_path) == before_hash
    assert csv_path.stat().st_mtime_ns == before_mtime


@pytest.mark.parametrize(
    ("encoding", "sample_name"),
    [
        ("utf-8", "Café Subscriber"),
        ("utf-8-sig", "Café Subscriber"),
        ("utf-16", "Café Subscriber"),
        ("cp1252", "Café — £10"),
    ],
)
def test_csv_supported_encodings(
    tmp_path: Path, encoding: str, sample_name: str
) -> None:
    content = (
        "Operator: Synthetic Telecom\n"
        "Calling No,Subscriber Name,Address\n"
        f"009876543210,{sample_name},12 Synthetic Rd\n"
    )
    csv_path = tmp_path / f"enc_{encoding.replace('-', '_')}.csv"
    csv_path.write_bytes(content.encode(encoding))
    before_hash = _sha256(csv_path)
    before_mtime = csv_path.stat().st_mtime_ns

    sheets = read_file(csv_path)

    assert len(sheets) == 1
    sheet = sheets[0]
    assert sheet.header_row == 2
    assert sheet.headers == ["Calling No", "Subscriber Name", "Address"]
    assert sheet.rows[0].source_row == 3
    assert sheet.rows[0].values["Calling No"] == "009876543210"
    assert sheet.rows[0].values["Subscriber Name"] == sample_name
    assert _sha256(csv_path) == before_hash
    assert csv_path.stat().st_mtime_ns == before_mtime


def test_csv_bom_only_is_empty(tmp_path: Path) -> None:
    for name, payload in [("utf8_bom.csv", b"\xef\xbb\xbf"), ("utf16_bom.csv", b"\xff\xfe")]:
        bom_path = tmp_path / name
        bom_path.write_bytes(payload)
        with pytest.raises(EvidenceImportError, match="empty"):
            read_file(bom_path)


def test_csv_unreliable_decoding_errors(tmp_path: Path) -> None:
    # 1. Invalid UTF-8 byte that is also undefined in cp1252 (0x81)
    bad_cp1252 = tmp_path / "bad_cp1252.csv"
    bad_cp1252.write_bytes(b"Calling No,Called No\n0123,\x81456\n")
    with pytest.raises(EvidenceImportError, match="reliable text decoding failed"):
        read_file(bad_cp1252)

    # 2. Corrupted UTF-8 BOM file (must not silently fall back to cp1252)
    bad_utf8_bom = tmp_path / "bad_utf8_bom.csv"
    bad_utf8_bom.write_bytes(b"\xef\xbb\xbfCalling No,Called No\n0123,\xff\xfe\n")
    with pytest.raises(EvidenceImportError, match="utf-8-sig"):
        read_file(bad_utf8_bom)

    # 3. Truncated UTF-16 BOM file (odd byte count)
    bad_utf16 = tmp_path / "bad_utf16.csv"
    bad_utf16.write_bytes(b"\xff\xfeC\x00a\x00l")
    with pytest.raises(EvidenceImportError, match="utf-16"):
        read_file(bad_utf16)

    # 4. UTF-16-LE without BOM (contains NUL bytes -> rejected as unreliable)
    utf16_no_bom = tmp_path / "utf16_no_bom.csv"
    utf16_no_bom.write_bytes("Calling No,Called No\n1,2\n".encode("utf-16-le"))
    with pytest.raises(EvidenceImportError, match="reliable text decoding failed"):
        read_file(utf16_no_bom)

    # 5. Embedded control character / replacement character
    ctrl_csv = tmp_path / "ctrl.csv"
    ctrl_csv.write_bytes(b"Calling No,Called No\n0123,04\x1b56\n")
    with pytest.raises(EvidenceImportError, match="control or replacement"):
        read_file(ctrl_csv)

    repl_csv = tmp_path / "repl.csv"
    repl_csv.write_text("Calling No,Called No\n0123,bad\ufffdval\n", encoding="utf-8")
    with pytest.raises(EvidenceImportError, match="control or replacement"):
        read_file(repl_csv)

    # 6. Invalid byte beyond the first 64 KB chunk
    late_bad = tmp_path / "late_bad.csv"
    padding = b"0011223344,0055667788,0010\n" * 3000  # > 78 KB
    late_bad.write_bytes(b"Calling No,Called No,Duration\n" + padding + b"001,\x81,001\n")
    with pytest.raises(EvidenceImportError, match="reliable text decoding failed"):
        read_file(late_bad)


def test_csv_source_row_after_quoted_multiline_fields(tmp_path: Path) -> None:
    content = (
        'Operator: "Synthetic\n'
        'Telecom Ltd"\n'
        "Calling No,Called No,Address,Duration\n"
        '009876543210,001234567890,"12 Main St\n'
        "Block B\n"
        'City",0045\n'
        "\n"
        "000011112222,000033334444,Single line,0015\n"
        '000055556666,000077778888,"Line 1\n'
        'Line 2",0020\n'
        "000099990000,000088887777,After second multiline,0030"
    )
    csv_path = tmp_path / "multiline_lf.csv"
    csv_path.write_bytes(content.encode("utf-8"))
    before_hash = _sha256(csv_path)
    before_mtime = csv_path.stat().st_mtime_ns

    sheets = read_file(csv_path)

    assert len(sheets) == 1
    sheet = sheets[0]
    assert sheet.header_row == 3
    assert [r.source_row for r in sheet.rows] == [4, 8, 9, 11]
    assert sheet.rows[0].values["Address"] == "12 Main St\nBlock B\nCity"
    assert sheet.rows[1].values["Calling No"] == "000011112222"
    assert sheet.rows[2].values["Address"] == "Line 1\nLine 2"
    assert sheet.rows[3].values["Address"] == "After second multiline"
    assert _sha256(csv_path) == before_hash
    assert csv_path.stat().st_mtime_ns == before_mtime


def test_csv_source_row_after_quoted_multiline_crlf(tmp_path: Path) -> None:
    content = (
        "Calling No,Called No,Address,Duration\r\n"
        '009876543210,001234567890,"12 Main St\r\n'
        'City",0045\r\n'
        "000011112222,000033334444,Next row,0015\r\n"
    )
    csv_path = tmp_path / "multiline_crlf.csv"
    csv_path.write_bytes(content.encode("utf-8"))
    before_hash = _sha256(csv_path)

    sheets = read_file(csv_path)

    assert sheets[0].header_row == 1
    assert [r.source_row for r in sheets[0].rows] == [2, 4]
    assert sheets[0].rows[0].values["Calling No"] == "009876543210"
    assert sheets[0].rows[1].values["Address"] == "Next row"
    assert _sha256(csv_path) == before_hash


def test_xlsx_date_cells_iso_format(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "dates.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CDR_Dates"
    ws.append(["Calling No", "Called No", "Call Date", "Start Time", "End Time"])
    ws.append(
        [
            "009876543210",
            "001234567890",
            dt.date(2026, 3, 15),
            dt.datetime(2026, 3, 15, 9, 5, 7, 123456),
            dt.time(10, 30, 45),
        ]
    )
    wb.save(xlsx_path)
    wb.close()
    before_hash = _sha256(xlsx_path)
    before_mtime = xlsx_path.stat().st_mtime_ns

    sheets = read_file(xlsx_path)

    assert len(sheets) == 1
    row = sheets[0].rows[0]
    assert row.source_row == 2
    assert row.values == {
        "Calling No": "009876543210",
        "Called No": "001234567890",
        "Call Date": "2026-03-15 00:00:00",
        "Start Time": "2026-03-15 09:05:07",
        "End Time": "10:30:45",
    }
    assert _sha256(xlsx_path) == before_hash
    assert xlsx_path.stat().st_mtime_ns == before_mtime


def test_xls_date_cells_iso_format_and_invalid_serial(tmp_path: Path) -> None:
    xls_path = tmp_path / "dates.xls"
    xls_path.write_bytes(b"placeholder-non-empty-xls")
    before_hash = _sha256(xls_path)

    class _FakeCell:
        def __init__(self, ctype: int, value: object) -> None:
            self.ctype = ctype
            self.value = value

    class _FakeSheet:
        def __init__(self, rows: list[list[_FakeCell]]) -> None:
            self._rows = rows
            self.nrows = len(rows)
            self.ncols = max((len(r) for r in rows), default=0)

        def cell(self, row_idx: int, col_idx: int) -> _FakeCell:
            return self._rows[row_idx][col_idx]

    class _FakeBook:
        datemode = 0

        def __init__(self, rows: list[list[_FakeCell]]) -> None:
            self._sheet = _FakeSheet(rows)

        def sheet_names(self) -> list[str]:
            return ["CDR"]

        def sheet_by_name(self, name: str) -> _FakeSheet:
            return self._sheet

        def unload_sheet(self, name: str) -> None:
            pass

        def release_resources(self) -> None:
            pass

    # Excel 1900 epoch serials: 46096.0 -> 2026-03-15 00:00:00; +0.37855324... -> 09:05:07
    date_only_serial = xlrd.xldate.xldate_from_datetime_tuple(
        (2026, 3, 15, 0, 0, 0), 0
    )
    datetime_serial = xlrd.xldate.xldate_from_datetime_tuple(
        (2026, 3, 15, 9, 5, 7), 0
    )
    valid_book = _FakeBook(
        [
            [
                _FakeCell(xlrd.XL_CELL_TEXT, "Calling No"),
                _FakeCell(xlrd.XL_CELL_TEXT, "Call Date"),
                _FakeCell(xlrd.XL_CELL_TEXT, "Start Time"),
            ],
            [
                _FakeCell(xlrd.XL_CELL_TEXT, "009876543210"),
                _FakeCell(xlrd.XL_CELL_DATE, date_only_serial),
                _FakeCell(xlrd.XL_CELL_DATE, datetime_serial),
            ],
        ]
    )
    with patch("evidence_import.reader.xlrd.open_workbook", return_value=valid_book):
        sheets = read_file(xls_path)

    assert sheets[0].rows[0].values == {
        "Calling No": "009876543210",
        "Call Date": "2026-03-15 00:00:00",
        "Start Time": "2026-03-15 09:05:07",
    }
    assert _sha256(xls_path) == before_hash

    invalid_book = _FakeBook(
        [
            [
                _FakeCell(xlrd.XL_CELL_TEXT, "Calling No"),
                _FakeCell(xlrd.XL_CELL_TEXT, "Call Date"),
            ],
            [
                _FakeCell(xlrd.XL_CELL_TEXT, "009876543210"),
                _FakeCell(xlrd.XL_CELL_DATE, -999999.0),
            ],
        ]
    )
    with patch("evidence_import.reader.xlrd.open_workbook", return_value=invalid_book):
        with pytest.raises(EvidenceImportError, match="Invalid Excel date serial"):
            read_file(xls_path)


def test_duplicate_and_blank_headers_csv_and_xlsx(tmp_path: Path) -> None:
    # CSV with duplicate headers, collision with "__2", interior blank header, and trailing blank
    csv_path = _write_csv(
        tmp_path / "dup_blank.csv",
        [
            "Date,Calling No,Date,Date__2,,Called No,",
            "2026-01-01,00111,2026-01-02,marker,blank_val,00222,trailing_val",
        ],
    )
    before_csv_hash = _sha256(csv_path)

    csv_sheets = read_file(csv_path)
    assert csv_sheets[0].headers == [
        "Date",
        "Calling No",
        "Date",
        "Date__2",
        "",
        "Called No",
    ]
    assert csv_sheets[0].rows[0].values == {
        "Date": "2026-01-01",
        "Calling No": "00111",
        "Date__2": "2026-01-02",
        "Date__2__2": "marker",
        "column_5": "blank_val",
        "Called No": "00222",
        "column_7": "trailing_val",
    }
    assert _sha256(csv_path) == before_csv_hash

    # XLSX with duplicate headers and interior/trailing blank headers
    xlsx_path = tmp_path / "dup_blank.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DupBlank"
    ws.append(["Date", "Calling No", None, "Date", "Called No", None])
    ws.append(["2026-02-01", "00333", "mid_val", "2026-02-02", "00444", "end_val"])
    wb.save(xlsx_path)
    wb.close()
    before_xlsx_hash = _sha256(xlsx_path)

    xlsx_sheets = read_file(xlsx_path)
    assert xlsx_sheets[0].headers == ["Date", "Calling No", "", "Date", "Called No"]
    assert xlsx_sheets[0].rows[0].values == {
        "Date": "2026-02-01",
        "Calling No": "00333",
        "column_3": "mid_val",
        "Date__2": "2026-02-02",
        "Called No": "00444",
        "column_6": "end_val",
    }
    assert _sha256(xlsx_path) == before_xlsx_hash
