from pathlib import Path

import openpyxl
import pytest

from src.read_docs_mcp.reader.excel import ExcelReader


@pytest.fixture
def excel_reader():
    return ExcelReader()


@pytest.fixture
def sample_excel_path():
    return Path(__file__).parent / "fixtures" / "sample.xlsx"


def test_excel_reader_initialization(excel_reader):
    assert excel_reader is not None
    assert hasattr(excel_reader, "read")
    assert hasattr(excel_reader, "_read")


def test_excel_reader_read_valid_file(excel_reader, sample_excel_path):
    content = excel_reader.read(sample_excel_path)

    assert content is not None
    assert isinstance(content, str)
    assert len(content) > 0

    assert "--- Sheet: Sheet1 ---" in content
    assert "--- Sheet: Sheet2 ---" in content

    assert "Name" in content
    assert "Age" in content
    assert "City" in content
    assert "Alice" in content
    assert "30" in content
    assert "New York" in content
    assert "Bob" in content
    assert "25" in content
    assert "Los Angeles" in content
    assert "Charlie" in content
    assert "35" in content
    assert "Chicago" in content

    assert "Product" in content
    assert "Price" in content
    assert "Quantity" in content
    assert "Apple" in content
    assert "1.5" in content
    assert "100" in content
    assert "Banana" in content
    assert "0.75" in content
    assert "150" in content


def test_excel_reader_read_with_string_path(excel_reader, sample_excel_path):
    content = excel_reader.read(str(sample_excel_path))

    assert content is not None
    assert "Sheet1" in content
    assert "Alice" in content


def test_excel_reader_file_not_found(excel_reader):
    non_existent_path = Path("non_existent_file.xlsx")

    with pytest.raises(FileNotFoundError) as exc_info:
        excel_reader.read(non_existent_path)

    assert "Excel file not found" in str(exc_info.value)


def test_excel_reader_invalid_file_type(excel_reader, tmp_path):
    invalid_file = tmp_path / "test.txt"
    invalid_file.write_text("This is not an Excel file")

    with pytest.raises(ValueError, match="File is not an Excel document") as exc_info:
        excel_reader.read(invalid_file)

    assert "File is not an Excel document" in str(exc_info.value)


def test_excel_reader_legacy_xls_format(excel_reader, tmp_path):
    legacy_file = tmp_path / "test.xls"
    legacy_file.write_text("Legacy xls content")

    with pytest.raises(
        ValueError, match="Legacy .xls format is not supported"
    ) as exc_info:
        excel_reader.read(legacy_file)

    assert "Legacy .xls format is not supported" in str(exc_info.value)


def test_excel_reader_empty_workbook(excel_reader, tmp_path):
    empty_excel = tmp_path / "empty.xlsx"
    wb = openpyxl.Workbook()
    wb.save(str(empty_excel))

    content = excel_reader.read(empty_excel)

    assert "--- Sheet: Sheet ---" in content or content == ""


def test_excel_reader_xlsm_format(excel_reader, tmp_path):
    xlsm_file = tmp_path / "test.xlsm"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Test"
    ws["B1"] = "Data"
    wb.save(str(xlsm_file))

    content = excel_reader.read(xlsm_file)

    assert "Test" in content
    assert "Data" in content
