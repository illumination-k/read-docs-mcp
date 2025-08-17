from pathlib import Path

import pymupdf
import pytest

from src.read_docs_mcp.reader.pdf import PDFReader


@pytest.fixture
def pdf_reader():
    return PDFReader()


@pytest.fixture
def sample_pdf_path():
    return Path(__file__).parent / "fixtures" / "sample.pdf"


def test_pdf_reader_initialization(pdf_reader):
    assert pdf_reader is not None
    assert hasattr(pdf_reader, "read")
    assert hasattr(pdf_reader, "_read")


def test_pdf_reader_read_valid_file(pdf_reader, sample_pdf_path):
    content = pdf_reader.read(sample_pdf_path)

    assert content is not None
    assert isinstance(content, str)
    assert len(content) > 0

    assert "Sample PDF Document" in content
    assert "This is page 1 content" in content
    assert "Page 2 Header" in content
    assert "This is the second page" in content

    assert "--- Page 1 ---" in content
    assert "--- Page 2 ---" in content


def test_pdf_reader_read_with_string_path(pdf_reader, sample_pdf_path):
    content = pdf_reader.read(str(sample_pdf_path))

    assert content is not None
    assert "Sample PDF Document" in content


def test_pdf_reader_file_not_found(pdf_reader):
    non_existent_path = Path("non_existent_file.pdf")

    with pytest.raises(FileNotFoundError) as exc_info:
        pdf_reader.read(non_existent_path)

    assert "PDF file not found" in str(exc_info.value)


def test_pdf_reader_invalid_file_type(pdf_reader, tmp_path):
    invalid_file = tmp_path / "test.txt"
    invalid_file.write_text("This is not a PDF")

    with pytest.raises(ValueError, match="File is not a PDF") as exc_info:
        pdf_reader.read(invalid_file)

    assert "File is not a PDF" in str(exc_info.value)


def test_pdf_reader_empty_pdf(pdf_reader, tmp_path):
    empty_pdf = tmp_path / "empty.pdf"
    doc = pymupdf.open()
    assert isinstance(doc, pymupdf.Document)
    doc.new_page()  # type: ignore[attr-defined]
    doc.save(str(empty_pdf))
    doc.close()

    content = pdf_reader.read(empty_pdf)

    assert content == ""
