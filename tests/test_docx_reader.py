from pathlib import Path

import docx
import pytest

from src.read_docs_mcp.reader.doc import DOCXReader


@pytest.fixture
def docx_reader():
    return DOCXReader()


@pytest.fixture
def sample_docx_path():
    return Path(__file__).parent / "fixtures" / "sample.docx"


def test_docx_reader_initialization(docx_reader):
    assert docx_reader is not None
    assert hasattr(docx_reader, "read")
    assert hasattr(docx_reader, "_read")


def test_docx_reader_read_valid_file(docx_reader, sample_docx_path):
    content = docx_reader.read(sample_docx_path)

    assert content is not None
    assert isinstance(content, str)
    assert len(content) > 0

    assert "Sample Document" in content
    assert "This is a sample Word document" in content
    assert "It contains multiple paragraphs" in content
    assert "Section 2" in content
    assert "This is the second section" in content

    assert "Table:" in content
    assert "Cell 1,1 | Cell 1,2 | Cell 1,3" in content
    assert "Cell 2,1 | Cell 2,2 | Cell 2,3" in content
    assert "Cell 3,1 | Cell 3,2 | Cell 3,3" in content

    assert "Final paragraph after the table" in content


def test_docx_reader_read_with_string_path(docx_reader, sample_docx_path):
    content = docx_reader.read(str(sample_docx_path))

    assert content is not None
    assert "Sample Document" in content


def test_docx_reader_file_not_found(docx_reader):
    non_existent_path = Path("non_existent_file.docx")

    with pytest.raises(FileNotFoundError) as exc_info:
        docx_reader.read(non_existent_path)

    assert "DOCX file not found" in str(exc_info.value)


def test_docx_reader_invalid_file_type(docx_reader, tmp_path):
    invalid_file = tmp_path / "test.txt"
    invalid_file.write_text("This is not a DOCX")

    with pytest.raises(ValueError, match="File is not a Word document") as exc_info:
        docx_reader.read(invalid_file)

    assert "File is not a Word document" in str(exc_info.value)


def test_docx_reader_legacy_doc_format(docx_reader, tmp_path):
    legacy_file = tmp_path / "test.doc"
    legacy_file.write_text("Legacy doc content")

    with pytest.raises(
        ValueError, match="Legacy .doc format is not supported"
    ) as exc_info:
        docx_reader.read(legacy_file)

    assert "Legacy .doc format is not supported" in str(exc_info.value)


def test_docx_reader_empty_document(docx_reader, tmp_path):
    empty_docx = tmp_path / "empty.docx"
    doc = docx.Document()
    doc.save(str(empty_docx))

    content = docx_reader.read(empty_docx)

    assert content == ""
