from pathlib import Path

import pytest
from pptx import Presentation

from src.read_docs_mcp.reader.pptx import PPTXReader


@pytest.fixture
def pptx_reader():
    return PPTXReader()


@pytest.fixture
def sample_pptx_path():
    return Path(__file__).parent / "fixtures" / "sample.pptx"


def test_pptx_reader_initialization(pptx_reader):
    assert pptx_reader is not None
    assert hasattr(pptx_reader, "read")
    assert hasattr(pptx_reader, "_read")


def test_pptx_reader_read_valid_file(pptx_reader, sample_pptx_path):
    content = pptx_reader.read(sample_pptx_path)

    assert content is not None
    assert isinstance(content, str)
    assert len(content) > 0

    assert "Sample Presentation" in content
    assert "This is the subtitle" in content
    assert "Second Slide" in content
    assert "Bullet point 1" in content
    assert "Table Slide" in content

    assert "--- Slide 1 ---" in content
    assert "--- Slide 2 ---" in content
    assert "--- Slide 3 ---" in content

    assert "Header 1 | Header 2 | Header 3" in content
    assert "Row 1 Col 1" in content


def test_pptx_reader_read_with_string_path(pptx_reader, sample_pptx_path):
    content = pptx_reader.read(str(sample_pptx_path))

    assert content is not None
    assert "Sample Presentation" in content


def test_pptx_reader_file_not_found(pptx_reader):
    non_existent_path = Path("non_existent_file.pptx")

    with pytest.raises(FileNotFoundError) as exc_info:
        pptx_reader.read(non_existent_path)

    assert "PPTX file not found" in str(exc_info.value)


def test_pptx_reader_invalid_file_type(pptx_reader, tmp_path):
    invalid_file = tmp_path / "test.txt"
    invalid_file.write_text("This is not a PPTX")

    with pytest.raises(ValueError, match="File is not a PPTX") as exc_info:
        pptx_reader.read(invalid_file)

    assert "File is not a PPTX" in str(exc_info.value)


def test_pptx_reader_empty_presentation(pptx_reader, tmp_path):
    empty_pptx = tmp_path / "empty.pptx"
    prs = Presentation()
    prs.save(str(empty_pptx))

    content = pptx_reader.read(empty_pptx)

    assert content == ""
