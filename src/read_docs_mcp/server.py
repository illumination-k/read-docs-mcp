import logging
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from read_docs_mcp.reader.doc import DOCXReader
from read_docs_mcp.reader.excel import ExcelReader
from read_docs_mcp.reader.pdf import PDFReader
from read_docs_mcp.reader.pptx import PPTXReader

logger = logging.getLogger("read_docs_mcp")

mcp = FastMCP("read-docs-mcp")

docx_reader = DOCXReader()
excel_reader = ExcelReader()
pdf_reader = PDFReader()
pptx_reader = PPTXReader()


@mcp.tool()
def read_document(file_path: str) -> str:
    """
    Read content from various document formats (PDF, DOCX, XLSX, PPTX).

    Args:
        file_path: Path to the document file to read

    Returns:
        The text content extracted from the document
    """
    path = Path(file_path)
    logger.debug("Reading document from path: %s", path)

    if not path.exists():
        msg = f"File not found: {file_path}"
        raise FileNotFoundError(msg)

    if not path.is_file():
        msg = f"Path is not a file: {file_path}"
        raise ValueError(msg)

    suffix = path.suffix.lower()

    if suffix in [".docx", ".doc"]:
        return docx_reader.read(path)
    if suffix in [".xlsx", ".xls"]:
        return excel_reader.read(path)
    if suffix == ".pdf":
        return pdf_reader.read(path)
    if suffix in [".pptx", ".ppt"]:
        return pptx_reader.read(path)
    msg = f"Unsupported file type: {suffix}. Supported formats: PDF, DOCX, DOC, XLSX, XLS, PPTX, PPT"
    raise ValueError(msg)


def main():
    mcp.run()


if __name__ == "__main__":
    main()
