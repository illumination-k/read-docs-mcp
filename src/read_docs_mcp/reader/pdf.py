from pathlib import Path

import pymupdf

from .base import IReader


class PDFReader(IReader):
    def _read(self, path: Path) -> str:
        if not path.exists():
            msg = f"PDF file not found: {path}"
            raise FileNotFoundError(msg)

        if path.suffix.lower() != ".pdf":
            msg = f"File is not a PDF: {path}"
            raise ValueError(msg)

        with pymupdf.open(str(path)) as doc:
            text_content = []
            for page_num, page in enumerate(doc, start=1):
                page_text = page.get_text()
                if page_text.strip():
                    text_content.append(f"--- Page {page_num} ---\n{page_text}")

            return "\n\n".join(text_content) if text_content else ""
