from pathlib import Path

import docx

from .base import IReader


class DOCXReader(IReader):
    def _validate_file(self, path: Path) -> None:
        if not path.exists():
            msg = f"DOCX file not found: {path}"
            raise FileNotFoundError(msg)

        if path.suffix.lower() not in [".docx", ".doc"]:
            msg = f"File is not a Word document: {path}"
            raise ValueError(msg)

        if path.suffix.lower() == ".doc":
            msg = "Legacy .doc format is not supported. Please use .docx format."
            raise ValueError(msg)

    def _extract_paragraphs(self, doc) -> list[str]:
        return [para.text for para in doc.paragraphs if para.text.strip()]

    def _extract_tables(self, doc) -> list[str]:
        table_texts = []
        for table in doc.tables:
            table_text = []
            for row in table.rows:
                row_text = [
                    cell.text.strip() for cell in row.cells if cell.text.strip()
                ]
                if row_text:
                    table_text.append(" | ".join(row_text))

            if table_text:
                table_texts.append("\nTable:\n" + "\n".join(table_text) + "\n")
        return table_texts

    def _read(self, path: Path) -> str:
        self._validate_file(path)
        doc = docx.Document(str(path))

        text_content = self._extract_paragraphs(doc)
        text_content.extend(self._extract_tables(doc))

        return "\n\n".join(text_content) if text_content else ""
