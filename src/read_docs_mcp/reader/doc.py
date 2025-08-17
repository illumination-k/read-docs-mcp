from pathlib import Path
import docx

from .base import IReader


class DOCXReader(IReader):
    def _read(self, path: Path) -> str:
        if not path.exists():
            raise FileNotFoundError(f"DOCX file not found: {path}")

        if path.suffix.lower() not in [".docx", ".doc"]:
            raise ValueError(f"File is not a Word document: {path}")

        if path.suffix.lower() == ".doc":
            raise ValueError(
                "Legacy .doc format is not supported. Please use .docx format."
            )

        doc = docx.Document(str(path))
        text_content = []

        for para in doc.paragraphs:
            if para.text.strip():
                text_content.append(para.text)

        for table in doc.tables:
            table_text = []
            for row in table.rows:
                row_text = []
                for cell in row.cells:
                    if cell.text.strip():
                        row_text.append(cell.text.strip())
                if row_text:
                    table_text.append(" | ".join(row_text))

            if table_text:
                text_content.append("\nTable:\n" + "\n".join(table_text) + "\n")

        return "\n\n".join(text_content) if text_content else ""
