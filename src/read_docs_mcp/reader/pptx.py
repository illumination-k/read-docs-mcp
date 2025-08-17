from pathlib import Path

from pptx import Presentation

from .base import IReader


class PPTXReader(IReader):
    def _validate_file(self, path: Path) -> None:
        if not path.exists():
            msg = f"PPTX file not found: {path}"
            raise FileNotFoundError(msg)

        if path.suffix.lower() != ".pptx":
            msg = f"File is not a PPTX: {path}"
            raise ValueError(msg)

    def _extract_table_text(self, table) -> list[str]:
        table_text = []
        for row in table.rows:
            row_text = [cell.text.strip() for cell in row.cells if cell.text]
            if row_text:
                table_text.append(" | ".join(row_text))
        return table_text

    def _extract_slide_text(self, slide, slide_num: int) -> str:
        slide_text = [f"--- Slide {slide_num} ---"]

        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                slide_text.append(shape.text.strip())

            if shape.has_table:
                table_text = self._extract_table_text(shape.table)
                if table_text:
                    slide_text.append("Table:\n" + "\n".join(table_text))

        return "\n".join(slide_text) if len(slide_text) > 1 else ""

    def _read(self, path: Path) -> str:
        self._validate_file(path)
        presentation = Presentation(str(path))
        text_content = []

        for slide_num, slide in enumerate(presentation.slides, start=1):
            slide_content = self._extract_slide_text(slide, slide_num)
            if slide_content:
                text_content.append(slide_content)

        return "\n\n".join(text_content) if text_content else ""
