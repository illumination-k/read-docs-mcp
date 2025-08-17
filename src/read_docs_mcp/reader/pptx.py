from pathlib import Path
from pptx import Presentation

from .base import IReader


class PPTXReader(IReader):
    def _read(self, path: Path) -> str:
        if not path.exists():
            raise FileNotFoundError(f"PPTX file not found: {path}")

        if not path.suffix.lower() == ".pptx":
            raise ValueError(f"File is not a PPTX: {path}")

        presentation = Presentation(str(path))
        text_content = []

        for slide_num, slide in enumerate(presentation.slides, start=1):
            slide_text = []
            slide_text.append(f"--- Slide {slide_num} ---")

            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text:
                    slide_text.append(shape.text.strip())

                if shape.has_table:
                    table_text = []
                    for row in shape.table.rows:
                        row_text = []
                        for cell in row.cells:
                            if cell.text:
                                row_text.append(cell.text.strip())
                        if row_text:
                            table_text.append(" | ".join(row_text))
                    if table_text:
                        slide_text.append("Table:\n" + "\n".join(table_text))

            if len(slide_text) > 1:
                text_content.append("\n".join(slide_text))

        return "\n\n".join(text_content) if text_content else ""
