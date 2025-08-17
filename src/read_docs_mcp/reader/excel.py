from pathlib import Path

import openpyxl

from .base import IReader


class ExcelReader(IReader):
    def _validate_file(self, path: Path) -> None:
        if not path.exists():
            msg = f"Excel file not found: {path}"
            raise FileNotFoundError(msg)

        if path.suffix.lower() not in [".xlsx", ".xls", ".xlsm"]:
            msg = f"File is not an Excel document: {path}"
            raise ValueError(msg)

        if path.suffix.lower() == ".xls":
            msg = "Legacy .xls format is not supported. Please use .xlsx format."
            raise ValueError(msg)

    def _extract_row_values(self, row) -> list[str]:
        row_values = []
        for cell in row:
            if cell.value is not None:
                row_values.append(str(cell.value))
            else:
                row_values.append("")
        return row_values

    def _format_sheet_data(self, rows_data: list[list[str]]) -> list[str]:
        if not rows_data:
            return []

        max_col_widths = []
        for col_idx in range(max(len(row) for row in rows_data)):
            max_width = max(
                len(row[col_idx]) if col_idx < len(row) else 0 for row in rows_data
            )
            max_col_widths.append(max_width)

        formatted_rows = []
        for row in rows_data:
            formatted_row = " | ".join(
                val.ljust(max_col_widths[i]) if i < len(row) else ""
                for i, val in enumerate(row[: len(max_col_widths)])
            )
            formatted_rows.append(formatted_row)
        return formatted_rows

    def _process_sheet(self, sheet, sheet_name: str) -> str:
        sheet_content = [f"--- Sheet: {sheet_name} ---"]
        rows_data = []

        for row in sheet.iter_rows():
            row_values = self._extract_row_values(row)
            if any(val for val in row_values):
                rows_data.append(row_values)

        formatted_rows = self._format_sheet_data(rows_data)
        sheet_content.extend(formatted_rows)

        return "\n".join(sheet_content) if len(sheet_content) > 1 else ""

    def _read(self, path: Path) -> str:
        self._validate_file(path)
        workbook = openpyxl.load_workbook(str(path), data_only=True)
        text_content = []

        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            sheet_text = self._process_sheet(sheet, sheet_name)
            if sheet_text:
                text_content.append(sheet_text)

        workbook.close()
        return "\n\n".join(text_content) if text_content else ""
