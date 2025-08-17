from pathlib import Path
import openpyxl

from .base import IReader


class ExcelReader(IReader):
    def _read(self, path: Path) -> str:
        if not path.exists():
            raise FileNotFoundError(f"Excel file not found: {path}")

        if path.suffix.lower() not in [".xlsx", ".xls", ".xlsm"]:
            raise ValueError(f"File is not an Excel document: {path}")

        if path.suffix.lower() == ".xls":
            raise ValueError(
                "Legacy .xls format is not supported. Please use .xlsx format."
            )

        workbook = openpyxl.load_workbook(str(path), data_only=True)
        text_content = []

        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            sheet_content = [f"--- Sheet: {sheet_name} ---"]

            rows_data = []
            for row in sheet.iter_rows():
                row_values = []
                for cell in row:
                    if cell.value is not None:
                        row_values.append(str(cell.value))
                    else:
                        row_values.append("")

                if any(val for val in row_values):
                    rows_data.append(row_values)

            if rows_data:
                max_col_widths = []
                for col_idx in range(max(len(row) for row in rows_data)):
                    max_width = max(
                        len(row[col_idx]) if col_idx < len(row) else 0
                        for row in rows_data
                    )
                    max_col_widths.append(max_width)

                for row in rows_data:
                    formatted_row = " | ".join(
                        val.ljust(max_col_widths[i]) if i < len(row) else ""
                        for i, val in enumerate(row[: len(max_col_widths)])
                    )
                    sheet_content.append(formatted_row)

            if len(sheet_content) > 1:
                text_content.append("\n".join(sheet_content))

        workbook.close()
        return "\n\n".join(text_content) if text_content else ""
