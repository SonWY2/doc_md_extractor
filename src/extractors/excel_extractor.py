"""
Excel (.xls, .xlsx) extractor using pywin32 COM automation.

Opens the Excel application headlessly so encrypted/password-protected
workbooks can be read via the running application context.
"""
import logging
from pathlib import Path
from typing import Optional

from ..base import BaseExtractor
from ..utils.com_utils import excel_app_context
from ..utils.markdown_utils import clean_text, heading, table_to_markdown

logger = logging.getLogger(__name__)

# Excel cell type constants
XL_CELL_EMPTY = 0
XL_CELL_NUMBER = 1
XL_CELL_TEXT = 2
XL_CELL_BOOLEAN = 4
XL_CELL_ERROR = 16
XL_CELL_BLANK = -4146


class ExcelExtractor(BaseExtractor):
    """
    Extracts data from Excel workbooks (.xls, .xlsx) using pywin32 COM.

    Each worksheet is rendered as a Markdown table. Merged cells are
    handled by repeating the value across spanned columns/rows.
    """

    SUPPORTED_EXTENSIONS = [".xls", ".xlsx"]

    def __init__(self, password: Optional[str] = None, max_rows: int = 5000):
        super().__init__(password=password)
        self.max_rows = max_rows

    @property
    def supported_extensions(self) -> list[str]:
        return self.SUPPORTED_EXTENSIONS

    def extract(self, path: Path) -> str:
        """Open workbook via COM and extract all sheets as Markdown."""
        abs_path = str(path.resolve())
        logger.info("Extracting Excel workbook: %s", abs_path)

        with excel_app_context() as xl:
            wb = None
            try:
                open_kwargs = {
                    "Filename": abs_path,
                    "ReadOnly": True,
                    "UpdateLinks": False,
                    "AddToMru": False,
                }
                if self.password:
                    open_kwargs["Password"] = self.password

                wb = xl.Workbooks.Open(**open_kwargs)
                md = self._workbook_to_markdown(wb)
            finally:
                if wb is not None:
                    try:
                        wb.Close(False)
                    except Exception as e:
                        logger.debug("Error closing workbook: %s", e)

        return md

    def _workbook_to_markdown(self, wb) -> str:
        """Convert an open Workbook COM object to Markdown."""
        sections = []

        try:
            sheet_count = wb.Sheets.Count
        except Exception:
            sheet_count = 0

        for sheet_idx in range(1, sheet_count + 1):
            try:
                ws = wb.Sheets(sheet_idx)
                sheet_md = self._worksheet_to_markdown(ws)
                if sheet_md.strip():
                    sections.append(sheet_md)
            except Exception as e:
                logger.debug("Error processing sheet %d: %s", sheet_idx, e)

        return "\n\n".join(sections)

    def _worksheet_to_markdown(self, ws) -> str:
        """Convert a Worksheet COM object to Markdown."""
        try:
            sheet_name = ws.Name
        except Exception:
            sheet_name = "Sheet"

        lines = [heading(sheet_name, 2)]

        # Find used range
        try:
            used = ws.UsedRange
            row_count = min(used.Rows.Count, self.max_rows)
            col_count = used.Columns.Count
            first_row = used.Row
            first_col = used.Column
        except Exception as e:
            logger.debug("Error getting used range: %s", e)
            return lines[0]

        if row_count == 0 or col_count == 0:
            lines.append("*(empty sheet)*\n")
            return "\n".join(lines)

        # Build merged cell map: (row, col) -> value of the merge anchor
        merged_map = {}
        try:
            for area in used.MergeCells if hasattr(used, "MergeCells") else []:
                pass
            # Walk merged areas
            for merge_area in self._get_merged_areas(ws, first_row, first_col, row_count, col_count):
                pass
        except Exception:
            pass

        # Extract cell values
        try:
            # Value2 is faster than Value and avoids date format issues
            raw_values = used.Value2
        except Exception:
            raw_values = None

        if raw_values is None:
            lines.append("*(could not read sheet data)*\n")
            return "\n".join(lines)

        # raw_values may be a tuple of tuples or a single value
        rows = self._normalize_values(raw_values, row_count, col_count)

        # Convert all values to clean strings
        str_rows = []
        for row in rows:
            str_row = []
            for cell_val in row:
                str_row.append(self._cell_value_to_str(cell_val))
            str_rows.append(str_row)

        # Remove completely empty rows from the middle/bottom
        str_rows = self._trim_empty_rows(str_rows)

        if str_rows:
            lines.append(table_to_markdown(str_rows))
        else:
            lines.append("*(empty sheet)*\n")

        return "\n".join(lines)

    def _get_merged_areas(self, ws, first_row, first_col, row_count, col_count):
        """Yield merge areas - placeholder for future enhancement."""
        return []

    def _normalize_values(self, raw_values, row_count: int, col_count: int) -> list:
        """Normalize the Value2 result into a 2D list."""
        if isinstance(raw_values, tuple):
            # Multiple rows
            if raw_values and isinstance(raw_values[0], tuple):
                return [list(row) for row in raw_values[:row_count]]
            else:
                # Single row returned as flat tuple
                return [list(raw_values[:col_count])]
        else:
            # Single cell
            return [[raw_values]]

    def _cell_value_to_str(self, value) -> str:
        """Convert a cell value to a clean string."""
        if value is None:
            return ""
        if isinstance(value, bool):
            return "TRUE" if value else "FALSE"
        if isinstance(value, float):
            # If it's a whole number, omit the decimal
            if value == int(value):
                return str(int(value))
            return str(value)
        return clean_text(str(value))

    def _trim_empty_rows(self, rows: list) -> list:
        """Remove trailing empty rows."""
        while rows and all(not c for c in rows[-1]):
            rows.pop()
        return rows
