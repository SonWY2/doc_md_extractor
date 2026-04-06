"""
Word document (.doc, .docx) extractor using pywin32 COM automation.

Opens Word application headlessly so encrypted/protected documents can be
read via the running application context.
"""
import logging
from pathlib import Path
from typing import Optional

from ..base import BaseExtractor
from ..utils.com_utils import word_app_context
from ..utils.markdown_utils import clean_text, heading, table_to_markdown, list_item_to_markdown

logger = logging.getLogger(__name__)

# Word constants
WD_OUTLINE_LEVEL_BODY_TEXT = 10
WD_LIST_BULLET = 2
WD_LIST_NUMBER = 3


class WordExtractor(BaseExtractor):
    """
    Extracts text from Word documents (.doc, .docx) using pywin32 COM.

    The document is opened invisibly via Word.Application so that
    encrypted/password-protected content is accessible.
    """

    SUPPORTED_EXTENSIONS = [".doc", ".docx"]

    def __init__(self, password: Optional[str] = None):
        super().__init__(password=password)

    @property
    def supported_extensions(self) -> list[str]:
        return self.SUPPORTED_EXTENSIONS

    def extract(self, path: Path) -> str:
        """Open Word document via COM and extract all text as Markdown."""
        abs_path = str(path.resolve())
        logger.info("Extracting Word document: %s", abs_path)

        with word_app_context() as word:
            doc = None
            try:
                open_kwargs = {
                    "FileName": abs_path,
                    "ReadOnly": True,
                    "AddToRecentFiles": False,
                    "Visible": False,
                }
                if self.password:
                    open_kwargs["PasswordDocument"] = self.password

                doc = word.Documents.Open(**open_kwargs)
                md = self._document_to_markdown(doc)
            finally:
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception as e:
                        logger.debug("Error closing Word doc: %s", e)

        return md

    def _document_to_markdown(self, doc) -> str:
        """Convert an open Word Document COM object to Markdown."""
        lines = []

        # Document title from built-in properties, if available
        try:
            title = doc.BuiltInDocumentProperties("Title").Value
            if title and title.strip():
                lines.append(heading(title, 1))
                lines.append("")
        except Exception:
            pass

        # Iterate paragraphs — Word's Paragraphs collection includes table cell
        # text as well, so we skip those and handle tables separately below.
        # We'll track which paragraphs are inside tables.
        try:
            table_para_ranges = set()
            for tbl in doc.Tables:
                try:
                    for cell in tbl.Range.Cells:
                        try:
                            for para in cell.Range.Paragraphs:
                                table_para_ranges.add(para.Range.Start)
                        except Exception:
                            pass
                except Exception:
                    pass
        except Exception:
            table_para_ranges = set()

        # Collect ordered table ranges to interleave with paragraphs
        tables_by_start = {}
        try:
            for tbl in doc.Tables:
                try:
                    start = tbl.Range.Start
                    tables_by_start[start] = tbl
                except Exception:
                    pass
        except Exception:
            pass

        emitted_tables = set()

        for para in doc.Paragraphs:
            try:
                para_start = para.Range.Start

                # Check if a table starts just before / at this position
                for tbl_start, tbl in list(tables_by_start.items()):
                    if tbl_start not in emitted_tables and tbl_start <= para_start:
                        md_table = self._table_to_markdown(tbl)
                        if md_table:
                            lines.append(md_table)
                            lines.append("")
                        emitted_tables.add(tbl_start)

                # Skip if this paragraph is inside a table (already handled)
                if para_start in table_para_ranges:
                    continue

                para_text = para.Range.Text.rstrip("\r\n\x07")
                if not para_text.strip():
                    # Preserve a single blank line between content
                    if lines and lines[-1] != "":
                        lines.append("")
                    continue

                md_line = self._paragraph_to_markdown(para, para_text)
                if md_line:
                    lines.append(md_line)

            except Exception as e:
                logger.debug("Error processing paragraph: %s", e)
                continue

        # Emit any remaining tables not yet emitted
        for tbl_start, tbl in tables_by_start.items():
            if tbl_start not in emitted_tables:
                md_table = self._table_to_markdown(tbl)
                if md_table:
                    lines.append(md_table)
                    lines.append("")

        return clean_text("\n".join(lines))

    def _paragraph_to_markdown(self, para, text: str) -> str:
        """Convert a Word paragraph COM object to a Markdown string."""
        try:
            style_name = para.Style.NameLocal.lower()
        except Exception:
            style_name = ""

        # Detect heading styles
        for level in range(1, 7):
            if f"heading {level}" in style_name or f"제목 {level}" in style_name:
                return heading(text, level)

        # Detect list style
        try:
            list_format = para.Range.ListFormat
            list_type = list_format.ListType
            # wdListBullet = 2, wdListSimpleNumbering = 3
            if list_type == 2:
                return list_item_to_markdown(text, ordered=False)
            elif list_type in (3, 4, 5):
                return list_item_to_markdown(text, ordered=True)
        except Exception:
            pass

        # Normal paragraph
        return f"{text}\n"

    def _table_to_markdown(self, tbl) -> str:
        """Convert a Word Table COM object to Markdown."""
        rows = []
        try:
            row_count = tbl.Rows.Count
            col_count = tbl.Columns.Count
        except Exception as e:
            logger.debug("Error getting table dimensions: %s", e)
            return ""

        for r in range(1, row_count + 1):
            cells = []
            for c in range(1, col_count + 1):
                try:
                    cell = tbl.Cell(r, c)
                    cell_text = cell.Range.Text.rstrip("\r\n\x07")
                    cells.append(clean_text(cell_text))
                except Exception:
                    cells.append("")
            rows.append(cells)

        return table_to_markdown(rows)
