"""
PowerPoint (.ppt, .pptx) extractor using pywin32 COM automation.

Opens PowerPoint application headlessly so encrypted/protected presentations
can be read via the running application context.
"""
import logging
from pathlib import Path
from typing import Optional

from ..base import BaseExtractor
from ..utils.com_utils import ppt_app_context
from ..utils.markdown_utils import clean_text, heading, table_to_markdown

logger = logging.getLogger(__name__)

# PowerPoint shape type constants
PPT_SHAPE_TYPE_TABLE = 19
PPT_SHAPE_TYPE_CHART = 3
PPT_SHAPE_TYPE_GROUP = 6
PPT_SHAPE_TYPE_PICTURE = 13
PPT_SHAPE_TYPE_PLACEHOLDER = 14

# Placeholder type constants
PP_TITLE = 1
PP_BODY = 2
PP_SUBTITLE = 3


class PptExtractor(BaseExtractor):
    """
    Extracts text from PowerPoint presentations (.ppt, .pptx) using pywin32 COM.

    Each slide's title and text boxes are extracted. Tables are rendered as
    Markdown tables. Speaker notes are appended as a blockquote.
    """

    SUPPORTED_EXTENSIONS = [".ppt", ".pptx"]

    def __init__(self, password: Optional[str] = None):
        super().__init__(password=password)

    @property
    def supported_extensions(self) -> list[str]:
        return self.SUPPORTED_EXTENSIONS

    def extract(self, path: Path) -> str:
        """Open presentation via COM and extract all text as Markdown."""
        abs_path = str(path.resolve())
        logger.info("Extracting PowerPoint presentation: %s", abs_path)

        with ppt_app_context() as ppt:
            presentation = None
            try:
                open_kwargs = {
                    "FileName": abs_path,
                    "ReadOnly": True,
                    "WithWindow": False,
                }
                if self.password:
                    open_kwargs["Password"] = self.password

                presentation = ppt.Presentations.Open(**open_kwargs)
                md = self._presentation_to_markdown(presentation)
            finally:
                if presentation is not None:
                    try:
                        presentation.Close()
                    except Exception as e:
                        logger.debug("Error closing presentation: %s", e)

        return md

    def _presentation_to_markdown(self, prs) -> str:
        """Convert an open Presentation COM object to Markdown."""
        sections = []

        try:
            slide_count = prs.Slides.Count
        except Exception:
            slide_count = 0

        for slide_idx in range(1, slide_count + 1):
            try:
                slide = prs.Slides(slide_idx)
                slide_md = self._slide_to_markdown(slide, slide_idx)
                if slide_md.strip():
                    sections.append(slide_md)
            except Exception as e:
                logger.debug("Error processing slide %d: %s", slide_idx, e)
                sections.append(f"\n---\n<!-- Slide {slide_idx}: error reading -->\n")

        return "\n\n---\n\n".join(sections)

    def _slide_to_markdown(self, slide, slide_num: int) -> str:
        """Convert a single slide COM object to Markdown."""
        lines = [f"<!-- Slide {slide_num} -->"]
        title_text = ""
        body_parts = []
        table_parts = []
        notes_text = ""

        # Extract notes
        try:
            notes_slide = slide.NotesPage
            notes_tf = notes_slide.Shapes.Placeholders(2).TextFrame
            notes_text = notes_tf.TextRange.Text.strip()
        except Exception:
            pass

        # Iterate shapes sorted by top/left position
        try:
            shapes = slide.Shapes
            shape_list = []
            for i in range(1, shapes.Count + 1):
                try:
                    shape = shapes(i)
                    top = shape.Top if hasattr(shape, "Top") else 999999
                    left = shape.Left if hasattr(shape, "Left") else 999999
                    shape_list.append((top, left, shape))
                except Exception:
                    pass
            shape_list.sort(key=lambda x: (x[0], x[1]))

            for _, _, shape in shape_list:
                self._extract_shape(shape, title_text_ref=[], body_parts=body_parts,
                                    table_parts=table_parts)
                # Capture title separately by placeholder type
                try:
                    if shape.PlaceholderFormat.Type in (PP_TITLE, PP_SUBTITLE):
                        try:
                            title_text = shape.TextFrame.TextRange.Text.strip()
                        except Exception:
                            pass
                except Exception:
                    pass
        except Exception as e:
            logger.debug("Error iterating shapes on slide %d: %s", slide_num, e)

        # Build slide markdown
        if title_text:
            lines.append(heading(title_text, 2))

        for body in body_parts:
            if body.strip():
                lines.append(body)

        for tbl_md in table_parts:
            lines.append(tbl_md)

        if notes_text:
            lines.append("\n> **Notes:**")
            for note_line in notes_text.splitlines():
                lines.append(f"> {note_line}")

        return "\n".join(lines)

    def _extract_shape(self, shape, title_text_ref: list, body_parts: list, table_parts: list):
        """Recursively extract content from a shape."""
        try:
            shape_type = shape.Type
        except Exception:
            return

        # Group shape: recurse
        if shape_type == PPT_SHAPE_TYPE_GROUP:
            try:
                for i in range(1, shape.GroupItems.Count + 1):
                    self._extract_shape(
                        shape.GroupItems(i), title_text_ref, body_parts, table_parts
                    )
            except Exception:
                pass
            return

        # Table
        if shape.HasTable:
            try:
                tbl_md = self._table_com_to_markdown(shape.Table)
                if tbl_md.strip():
                    table_parts.append(tbl_md)
            except Exception as e:
                logger.debug("Error extracting table from shape: %s", e)
            return

        # Text frame
        if shape.HasTextFrame:
            try:
                is_title = False
                try:
                    is_title = shape.PlaceholderFormat.Type in (PP_TITLE, PP_SUBTITLE)
                except Exception:
                    pass

                if not is_title:
                    tf = shape.TextFrame
                    text = tf.TextRange.Text.strip()
                    if text:
                        # Process as bullet list if multiple paragraphs
                        paras = []
                        for i in range(1, tf.TextRange.Paragraphs().Count + 1):
                            try:
                                para = tf.TextRange.Paragraphs(i)
                                para_text = para.Text.strip()
                                if para_text:
                                    indent = para.IndentLevel - 1 if para.IndentLevel > 0 else 0
                                    paras.append("  " * indent + "- " + para_text)
                            except Exception:
                                pass

                        if len(paras) > 1:
                            body_parts.append("\n".join(paras) + "\n")
                        elif paras:
                            body_parts.append(paras[0] + "\n")
                        else:
                            body_parts.append(text + "\n")
            except Exception as e:
                logger.debug("Error extracting text from shape: %s", e)

    def _table_com_to_markdown(self, table) -> str:
        """Convert a PowerPoint Table COM object to Markdown."""
        rows = []
        try:
            for r in range(1, table.Rows.Count + 1):
                row_data = []
                for c in range(1, table.Columns.Count + 1):
                    try:
                        cell = table.Cell(r, c)
                        cell_text = cell.Shape.TextFrame.TextRange.Text.strip()
                        row_data.append(clean_text(cell_text))
                    except Exception:
                        row_data.append("")
                rows.append(row_data)
        except Exception as e:
            logger.debug("Error building table from PPT COM: %s", e)
            return ""

        return table_to_markdown(rows)
