"""
PDF extractor using pywin32 COM automation.

Strategy:
1. Try Adobe Acrobat COM (AcroExch.App) — best fidelity for encrypted PDFs.
2. Fall back to opening the PDF via Word.Application (Word 2013+ supports PDF).

Word-based extraction runs Documents.Open() inside a daemon thread so that a
configurable timeout (open_timeout_sec) can interrupt it.  If the timeout
fires, WINWORD.EXE is force-killed and ExtractTimeoutError is raised.
"""
import logging
import importlib
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturesTimeoutError
from pathlib import Path
from typing import Optional

from ..base import BaseExtractor
from ..utils.com_utils import word_app_context
from ..utils.markdown_utils import clean_text, heading, table_to_markdown

logger = logging.getLogger(__name__)


class ExtractTimeoutError(RuntimeError):
    """Raised when PDF extraction via Word exceeds the configured timeout."""


class PdfExtractor(BaseExtractor):
    """
    Extracts text from PDF files using pywin32 COM automation.

    Tries Adobe Acrobat first (AcroExch.App), then falls back to Word.Application
    which can open PDFs natively (Word 2013+).
    """

    SUPPORTED_EXTENSIONS = [".pdf"]
    PDF_ENGINES = {"win32", "opendataloader", "auto"}
    OPENDATALOADER_FORMAT = "markdown"

    def __init__(
        self,
        password: Optional[str] = None,
        prefer_word: bool = False,
        open_timeout_sec: int = 120,
        pdf_engine: str = "win32",
    ):
        """
        Args:
            password: Optional PDF open password.
            prefer_word: If True, skip Adobe Acrobat and use Word directly.
            open_timeout_sec: Maximum seconds to wait for Word to open the PDF.
                              0 means no timeout (not recommended for large files).
            pdf_engine: PDF extraction engine: "win32", "opendataloader", or "auto".
        """
        super().__init__(password=password)
        self.prefer_word = prefer_word
        self.open_timeout_sec = open_timeout_sec
        if pdf_engine not in self.PDF_ENGINES:
            raise ValueError(
                f"Unsupported PDF engine: {pdf_engine!r}. "
                f"Expected one of: {', '.join(sorted(self.PDF_ENGINES))}."
            )
        self.pdf_engine = pdf_engine

    @property
    def supported_extensions(self) -> list[str]:
        return self.SUPPORTED_EXTENSIONS

    def extract(self, path: Path) -> str:
        """Extract PDF text using the configured engine."""
        abs_path = str(path.resolve())
        logger.info("Extracting PDF: %s (engine=%s)", abs_path, self.pdf_engine)

        # Password-protected/DRM PDFs must stay on the Windows-native Word path.
        if self.password or self.prefer_word:
            return self._extract_via_word_or_raise(abs_path)

        if self.pdf_engine == "opendataloader":
            return self._extract_via_opendataloader(abs_path)

        if self.pdf_engine == "auto":
            try:
                return self._extract_via_opendataloader(abs_path)
            except Exception as e:
                logger.warning(
                    "OpenDataLoader PDF extraction failed (%s), trying win32...",
                    e,
                )

        return self._extract_via_win32(abs_path)

    def _extract_via_win32(self, abs_path: str) -> str:
        """Extract PDF text via COM, trying Acrobat then Word."""
        if self.prefer_word:
            return self._extract_via_word_or_raise(abs_path)

        if not self.prefer_word:
            try:
                return self._extract_via_acrobat(abs_path)
            except Exception as e:
                logger.warning("Adobe Acrobat extraction failed (%s), trying Word...", e)

        return self._extract_via_word_or_raise(abs_path)

    def _extract_via_word_or_raise(self, abs_path: str) -> str:
        """Extract PDF text via Word and normalize non-timeout failures."""
        try:
            return self._extract_via_word(abs_path)
        except ExtractTimeoutError:
            raise
        except Exception as e:
            logger.error("Word-based PDF extraction also failed: %s", e)
            raise RuntimeError(
                f"Could not extract PDF '{Path(abs_path).name}'. "
                "Ensure Adobe Acrobat or Microsoft Word (2013+) is installed."
            ) from e

    def _extract_via_opendataloader(self, abs_path: str) -> str:
        """Use the optional OpenDataLoader PDF package to produce Markdown."""
        try:
            runner = importlib.import_module("opendataloader_pdf.runner")
        except ImportError as e:
            raise RuntimeError(
                "OpenDataLoader PDF support is optional. Install it with: "
                "pip install opendataloader-pdf. Java 11+ must also be available."
            ) from e

        try:
            output = runner.run_jar(
                [
                    abs_path,
                    "--format",
                    self.OPENDATALOADER_FORMAT,
                    "--to-stdout",
                    "--quiet",
                ],
                quiet=True,
            )
        except FileNotFoundError as e:
            raise RuntimeError(
                "OpenDataLoader PDF requires Java 11+ on PATH. "
                "Install Java and retry, or use --pdf-engine win32."
            ) from e
        except Exception as e:
            raise RuntimeError(f"OpenDataLoader PDF extraction failed: {e}") from e

        return clean_text(output)

    # ------------------------------------------------------------------
    # Adobe Acrobat via COM
    # ------------------------------------------------------------------

    def _extract_via_acrobat(self, abs_path: str) -> str:
        """Use Adobe Acrobat COM (AcroExch.App) to extract PDF text."""
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        try:
            acrobat = win32com.client.Dispatch("AcroExch.App")
            acrobat.Hide()

            av_doc = win32com.client.Dispatch("AcroExch.AVDoc")
            opened = av_doc.Open(abs_path, "")
            if not opened:
                raise RuntimeError("Acrobat could not open the document.")

            pd_doc = av_doc.GetPDDoc()

            if self.password:
                pd_doc.SetSecurityData("Standard", {"UserPassword": self.password})

            page_count = pd_doc.GetNumPages()
            all_text_parts = []

            for page_idx in range(page_count):
                try:
                    text_part = self._acrobat_page_to_text(pd_doc, page_idx)
                    if text_part:
                        all_text_parts.append(text_part)
                except Exception as e:
                    logger.debug("Error reading Acrobat page %d: %s", page_idx, e)

            av_doc.Close(True)

            try:
                acrobat.CloseAllDocs()
                acrobat.Exit()
            except Exception:
                pass

            md = "\n\n".join(all_text_parts)
            return clean_text(md)
        finally:
            pythoncom.CoUninitialize()

    def _acrobat_page_to_text(self, pd_doc, page_idx: int) -> str:
        """Extract text from a PDF page via Acrobat COM JavaScript execution."""
        try:
            js_obj = pd_doc.GetJSObject()
            if js_obj is None:
                return ""
            num_words = js_obj.getPageNumWords(page_idx)
            words = []
            for w in range(num_words):
                word = js_obj.getPageNthWord(page_idx, w, True)
                if word:
                    words.append(str(word))
            return " ".join(words)
        except Exception as e:
            logger.debug("JS extraction failed for page %d: %s", page_idx, e)
            return ""

    # ------------------------------------------------------------------
    # Microsoft Word via COM (fallback)
    # ------------------------------------------------------------------

    def _extract_via_word(self, abs_path: str) -> str:
        """
        Open PDF in Word (Word 2013+ can read PDFs) and extract text.

        Documents.Open() is executed inside a daemon thread so that
        open_timeout_sec can interrupt the blocking COM call.
        """
        timeout = self.open_timeout_sec if self.open_timeout_sec > 0 else None

        # We need to share the word app object across threads, but COM
        # apartments require initialization per-thread. We therefore run the
        # ENTIRE extraction (open → parse → close) inside the worker thread.
        def _worker():
            with word_app_context() as word:
                doc = None
                try:
                    open_kwargs = {
                        "FileName": abs_path,
                        "ReadOnly": True,
                        "AddToRecentFiles": False,
                        "ConfirmConversions": False,
                    }
                    if self.password:
                        open_kwargs["PasswordDocument"] = self.password

                    doc = word.Documents.Open(**open_kwargs)
                    return self._word_doc_to_markdown(word, doc)
                finally:
                    if doc is not None:
                        try:
                            doc.Close(False)
                        except Exception as e:
                            logger.debug("Error closing Word doc (PDF): %s", e)

        with ThreadPoolExecutor(max_workers=1) as executor:
            future = executor.submit(_worker)
            try:
                result = future.result(timeout=timeout)
                return result
            except FuturesTimeoutError:
                logger.error(
                    "PDF open timed out after %d seconds for: %s",
                    self.open_timeout_sec, abs_path,
                )
                self._kill_winword()
                raise ExtractTimeoutError(
                    f"PDF extraction timed out ({self.open_timeout_sec}s): '{Path(abs_path).name}'. "
                    "The file may be too large or complex for Word to convert. "
                    "Try increasing --pdf-timeout or using Adobe Acrobat."
                )

    @staticmethod
    def _kill_winword():
        """Force-terminate all running WINWORD.EXE processes."""
        try:
            if sys.platform == "win32":
                result = subprocess.run(
                    ["taskkill", "/F", "/IM", "WINWORD.EXE"],
                    capture_output=True, text=True,
                )
                logger.debug("taskkill WINWORD: %s", result.stdout.strip())
        except Exception as e:
            logger.debug("Could not kill WINWORD.EXE: %s", e)

    def _word_doc_to_markdown(self, word, doc) -> str:
        """
        Extract text from a Word Document COM object (opened from PDF).
        Paragraph-only extraction; tables via index-based Cell(r,c) access.
        """
        lines = []

        # Quick content check
        try:
            full_text = doc.Range().Text
            if not full_text.strip():
                return ""
        except Exception:
            pass

        # Collect table start positions for interleaving
        tables_by_start = {}
        try:
            for tbl in doc.Tables:
                try:
                    tables_by_start[tbl.Range.Start] = tbl
                except Exception:
                    pass
        except Exception:
            pass

        # Paragraph positions inside tables (to skip duplicates)
        table_para_starts = set()
        for tbl in tables_by_start.values():
            try:
                row_count = tbl.Rows.Count
                col_count = tbl.Columns.Count
                for r in range(1, row_count + 1):
                    for c in range(1, col_count + 1):
                        try:
                            cell = tbl.Cell(r, c)
                            for para in cell.Range.Paragraphs:
                                table_para_starts.add(para.Range.Start)
                        except Exception:
                            pass
            except Exception:
                pass

        emitted_tables = set()

        for para in doc.Paragraphs:
            try:
                para_start = para.Range.Start

                # Emit pending tables before this paragraph
                for tbl_start, tbl in list(tables_by_start.items()):
                    if tbl_start not in emitted_tables and tbl_start <= para_start:
                        rows = self._word_table_to_rows(tbl)
                        if rows:
                            lines.append(table_to_markdown(rows))
                            lines.append("")
                        emitted_tables.add(tbl_start)

                if para_start in table_para_starts:
                    continue

                text = para.Range.Text.rstrip("\r\n\x07")
                if not text.strip():
                    if lines and lines[-1] != "":
                        lines.append("")
                    continue

                # Heading detection
                try:
                    style_name = para.Style.NameLocal.lower()
                except Exception:
                    style_name = ""

                emitted = False
                for lvl in range(1, 7):
                    if f"heading {lvl}" in style_name:
                        lines.append(heading(text, lvl))
                        emitted = True
                        break
                if not emitted:
                    lines.append(text + "\n")

            except Exception as e:
                logger.debug("Error processing PDF paragraph: %s", e)
                continue

        return clean_text("\n".join(lines))

    def _word_table_to_rows(self, tbl) -> list:
        """
        Extract rows from a Word table COM object using index-based Cell(r,c).
        This avoids the 'This object does not support enumeration' error
        that occurs when iterating tbl.Rows directly in EarlyBind mode.
        """
        rows = []
        try:
            row_count = tbl.Rows.Count
            col_count = tbl.Columns.Count
        except Exception as e:
            logger.debug("Error getting table dimensions (PDF): %s", e)
            return rows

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

        return rows
