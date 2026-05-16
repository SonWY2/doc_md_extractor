"""
Main DataExtractor orchestrator.

Usage:
    from src.extractor import DataExtractor

    ex = DataExtractor(output_dir="output", password="secret")
    output_path = ex.process("report.pdf")
    output_path = ex.process("https://www.youtube.com/watch?v=xxx")
"""
import logging
from pathlib import Path
from typing import Optional, Union

from .extractors.pdf_extractor import PdfExtractor, ExtractTimeoutError
from .extractors.word_extractor import WordExtractor
from .extractors.ppt_extractor import PptExtractor
from .extractors.excel_extractor import ExcelExtractor
from .extractors.youtube_extractor import YouTubeExtractor, is_youtube_url

logger = logging.getLogger(__name__)


class DataExtractor:
    """
    Orchestrates extraction from various document types and YouTube URLs.

    Supported inputs:
    - PDF files (.pdf)
    - Word documents (.doc, .docx)
    - PowerPoint presentations (.ppt, .pptx)
    - Excel workbooks (.xls, .xlsx)
    - YouTube URLs

    All outputs are saved as UTF-8 .md files in the specified output directory.
    """

    # Re-export for callers that want to catch it without importing the extractor module
    TimeoutError = ExtractTimeoutError

    def __init__(
        self,
        output_dir: Union[str, Path] = "output",
        password: Optional[str] = None,
        youtube_languages: Optional[list] = None,
        prefer_word_for_pdf: bool = False,
        pdf_open_timeout_sec: int = 120,
        pdf_engine: str = "win32",
    ):
        """
        Args:
            output_dir: Directory where .md files will be saved.
            password: Password for encrypted Office / PDF files.
            youtube_languages: Preferred transcript languages for YouTube
                               (default: ["ko", "en"]).
            prefer_word_for_pdf: If True, use Word (not Acrobat) to open PDFs.
            pdf_open_timeout_sec: Max seconds to wait for Word to open a PDF.
                                  0 = no timeout (not recommended for large files).
            pdf_engine: PDF extraction engine: "win32", "opendataloader", or "auto".
        """
        self.output_dir = Path(output_dir)
        self.password = password

        # Instantiate extractors
        self._pdf = PdfExtractor(
            password=password,
            prefer_word=prefer_word_for_pdf,
            open_timeout_sec=pdf_open_timeout_sec,
            pdf_engine=pdf_engine,
        )
        self._word = WordExtractor(password=password)
        self._ppt = PptExtractor(password=password)
        self._excel = ExcelExtractor(password=password)
        self._youtube = YouTubeExtractor(languages=youtube_languages or ["ko", "en"])

        # Ordered list of file-based extractors for dispatch
        self._file_extractors = [self._pdf, self._word, self._ppt, self._excel]

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def process(self, source: Union[str, Path]) -> Path:
        """
        Process a single source (file path or YouTube URL) and save to .md.

        Args:
            source: File path or YouTube URL string.

        Returns:
            Path to the generated .md file.

        Raises:
            ValueError: If the source is not supported.
            RuntimeError: If extraction fails.
        """
        source_str = str(source)

        # YouTube URL
        if is_youtube_url(source_str):
            logger.info("Detected YouTube URL: %s", source_str)
            return self._youtube.extract_to_file(source_str, self.output_dir)

        # File path
        path = Path(source_str)
        if not path.exists():
            raise FileNotFoundError(f"File not found: {path}")

        for extractor in self._file_extractors:
            if extractor.accepts(path):
                logger.info(
                    "Using %s for: %s",
                    type(extractor).__name__,
                    path.name,
                )
                return extractor.extract_to_file(path, self.output_dir)

        raise ValueError(
            f"Unsupported file type: '{path.suffix}'. "
            f"Supported extensions: {self._supported_extensions()}"
        )

    def process_batch(self, sources: list) -> list[Path]:
        """
        Process multiple sources (files or URLs).

        Args:
            sources: List of file paths or YouTube URLs.

        Returns:
            List of output .md file paths (skips failures with a warning).
        """
        results = []
        for src in sources:
            try:
                results.append(self.process(src))
            except Exception as e:
                logger.error("Failed to process '%s': %s", src, e)
        return results

    def process_directory(self, directory: Union[str, Path]) -> list[Path]:
        """
        Process all supported files in a directory (non-recursive).

        Args:
            directory: Path to the directory containing source files.

        Returns:
            List of output .md file paths.
        """
        directory = Path(directory)
        if not directory.is_dir():
            raise NotADirectoryError(f"Not a directory: {directory}")

        supported = set(self._supported_extensions())
        files = [f for f in directory.iterdir() if f.suffix.lower() in supported]
        logger.info("Found %d supported files in %s", len(files), directory)
        return self.process_batch(files)

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _supported_extensions(self) -> list[str]:
        exts = []
        for ex in self._file_extractors:
            exts.extend(ex.supported_extensions)
        return exts
