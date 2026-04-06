"""
Base extractor abstract class.
"""
import logging
from abc import ABC, abstractmethod
from pathlib import Path
from typing import Optional

logger = logging.getLogger(__name__)


class BaseExtractor(ABC):
    """Abstract base class for all document extractors."""

    def __init__(self, password: Optional[str] = None):
        """
        Args:
            password: Optional password for password-protected documents.
        """
        self.password = password

    @property
    @abstractmethod
    def supported_extensions(self) -> list[str]:
        """List of file extensions this extractor supports (lowercase, with dot)."""
        ...

    def accepts(self, path: Path) -> bool:
        """Return True if this extractor can handle the given file."""
        return path.suffix.lower() in self.supported_extensions

    @abstractmethod
    def extract(self, path: Path) -> str:
        """
        Extract content from the document and return it as a Markdown string.

        Args:
            path: Absolute path to the document file.

        Returns:
            Markdown-formatted string of the document content.
        """
        ...

    def extract_to_file(self, input_path: Path, output_dir: Path) -> Path:
        """
        Extract document content and save to a .md file.

        Args:
            input_path: Path to the source document.
            output_dir: Directory where the .md file will be written.

        Returns:
            Path to the created .md file.
        """
        output_dir.mkdir(parents=True, exist_ok=True)
        md_content = self.extract(input_path)
        output_path = output_dir / (input_path.stem + ".md")
        output_path.write_text(md_content, encoding="utf-8")
        logger.info("Saved: %s", output_path)
        return output_path
