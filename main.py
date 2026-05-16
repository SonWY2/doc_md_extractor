"""
CLI entry point for nasca_data_extractor.

Usage examples:
    # Single file
    python main.py path/to/report.pdf

    # With password (encrypted file)
    python main.py path/to/secure.xlsx --password mypassword

    # YouTube URL
    python main.py "https://www.youtube.com/watch?v=dQw4w9WgXcQ"

    # YouTube with preferred languages
    python main.py "https://youtu.be/dQw4w9WgXcQ" --languages ko en

    # Batch: entire directory
    python main.py --dir path/to/documents/

    # Custom output directory
    python main.py report.docx --output extracted/

    # Use Word (not Acrobat) for PDFs with a 60-second timeout
    python main.py report.pdf --prefer-word --pdf-timeout 60

    # Use OpenDataLoader for non-encrypted PDFs, falling back to win32 if needed
    python main.py report.pdf --pdf-engine auto
"""
import argparse
import logging
import sys
from pathlib import Path

from src.extractor import DataExtractor
from src.extractors.pdf_extractor import ExtractTimeoutError


def setup_logging(verbose: bool = False):
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%H:%M:%S",
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="nasca_data_extractor",
        description=(
            "Extract text from PDF, Word, PowerPoint, Excel files and YouTube URLs "
            "into Markdown (.md) format for LLM consumption."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )

    # Source input (mutually exclusive: single source or directory)
    source_group = parser.add_mutually_exclusive_group(required=True)
    source_group.add_argument(
        "source",
        nargs="?",
        metavar="SOURCE",
        help="File path or YouTube URL to extract.",
    )
    source_group.add_argument(
        "--dir",
        metavar="DIRECTORY",
        help="Process all supported files in this directory.",
    )

    # Options
    parser.add_argument(
        "--output", "-o",
        default="output",
        metavar="OUTPUT_DIR",
        help="Directory to write .md files to (default: ./output).",
    )
    parser.add_argument(
        "--password", "-p",
        default=None,
        metavar="PASSWORD",
        help="Password for encrypted documents.",
    )
    parser.add_argument(
        "--languages", "-l",
        nargs="+",
        default=["ko", "en"],
        metavar="LANG",
        help="Preferred transcript languages for YouTube (default: ko en).",
    )
    parser.add_argument(
        "--timestamps",
        action="store_true",
        default=False,
        help="Include timestamps in YouTube transcript.",
    )
    parser.add_argument(
        "--prefer-word",
        action="store_true",
        default=False,
        help="Use Word (not Adobe Acrobat) for PDF extraction.",
    )
    parser.add_argument(
        "--pdf-timeout",
        type=int,
        default=120,
        metavar="SECONDS",
        help=(
            "Maximum seconds to wait for Word to open a PDF (default: 120). "
            "0 = no timeout (not recommended for large files)."
        ),
    )
    parser.add_argument(
        "--pdf-engine",
        choices=["win32", "opendataloader", "auto"],
        default="win32",
        help=(
            "PDF extraction engine (default: win32). "
            "opendataloader is optional and only for non-encrypted PDFs; "
            "auto tries opendataloader then falls back to win32."
        ),
    )
    parser.add_argument(
        "--verbose", "-v",
        action="store_true",
        default=False,
        help="Enable verbose/debug logging.",
    )

    return parser


def main():
    parser = build_parser()
    args = parser.parse_args()

    setup_logging(args.verbose)
    logger = logging.getLogger("main")

    extractor = DataExtractor(
        output_dir=args.output,
        password=args.password,
        youtube_languages=args.languages,
        prefer_word_for_pdf=args.prefer_word,
        pdf_open_timeout_sec=args.pdf_timeout,
        pdf_engine=args.pdf_engine,
    )

    # Override YouTube timestamp setting
    extractor._youtube.include_timestamps = args.timestamps

    if args.dir:
        # Batch directory mode
        try:
            results = extractor.process_directory(args.dir)
            logger.info("Processed %d files → %s", len(results), args.output)
            for r in results:
                print(f"  ✓ {r}")
        except Exception as e:
            logger.error("Directory processing failed: %s", e)
            sys.exit(1)
    else:
        # Single source mode
        try:
            result = extractor.process(args.source)
            print(f"✓ Saved: {result}")
        except FileNotFoundError as e:
            logger.error("%s", e)
            sys.exit(1)
        except ValueError as e:
            logger.error("%s", e)
            sys.exit(1)
        except ExtractTimeoutError as e:
            logger.error("Timeout: %s", e)
            sys.exit(2)
        except Exception as e:
            logger.error("Extraction failed: %s", e)
            if args.verbose:
                import traceback
                traceback.print_exc()
            sys.exit(1)


if __name__ == "__main__":
    main()
