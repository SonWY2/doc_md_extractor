#!/usr/bin/env python3
"""Run nasca_data_extractor and print generated Markdown to stdout."""
from __future__ import annotations

import argparse
import os
import sys
import tempfile
from pathlib import Path
from typing import Iterable, TextIO


REPO_ROOT = Path(__file__).resolve().parents[4]


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="extract_markdown.py",
        description="Extract a supported source to Markdown and print it to stdout.",
    )
    source_group = parser.add_mutually_exclusive_group(required=True)
    source_group.add_argument("source", nargs="?", help="File path or YouTube URL.")
    source_group.add_argument("--dir", dest="directory", help="Directory to process.")
    parser.add_argument(
        "--output-dir",
        help="Optional directory where generated .md files are kept.",
    )
    parser.add_argument(
        "--password-env",
        help="Name of the environment variable containing the document password.",
    )
    parser.add_argument(
        "--pdf-engine",
        choices=["win32", "opendataloader", "auto"],
        default="win32",
        help="PDF engine to pass to DataExtractor.",
    )
    parser.add_argument(
        "--prefer-word",
        action="store_true",
        help="Force Word COM for PDF extraction.",
    )
    parser.add_argument(
        "--pdf-timeout",
        type=int,
        default=120,
        help="Maximum seconds to wait for Word to open a PDF.",
    )
    parser.add_argument(
        "--languages",
        nargs="+",
        default=["ko", "en"],
        help="Preferred YouTube transcript languages.",
    )
    parser.add_argument(
        "--timestamps",
        action="store_true",
        help="Include timestamps in YouTube transcripts.",
    )
    return parser


def resolve_extractor_cls():
    if str(REPO_ROOT) not in sys.path:
        sys.path.insert(0, str(REPO_ROOT))
    from src.extractor import DataExtractor

    return DataExtractor


def read_password(password_env: str | None, err: TextIO) -> tuple[int, str | None]:
    if not password_env:
        return 0, None
    password = os.environ.get(password_env)
    if not password:
        err.write(f"Password environment variable '{password_env}' is not set.\n")
        return 2, None
    return 0, password


def write_markdown(path: Path, out: TextIO) -> None:
    content = path.read_text(encoding="utf-8")
    out.write(content)
    if not content.endswith("\n"):
        out.write("\n")


def write_markdown_group(paths: Iterable[Path], out: TextIO) -> None:
    first = True
    for path in paths:
        if not first:
            out.write("\n")
        first = False
        out.write(f"## {path.name}\n\n")
        write_markdown(Path(path), out)


def run_with_output_dir(args, output_dir: Path, out: TextIO, extractor_cls) -> int:
    extractor = extractor_cls(
        output_dir=output_dir,
        password=args.password,
        youtube_languages=args.languages,
        prefer_word_for_pdf=args.prefer_word,
        pdf_open_timeout_sec=args.pdf_timeout,
        pdf_engine=args.pdf_engine,
    )

    if hasattr(extractor, "_youtube"):
        extractor._youtube.include_timestamps = args.timestamps

    if args.directory:
        output_paths = extractor.process_directory(args.directory)
        write_markdown_group(output_paths, out)
    else:
        output_path = extractor.process(args.source)
        write_markdown(Path(output_path), out)
    return 0


def main(
    argv: list[str] | None = None,
    out: TextIO | None = None,
    err: TextIO | None = None,
    extractor_cls=None,
) -> int:
    out = out or sys.stdout
    err = err or sys.stderr
    parser = build_parser()
    args = parser.parse_args(argv)

    password_status, password = read_password(args.password_env, err)
    if password_status:
        return password_status
    args.password = password

    extractor_cls = extractor_cls or resolve_extractor_cls()

    try:
        if args.output_dir:
            return run_with_output_dir(args, Path(args.output_dir), out, extractor_cls)

        with tempfile.TemporaryDirectory(prefix="nasca-md-") as tmp:
            return run_with_output_dir(args, Path(tmp), out, extractor_cls)
    except Exception as exc:
        err.write(f"Extraction failed: {exc}\n")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
