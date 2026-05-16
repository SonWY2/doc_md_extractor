"""Unit tests for PDF engine routing."""
import importlib
import types
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import main
import src.extractor
from src.extractors.pdf_extractor import PdfExtractor


def _pdf(tmp_path: Path) -> Path:
    path = tmp_path / "sample.pdf"
    path.write_bytes(b"%PDF-1.7\n")
    return path


class PdfEngineRoutingTests(unittest.TestCase):
    def test_auto_with_password_uses_word_without_opendataloader(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = _pdf(Path(tmp))
            extractor = PdfExtractor(password="secret", pdf_engine="auto")
            calls = []

            extractor._extract_via_opendataloader = (
                lambda abs_path: calls.append("opendataloader") or "opendataloader"
            )
            extractor._extract_via_acrobat = (
                lambda abs_path: calls.append("acrobat") or "acrobat"
            )
            extractor._extract_via_word = lambda abs_path: calls.append("word") or "word"

            self.assertEqual(extractor.extract(pdf), "word")
            self.assertEqual(calls, ["word"])

    def test_prefer_word_uses_word_without_opendataloader(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = _pdf(Path(tmp))
            extractor = PdfExtractor(prefer_word=True, pdf_engine="auto")
            calls = []

            extractor._extract_via_opendataloader = (
                lambda abs_path: calls.append("opendataloader") or "opendataloader"
            )
            extractor._extract_via_acrobat = (
                lambda abs_path: calls.append("acrobat") or "acrobat"
            )
            extractor._extract_via_word = lambda abs_path: calls.append("word") or "word"

            self.assertEqual(extractor.extract(pdf), "word")
            self.assertEqual(calls, ["word"])

    def test_opendataloader_engine_reports_optional_dependency(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = _pdf(Path(tmp))
            extractor = PdfExtractor(pdf_engine="opendataloader")

            def missing_package(name):
                raise ImportError("missing")

            with patch.object(importlib, "import_module", missing_package):
                with self.assertRaisesRegex(RuntimeError, "pip install opendataloader-pdf"):
                    extractor.extract(pdf)

    def test_opendataloader_requests_markdown_only_and_returns_markdown(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = _pdf(Path(tmp))
            extractor = PdfExtractor(pdf_engine="opendataloader")
            calls = []

            def run_jar(args, quiet=False):
                calls.append((args, quiet))
                return "\n\n# 제목\n\n본문\n\n"

            fake_runner = types.SimpleNamespace(run_jar=run_jar)

            with patch.object(importlib, "import_module", return_value=fake_runner):
                result = extractor.extract(pdf)

            args, quiet = calls[0]
            self.assertEqual(result, "# 제목\n\n본문")
            self.assertTrue(quiet)
            self.assertIn("--format", args)
            self.assertEqual(args[args.index("--format") + 1], "markdown")
            self.assertIn("--to-stdout", args)
            self.assertNotIn("json", args)
            self.assertNotIn("html", args)

    def test_auto_falls_back_to_win32_when_opendataloader_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = _pdf(Path(tmp))
            extractor = PdfExtractor(pdf_engine="auto")
            calls = []

            def fail_opendataloader(abs_path):
                calls.append("opendataloader")
                raise RuntimeError("odl failed")

            def fail_acrobat(abs_path):
                calls.append("acrobat")
                raise RuntimeError("acrobat failed")

            extractor._extract_via_opendataloader = fail_opendataloader
            extractor._extract_via_acrobat = fail_acrobat
            extractor._extract_via_word = lambda abs_path: calls.append("word") or "word"

            self.assertEqual(extractor.extract(pdf), "word")
            self.assertEqual(calls, ["opendataloader", "acrobat", "word"])

    def test_data_extractor_passes_pdf_engine_to_pdf_extractor(self):
        with patch.object(src.extractor, "PdfExtractor") as pdf_class:
            src.extractor.DataExtractor(pdf_engine="auto")

        self.assertEqual(pdf_class.call_args.kwargs["pdf_engine"], "auto")

    def test_cli_defaults_pdf_engine_to_win32_and_accepts_auto(self):
        parser = main.build_parser()

        default_args = parser.parse_args(["sample.pdf"])
        auto_args = parser.parse_args(["sample.pdf", "--pdf-engine", "auto"])

        self.assertEqual(default_args.pdf_engine, "win32")
        self.assertEqual(auto_args.pdf_engine, "auto")


if __name__ == "__main__":
    unittest.main()
