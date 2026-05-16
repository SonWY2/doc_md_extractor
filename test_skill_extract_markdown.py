"""Tests for the nasca-data-extractor skill helper script."""
import importlib.util
import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch


ROOT = Path(__file__).resolve().parent
SCRIPT_PATH = (
    ROOT
    / ".agents"
    / "skills"
    / "nasca-data-extractor"
    / "scripts"
    / "extract_markdown.py"
)


def load_script():
    spec = importlib.util.spec_from_file_location("extract_markdown", SCRIPT_PATH)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class FakeExtractor:
    instances = []
    process_result = None
    process_directory_result = None

    def __init__(self, **kwargs):
        self.kwargs = kwargs
        self.process_calls = []
        self.process_directory_calls = []
        FakeExtractor.instances.append(self)

    def process(self, source):
        self.process_calls.append(source)
        return FakeExtractor.process_result

    def process_directory(self, directory):
        self.process_directory_calls.append(directory)
        return FakeExtractor.process_directory_result


class SkillExtractMarkdownTests(unittest.TestCase):
    def setUp(self):
        FakeExtractor.instances = []
        FakeExtractor.process_result = None
        FakeExtractor.process_directory_result = None

    def test_single_source_writes_markdown_body_to_stdout(self):
        script = load_script()
        with tempfile.TemporaryDirectory() as tmp:
            md = Path(tmp) / "sample.md"
            md.write_text("# Title\n\nBody", encoding="utf-8")
            FakeExtractor.process_result = md
            out = io.StringIO()
            err = io.StringIO()

            code = script.main(["sample.pdf"], out=out, err=err, extractor_cls=FakeExtractor)

        self.assertEqual(code, 0)
        self.assertEqual(out.getvalue(), "# Title\n\nBody\n")
        self.assertEqual(err.getvalue(), "")
        self.assertEqual(FakeExtractor.instances[0].process_calls, ["sample.pdf"])

    def test_directory_writes_each_markdown_body_with_source_headers(self):
        script = load_script()
        with tempfile.TemporaryDirectory() as tmp:
            first = Path(tmp) / "first.md"
            second = Path(tmp) / "second.md"
            first.write_text("First body", encoding="utf-8")
            second.write_text("Second body", encoding="utf-8")
            FakeExtractor.process_directory_result = [first, second]
            out = io.StringIO()
            err = io.StringIO()

            code = script.main(["--dir", "docs"], out=out, err=err, extractor_cls=FakeExtractor)

        self.assertEqual(code, 0)
        self.assertIn("## first.md\n\nFirst body", out.getvalue())
        self.assertIn("## second.md\n\nSecond body", out.getvalue())
        self.assertEqual(err.getvalue(), "")
        self.assertEqual(FakeExtractor.instances[0].process_directory_calls, ["docs"])

    def test_password_env_is_passed_to_data_extractor(self):
        script = load_script()
        with tempfile.TemporaryDirectory() as tmp:
            md = Path(tmp) / "secure.md"
            md.write_text("secure body", encoding="utf-8")
            FakeExtractor.process_result = md
            out = io.StringIO()
            err = io.StringIO()

            with patch.dict(os.environ, {"DOC_PASSWORD": "secret"}, clear=False):
                code = script.main(
                    [
                        "secure.pdf",
                        "--password-env",
                        "DOC_PASSWORD",
                        "--pdf-engine",
                        "win32",
                        "--prefer-word",
                    ],
                    out=out,
                    err=err,
                    extractor_cls=FakeExtractor,
                )

        self.assertEqual(code, 0)
        kwargs = FakeExtractor.instances[0].kwargs
        self.assertEqual(kwargs["password"], "secret")
        self.assertEqual(kwargs["pdf_engine"], "win32")
        self.assertTrue(kwargs["prefer_word_for_pdf"])

    def test_missing_password_env_exits_nonzero_with_clear_error(self):
        script = load_script()
        out = io.StringIO()
        err = io.StringIO()

        with patch.dict(os.environ, {}, clear=True):
            code = script.main(
                ["secure.pdf", "--password-env", "DOC_PASSWORD"],
                out=out,
                err=err,
                extractor_cls=FakeExtractor,
            )

        self.assertEqual(code, 2)
        self.assertEqual(out.getvalue(), "")
        self.assertIn("DOC_PASSWORD", err.getvalue())
        self.assertEqual(FakeExtractor.instances, [])

    def test_pdf_engine_auto_and_timeout_options_are_passed_through(self):
        script = load_script()
        with tempfile.TemporaryDirectory() as tmp:
            md = Path(tmp) / "report.md"
            md.write_text("report body", encoding="utf-8")
            FakeExtractor.process_result = md
            out = io.StringIO()
            err = io.StringIO()

            code = script.main(
                [
                    "report.pdf",
                    "--pdf-engine",
                    "auto",
                    "--pdf-timeout",
                    "77",
                    "--languages",
                    "ko",
                    "en",
                ],
                out=out,
                err=err,
                extractor_cls=FakeExtractor,
            )

        self.assertEqual(code, 0)
        kwargs = FakeExtractor.instances[0].kwargs
        self.assertEqual(kwargs["pdf_engine"], "auto")
        self.assertEqual(kwargs["pdf_open_timeout_sec"], 77)
        self.assertEqual(kwargs["youtube_languages"], ["ko", "en"])


if __name__ == "__main__":
    unittest.main()
