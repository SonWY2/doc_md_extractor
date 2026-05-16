---
name: nasca-data-extractor
description: Use when an agent needs to extract Markdown from Word, Excel, PowerPoint, PDF, a directory of supported documents, or a YouTube URL in this repository, or when the user asks how to run nasca_data_extractor from Codex or OpenCode.
---

# Nasca Data Extractor

## Purpose

Use this skill to run the repository's document extractor and return the generated Markdown directly to the user. Do not reimplement parsing logic; call the bundled helper script, which delegates to `src.extractor.DataExtractor`.

## Required Workflow

1. Identify the input: a single file path, a directory via `--dir`, or a YouTube URL.
2. If the input is encrypted or DRM-protected, ask for an environment variable name containing the password, or use the one the user provided. Do not put passwords directly in commands.
3. Run `scripts/extract_markdown.py` from this skill folder.
4. Return the script's stdout Markdown as the extraction result. If the script exits nonzero, report stderr and the command used without exposing secret values.

## Commands

From the repository root:

```bash
python3 .agents/skills/nasca-data-extractor/scripts/extract_markdown.py path/to/file.pdf
```

Encrypted document:

```bash
DOC_PASSWORD='...' python3 .agents/skills/nasca-data-extractor/scripts/extract_markdown.py secure.pdf --password-env DOC_PASSWORD --prefer-word --pdf-engine win32
```

Directory:

```bash
python3 .agents/skills/nasca-data-extractor/scripts/extract_markdown.py --dir path/to/documents
```

Non-encrypted PDF with optional OpenDataLoader:

```bash
python3 .agents/skills/nasca-data-extractor/scripts/extract_markdown.py report.pdf --pdf-engine auto
```

## PDF Rules

- Default to `--pdf-engine win32`.
- Use `--prefer-word --pdf-engine win32` for encrypted or DRM-protected PDFs.
- Use `--pdf-engine auto` only for non-encrypted PDFs when higher-structure Markdown is useful and optional OpenDataLoader/Java dependencies may be available.
- OpenDataLoader output is Markdown only; do not request JSON or HTML.

## Useful Options

For the full option summary, read `references/options.md`.

- `--output-dir DIR`: keep generated `.md` files instead of using a temporary directory.
- `--password-env NAME`: read the document password from environment variable `NAME`.
- `--pdf-timeout SECONDS`: Word PDF open timeout, default `120`.
- `--languages ko en`: preferred YouTube transcript languages.
- `--timestamps`: include timestamps in YouTube transcript output.

## Constraints

The Office and encrypted-PDF paths require Windows, pywin32, and desktop Microsoft Office. If running outside Windows, use this skill only for workflows that do not require COM automation, or explain that the extraction must be run in the Windows environment.
