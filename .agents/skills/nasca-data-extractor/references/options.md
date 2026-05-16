# Nasca Data Extractor Options

## Supported Inputs

- Files: `.pdf`, `.doc`, `.docx`, `.ppt`, `.pptx`, `.xls`, `.xlsx`
- Directories: non-recursive batch over supported file extensions
- YouTube URLs: transcript and metadata Markdown

## Environment Requirements

- Windows 10/11 for Office COM extraction
- Python 3.9+
- `pip install -r requirements.txt`
- Microsoft Office desktop apps for Word, Excel, and PowerPoint extraction
- Optional Adobe Acrobat for Acrobat PDF extraction
- Optional `opendataloader-pdf` and Java 11+ for non-encrypted PDF `--pdf-engine auto` or `opendataloader`

## PDF Engine Selection

- `win32`: default; Acrobat COM then Word COM. Required for encrypted/DRM PDFs.
- `opendataloader`: optional Markdown-only OpenDataLoader path for non-encrypted PDFs.
- `auto`: try OpenDataLoader first, then fall back to `win32`; use only for non-encrypted PDFs.

## Password Handling

Prefer `--password-env NAME` over inline password arguments:

```bash
DOC_PASSWORD='secret' python3 .agents/skills/nasca-data-extractor/scripts/extract_markdown.py secure.pdf --password-env DOC_PASSWORD --prefer-word --pdf-engine win32
```

Never echo the password value back to the user.

## Output

The helper prints Markdown to stdout. For directory mode, each generated Markdown document is preceded by a level-two heading using the `.md` filename.
