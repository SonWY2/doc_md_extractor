"""
Markdown conversion utilities.
"""
import re
from typing import List, Optional


def clean_text(text: str) -> str:
    """Strip excessive whitespace and control characters from text."""
    if not text:
        return ""
    # Remove null bytes and other control chars except newline/tab
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", text)
    # Collapse multiple spaces into one
    text = re.sub(r"[ \t]+", " ", text)
    # Collapse more than 2 consecutive newlines
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def heading(text: str, level: int = 1) -> str:
    """Return markdown heading string."""
    level = max(1, min(6, level))
    return f"{'#' * level} {text.strip()}\n"


def paragraph_to_markdown(text: str) -> str:
    """Convert a plain paragraph to markdown paragraph."""
    text = clean_text(text)
    if not text:
        return ""
    return f"{text}\n"


def table_to_markdown(rows: List[List[str]], has_header: bool = True) -> str:
    """
    Convert a 2D list of strings to a markdown table.

    Args:
        rows: 2D list of cell values.
        has_header: If True, the first row is treated as the header.

    Returns:
        Markdown-formatted table string.
    """
    if not rows:
        return ""

    # Normalize: None -> ""
    norm_rows = [
        [str(cell).strip() if cell is not None else "" for cell in row]
        for row in rows
    ]

    # Filter out completely empty rows
    norm_rows = [r for r in norm_rows if any(c for c in r)]
    if not norm_rows:
        return ""

    # Determine column count
    num_cols = max(len(r) for r in norm_rows)
    # Pad rows with empty strings
    padded_rows = [r + [""] * (num_cols - len(r)) for r in norm_rows]

    # Calculate column widths
    col_widths = [
        max(len(padded_rows[row_idx][col_idx]) for row_idx in range(len(padded_rows)))
        for col_idx in range(num_cols)
    ]
    # Ensure minimum width 3
    col_widths = [max(w, 3) for w in col_widths]

    def fmt_row(row: List[str]) -> str:
        cells = [row[i].ljust(col_widths[i]) for i in range(num_cols)]
        return "| " + " | ".join(cells) + " |"

    lines = []
    if has_header and len(padded_rows) >= 1:
        lines.append(fmt_row(padded_rows[0]))
        lines.append("| " + " | ".join("-" * w for w in col_widths) + " |")
        for row in padded_rows[1:]:
            lines.append(fmt_row(row))
    else:
        for row in padded_rows:
            lines.append(fmt_row(row))

    return "\n".join(lines) + "\n"


def list_item_to_markdown(text: str, level: int = 0, ordered: bool = False, index: int = 1) -> str:
    """Convert a list item to markdown."""
    indent = "  " * level
    if ordered:
        return f"{indent}{index}. {text.strip()}\n"
    else:
        return f"{indent}- {text.strip()}\n"


def sanitize_filename(name: str) -> str:
    """Remove characters not safe for filenames."""
    return re.sub(r'[<>:"/\\|?*]', "_", name)
