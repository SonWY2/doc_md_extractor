"""
test_data 폴더의 파일들을 실제 추출 테스트합니다.
"""
import sys
import os
import logging
from pathlib import Path

# 경로 설정
ROOT = Path(__file__).parent
sys.path.insert(0, str(ROOT))
os.makedirs("output", exist_ok=True)

logging.basicConfig(
    level=logging.DEBUG,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("test_run")

TEST_DATA = ROOT / "test_data"
OUTPUT = ROOT / "output"

results = {}

# ─────────────────────────────────────────────
# 1. Word (.docx)
# ─────────────────────────────────────────────
print("\n" + "="*60)
print("TEST 1: Word (.docx)")
print("="*60)
try:
    from src.extractors.word_extractor import WordExtractor
    docx_files = list(TEST_DATA.glob("*.docx"))
    if docx_files:
        f = docx_files[0]
        print(f"  File: {f.name}")
        ex = WordExtractor()
        out = ex.extract_to_file(f, OUTPUT)
        content = out.read_text(encoding="utf-8")
        print(f"  ✓ Output: {out.name}")
        print(f"  ✓ Size: {out.stat().st_size:,} bytes")
        print(f"  ✓ Lines: {len(content.splitlines())}")
        print(f"  --- First 500 chars ---")
        print(content[:500])
        results["word"] = "OK"
    else:
        print("  ! No .docx files found")
        results["word"] = "SKIP"
except Exception as e:
    logger.exception("Word test failed")
    results["word"] = f"FAIL: {e}"

# ─────────────────────────────────────────────
# 2. Excel (.xlsx)
# ─────────────────────────────────────────────
print("\n" + "="*60)
print("TEST 2: Excel (.xlsx)")
print("="*60)
try:
    from src.extractors.excel_extractor import ExcelExtractor
    xlsx_files = list(TEST_DATA.glob("*.xlsx"))
    if xlsx_files:
        f = xlsx_files[0]
        print(f"  File: {f.name}")
        ex = ExcelExtractor()
        out = ex.extract_to_file(f, OUTPUT)
        content = out.read_text(encoding="utf-8")
        print(f"  ✓ Output: {out.name}")
        print(f"  ✓ Size: {out.stat().st_size:,} bytes")
        print(f"  ✓ Lines: {len(content.splitlines())}")
        print(f"  --- First 500 chars ---")
        print(content[:500])
        results["excel"] = "OK"
    else:
        print("  ! No .xlsx files found")
        results["excel"] = "SKIP"
except Exception as e:
    logger.exception("Excel test failed")
    results["excel"] = f"FAIL: {e}"

# ─────────────────────────────────────────────
# 3. PowerPoint (.pptx)
# ─────────────────────────────────────────────
print("\n" + "="*60)
print("TEST 3: PowerPoint (.pptx)")
print("="*60)
try:
    from src.extractors.ppt_extractor import PptExtractor
    pptx_files = list(TEST_DATA.glob("*.pptx"))
    if pptx_files:
        f = pptx_files[0]
        print(f"  File: {f.name}")
        ex = PptExtractor()
        out = ex.extract_to_file(f, OUTPUT)
        content = out.read_text(encoding="utf-8")
        print(f"  ✓ Output: {out.name}")
        print(f"  ✓ Size: {out.stat().st_size:,} bytes")
        print(f"  ✓ Lines: {len(content.splitlines())}")
        print(f"  --- First 500 chars ---")
        print(content[:500])
        results["pptx"] = "OK"
    else:
        print("  ! No .pptx files found")
        results["pptx"] = "SKIP"
except Exception as e:
    logger.exception("PowerPoint test failed")
    results["pptx"] = f"FAIL: {e}"

# ─────────────────────────────────────────────
# 4. PDF
# ─────────────────────────────────────────────
print("\n" + "="*60)
print("TEST 4: PDF")
print("="*60)
try:
    from src.extractors.pdf_extractor import PdfExtractor
    pdf_files = list(TEST_DATA.glob("*.pdf"))
    if pdf_files:
        f = pdf_files[0]
        print(f"  File: {f.name}")
        ex = PdfExtractor()
        out = ex.extract_to_file(f, OUTPUT)
        content = out.read_text(encoding="utf-8")
        print(f"  ✓ Output: {out.name}")
        print(f"  ✓ Size: {out.stat().st_size:,} bytes")
        print(f"  ✓ Lines: {len(content.splitlines())}")
        print(f"  --- First 500 chars ---")
        print(content[:500])
        results["pdf"] = "OK"
    else:
        print("  ! No .pdf files found")
        results["pdf"] = "SKIP"
except Exception as e:
    logger.exception("PDF test failed")
    results["pdf"] = f"FAIL: {e}"

# ─────────────────────────────────────────────
# Summary
# ─────────────────────────────────────────────
print("\n" + "="*60)
print("SUMMARY")
print("="*60)
for name, status in results.items():
    icon = "✓" if status == "OK" else ("⚠" if status == "SKIP" else "✗")
    print(f"  {icon} {name:10s}: {status}")
print()
print(f"Output files in: {OUTPUT}")
for md in sorted(OUTPUT.glob("*.md")):
    print(f"  - {md.name} ({md.stat().st_size:,} bytes)")
