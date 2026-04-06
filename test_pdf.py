"""PDF 단독 추출 테스트"""
import sys
import logging
from pathlib import Path

ROOT = Path(__file__).parent
sys.path.insert(0, str(ROOT))

logging.basicConfig(level=logging.DEBUG, format="%(asctime)s [%(levelname)s] %(name)s: %(message)s")

TEST_DATA = ROOT / "test_data"
OUTPUT = ROOT / "output"
OUTPUT.mkdir(exist_ok=True)

from src.extractors.pdf_extractor import PdfExtractor

pdf_files = list(TEST_DATA.glob("*.pdf"))
if not pdf_files:
    print("! No .pdf files found")
    sys.exit(1)

f = pdf_files[0]
print(f"File: {f.name}")

# prefer_word=True: Word로 PDF 열기 (Acrobat 없는 경우)
ex = PdfExtractor(prefer_word=True)
out = ex.extract_to_file(f, OUTPUT)
content = out.read_text(encoding="utf-8")
print(f"Output: {out.name}  ({out.stat().st_size:,} bytes, {len(content.splitlines())} lines)")
print("\n--- CONTENT PREVIEW (first 1000 chars) ---")
print(content[:1000])
print("\n--- DONE ---")
