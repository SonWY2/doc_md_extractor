"""Word (.docx) 단독 추출 테스트"""
import sys
import logging
from pathlib import Path

ROOT = Path(__file__).parent
sys.path.insert(0, str(ROOT))

logging.basicConfig(level=logging.DEBUG, format="%(asctime)s [%(levelname)s] %(name)s: %(message)s")
logger = logging.getLogger("test_word")

TEST_DATA = ROOT / "test_data"
OUTPUT = ROOT / "output"
OUTPUT.mkdir(exist_ok=True)

from src.extractors.word_extractor import WordExtractor

docx_files = list(TEST_DATA.glob("*.docx"))
if not docx_files:
    print("! No .docx files found")
    sys.exit(1)

f = docx_files[0]
print(f"File: {f.name}")
ex = WordExtractor()
out = ex.extract_to_file(f, OUTPUT)
content = out.read_text(encoding="utf-8")
print(f"Output: {out.name}  ({out.stat().st_size:,} bytes, {len(content.splitlines())} lines)")
print("\n--- CONTENT PREVIEW (first 1000 chars) ---")
print(content[:1000])
print("\n--- DONE ---")
