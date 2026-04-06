"""PPT 슬라이드 추출 진단 스크립트.

각 슬라이드의 shape별 Type, HasTextFrame, HasTable, TextRange, PlaceholderFormat
정보를 날 것으로 덤프하여 ppt_extractor.py의 누락 원인을 파악합니다.
"""
import sys
import logging
from pathlib import Path

ROOT = Path(__file__).parent
sys.path.insert(0, str(ROOT))

logging.basicConfig(
    level=logging.DEBUG,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("pptx_debug")

TEST_DATA = ROOT / "test_data"
if len(sys.argv) > 1:
    f = Path(sys.argv[1])
else:
    pptx_files = list(TEST_DATA.glob("*.pptx"))
    if not pptx_files:
        print("! No .pptx files found")
        sys.exit(1)
    f = pptx_files[0]

print(f"\nFile: {f.name}\n")

# ─── COM 직접 접근 ──────────────────────────────────────────────────────────────
from src.utils.com_utils import ppt_app_context

PPT_SHAPE_TYPES = {
    1: "AutoShape", 2: "Callout", 3: "Chart", 4: "Comment",
    5: "Freeform", 6: "Group", 7: "EmbeddedOLEObject", 8: "FormControl",
    9: "Line", 10: "LinkedOLEObject", 11: "LinkedPicture", 12: "OLEControl",
    13: "Picture", 14: "Placeholder", 15: "RTF", 16: "ScriptAnchor",
    17: "Table", 18: "TextBox", 19: "Table2", 24: "Canvas",
    25: "DiagramNode", 26: "InkAnnotation", 27: "InkComment",
    28: "SmartArt", 29: "Media", 30: "TextEffect",
}

PH_TYPES = {
    0: "Mixed", 1: "Title", 2: "Body", 3: "CenterTitle", 4: "Subtitle",
    5: "VerticalTitle", 6: "VerticalBody", 7: "Object", 8: "Graph",
    9: "Table", 10: "ClipArt", 11: "OrgChart", 12: "Media",
    13: "SlideNumber", 14: "DateAndTime", 15: "Footer", 16: "Header",
}

with ppt_app_context() as ppt:
    prs = None
    try:
        prs = ppt.Presentations.Open(
            FileName=str(f.resolve()),
            ReadOnly=True,
            WithWindow=False,
        )

        try:
            slide_count = prs.Slides.Count
        except Exception as e:
            print(f"ERROR: Slides.Count failed: {e}")
            sys.exit(1)

        print(f"Slides.Count = {slide_count}\n")

        for s_idx in range(1, slide_count + 1):
            slide = prs.Slides(s_idx)
            print(f"{'='*60}")
            print(f"Slide {s_idx}")
            print(f"{'='*60}")

            try:
                shape_count = slide.Shapes.Count
            except Exception as e:
                print(f"  ERROR: Shapes.Count failed: {e}")
                continue

            print(f"  Shapes.Count = {shape_count}")

            for sh_idx in range(1, shape_count + 1):
                print(f"\n  --- Shape {sh_idx} ---")
                try:
                    shape = slide.Shapes(sh_idx)
                except Exception as e:
                    print(f"    ERROR accessing Shapes({sh_idx}): {e}")
                    continue

                # Type
                try:
                    stype = shape.Type
                    print(f"    Type         : {stype} ({PPT_SHAPE_TYPES.get(stype, 'unknown')})")
                except Exception as e:
                    print(f"    Type         : ERROR {e}")

                # Name
                try:
                    print(f"    Name         : {shape.Name}")
                except Exception as e:
                    print(f"    Name         : ERROR {e}")

                # Position
                try:
                    print(f"    Top/Left     : {shape.Top:.0f} / {shape.Left:.0f}")
                except Exception as e:
                    print(f"    Top/Left     : ERROR {e}")

                # HasTextFrame
                try:
                    htf = shape.HasTextFrame
                    print(f"    HasTextFrame : {htf}")
                    if htf:
                        try:
                            text = shape.TextFrame.TextRange.Text
                            preview = text[:120].replace("\r", "↵").replace("\n", "↵")
                            print(f"    TextRange    : {repr(preview)}")
                        except Exception as e:
                            print(f"    TextRange    : ERROR {e}")
                        # Paragraphs
                        try:
                            para_count = shape.TextFrame.TextRange.Paragraphs().Count
                            print(f"    Paragraphs() : {para_count}")
                        except Exception as e:
                            try:
                                # alternate syntax without ()
                                para_count = shape.TextFrame.TextRange.Paragraphs.Count
                                print(f"    Paragraphs   : {para_count} (no paren)")
                            except Exception as e2:
                                print(f"    Paragraphs   : ERROR {e} / {e2}")
                except Exception as e:
                    print(f"    HasTextFrame : ERROR {e}")

                # HasTable
                try:
                    htbl = shape.HasTable
                    print(f"    HasTable     : {htbl}")
                    if htbl:
                        try:
                            tbl = shape.Table
                            print(f"    Table Rows   : {tbl.Rows.Count}  Cols: {tbl.Columns.Count}")
                        except Exception as e:
                            print(f"    Table        : ERROR {e}")
                except Exception as e:
                    print(f"    HasTable     : ERROR {e}")

                # PlaceholderFormat
                try:
                    ph = shape.PlaceholderFormat
                    ph_type = ph.Type
                    print(f"    Placeholder  : Type={ph_type} ({PH_TYPES.get(ph_type, 'unknown')})")
                except Exception as e:
                    print(f"    Placeholder  : N/A ({e})")

            # Notes
            print(f"\n  --- Notes ---")
            try:
                notes_tf = slide.NotesPage.Shapes.Placeholders(2).TextFrame
                notes = notes_tf.TextRange.Text.strip()
                print(f"  Notes text   : {repr(notes[:200]) if notes else '(empty)'}")
            except Exception as e:
                print(f"  Notes        : ERROR {e}")

            print()

    finally:
        if prs is not None:
            try:
                prs.Close()
            except Exception:
                pass
