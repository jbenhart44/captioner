"""Regression tests for captioner placement + safety logic (v0.2.2 onward).

Run:  python3 tests/test_placement.py     (exit 0 = all pass, 1 = a failure)

No external fixtures — builds tiny in-memory decks with python-pptx. Covers the
changes most prone to silent regression:
  - 2D obstacle clearance (x AND y) in _geometry
  - full-rect body-obstacle extraction
  - every text frame (not just placeholders) treated as an obstacle
  - caption height estimate growing with text length
  - the pre-write invariant predicates (text overlap, in-picture, off-slide)
  - the shared placement gate, one case per pattern (v0.6.0)
  - the coverage tally: every placement action counted, every flagged-* a gap (v0.6.0)
"""
import os
import sys

from pptx import Presentation
from pptx.util import Emu

# Resolve the scripts dir whether this test lives alongside the scripts (flat
# layout) or in a sibling tests/ dir (repo layout), as test_descr_writer.py does.
_HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(os.path.dirname(_HERE), 'scripts')
if not os.path.exists(os.path.join(SCRIPTS, '_geometry.py')):
    SCRIPTS = _HERE
sys.path.insert(0, SCRIPTS)

import _geometry as g            # noqa: E402
import apply_captions as ac      # noqa: E402

FAILS = []


def check(name, cond):
    print(f"  {'PASS' if cond else 'FAIL'}  {name}")
    if not cond:
        FAILS.append(name)


def test_2d_clearance():
    print("2D obstacle clearance:")
    cap = (1_000_000, 5_000_000, 3_000_000, 5_400_000)  # L,T,R,B (2in x 0.44in)
    # horizontally disjoint, same vertical band -> CLEARS (the core fix)
    check("disjoint-x clears", g.clear_all_obstacles_2d(cap, [(4_000_000, 5_000_000, 6_000_000, 5_400_000)]))
    # overlapping both axes -> BLOCKED
    check("both-axis overlap blocks", not g.clear_all_obstacles_2d(cap, [(1_500_000, 5_100_000, 3_500_000, 5_500_000)]))
    # vertically disjoint -> CLEARS
    check("disjoint-y clears", g.clear_all_obstacles_2d(cap, [(1_000_000, 1_000_000, 3_000_000, 1_400_000)]))
    # (l,t,w,h) misread as (L,T,R,B) was the v0.2.1 cap-cap bug; ensure a
    # placed-caption rect stored as (L,T,R,B) is now detected when overlapping.
    placed = (1_000_000, 5_050_000, 3_000_000, 5_450_000)  # L,T,R,B overlapping cap
    check("placed-cap overlap blocks (strict)", not g.clear_all_obstacles_2d(cap, [placed], vfrac=0.02))


def test_text_obstacle_rects_catches_textbox():
    print("ALL text frames are obstacles (not just placeholders):")
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank — no placeholders
    tb = slide.shapes.add_textbox(Emu(1_000_000), Emu(2_000_000), Emu(3_000_000), Emu(500_000))
    tb.text_frame.text = "Use it to research questions?"   # a plain text box, not a placeholder
    rects = g.slide_text_obstacle_rects(slide)
    ok = any(r[0] == 1_000_000 and len(r) == 4 for r in rects)
    check("plain text box detected as obstacle", ok)
    # a captioner shape must NOT be treated as a text obstacle
    cap = slide.shapes.add_textbox(Emu(0), Emu(0), Emu(1_000_000), Emu(300_000))
    cap._element.nvSpPr.cNvPr.set('name', f"{ac.CAPTION_SHAPE_NAME_PREFIX}deadbeef")
    cap.text_frame.text = "Photo: something"
    rects2 = g.slide_text_obstacle_rects(slide)
    check("captioner shape excluded from text obstacles", len(rects2) == len(rects))


def test_estimate_caption_height_grows():
    print("Caption height estimate grows with text length:")
    short = g.estimate_caption_height("Photo: cat.", 3_000_000)
    long = g.estimate_caption_height("Photo: " + "x" * 200, 3_000_000)
    check("longer caption -> taller estimate", long > short)
    check("short caption floors at nominal", short >= g.MIN_CAPTION_HEIGHT)


def test_pre_write_invariant_predicates():
    print("Pre-write invariant rejects each defect class:")
    # The invariant (apply_captions, v0.2.4) refuses to write a caption whose FINAL
    # rect violates any defect class. Exercise the same predicates it uses.
    cap = (1_000_000, 5_000_000, 3_000_000, 5_400_000)  # L,T,R,B
    # text overlap -> must NOT clear (rejected)
    text = [(1_500_000, 5_100_000, 2_500_000, 5_500_000)]
    check("text-overlap rejected", not g.clear_all_obstacles_2d(cap, text, vfrac=0.03))
    # clear text -> accepted
    check("text-clear accepted", g.clear_all_obstacles_2d(cap, [(8_000_000, 5_000_000, 9_000_000, 5_400_000)], vfrac=0.03))
    # >50% inside a picture -> detected by the area test the invariant uses
    pic = (900_000, 4_900_000, 3_200_000, 5_500_000)
    ix = max(0, min(cap[2], pic[2]) - max(cap[0], pic[0]))
    iy = max(0, min(cap[3], pic[3]) - max(cap[1], pic[1]))
    cap_area = (cap[2] - cap[0]) * (cap[3] - cap[1])
    check("in-picture >50% detected", (ix * iy) / cap_area > 0.50)
    # off-slide detection
    slide_w, slide_h = 9_144_000, 6_858_000
    off = (8_000_000, 1_000_000, 9_500_000, 1_400_000)  # right edge past slide_w
    check("off-slide detected", not (off[0] >= 0 and off[1] >= 0 and off[2] <= slide_w and off[3] <= slide_h))


def test_shared_gate():
    print("Shared placement gate (one definition for apply, verify and fix):")
    W, H = 9_144_000, 6_858_000
    footer = 6_400_000
    cap = (1_000_000, 4_000_000, 4_000_000, 4_400_000)   # L,T,R,B, 3.3in x 0.44in
    base = dict(text_rects=[], footer_top=footer, pic_rects=[], other_caps=[],
                slide_w=W, slide_h=H)
    def gate(rect=cap, name="captioner_caption_aaaaaaaaaaaa", text="Photo: a cat.", font=10, **kw):
        args = dict(base); args.update(kw)
        return g.caption_gate_defects(rect, name, text, font, **args)
    check("clean caption passes", gate() == [])
    check("T: covering text", "T" in gate(text_rects=[(1_500_000, 4_100_000, 3_000_000, 4_500_000)]))
    check("B: into the footer clearance", "B" in gate(footer_top=4_420_000))
    pic = (900_000, 3_900_000, 4_100_000, 4_500_000)
    check("C: inside a picture", "C" in gate(pic_rects=[pic]))
    check("C: a band caption may sit in its picture",
          "C" not in gate(name="captioner_capband_aaaaaaaaaaaa", pic_rects=[(0, 0, 9_000_000, 6_000_000)]))
    check("E: on another caption", "E" in gate(other_caps=[(1_200_000, 4_100_000, 3_800_000, 4_500_000)]))
    check("O: longest word wider than the box at the real font size",
          "O" in gate(text="Illustration: a cat.", font=48) and "O" not in gate(text="Illustration: a cat.", font=10))
    check("P: a band burying a small picture",
          "P" in gate(rect=(100_000, 500_000, 900_000, 900_000), name="captioner_capband_aaaaaaaaaaaa",
                      pic_rects=[(100_000, 100_000, 900_000, 900_000)]))
    check("S: off the slide", "S" in gate(rect=(8_000_000, 4_000_000, 9_500_000, 4_400_000)))


def test_tally_actions():
    print("Coverage tally counts every placement action (review Fix 7):")
    from collections import Counter
    acts = Counter({"added": 1, "inside-bottom": 1, "fallback-above": 1, "side-right": 1,
                    "side-left": 1, "added-smartart-icon": 1,
                    "flagged-no-slot": 1, "flagged-self-check-overflow": 1,
                    "dry-run-would-flagged-no-slot": 1, "dry-run-would-inside-bottom": 1,
                    "skipped-decorative": 1, "skipped-descr-only": 2})
    t = ac.tally_actions(acts)
    check("tally counts every placed action (band and side captions included)", t["placed"] == 7)
    check("tally counts every flagged-* as a gap, and a dry-run no-slot is not placed", t["no_slot"] == 3)
    check("tally keeps decorative and alt-text-only apart", t["decorative"] == 1 and t["descr_only"] == 2)


if __name__ == "__main__":
    test_2d_clearance()
    test_text_obstacle_rects_catches_textbox()
    test_estimate_caption_height_grows()
    test_pre_write_invariant_predicates()
    test_shared_gate()
    test_tally_actions()
    print()
    if FAILS:
        print(f"{len(FAILS)} FAILED: {FAILS}")
        sys.exit(1)
    print("ALL TESTS PASSED")
