"""Verify captioned decks: the placement gate, caption presence, and (with --descr) alt-text.

Placement: every caption shape is run through the ONE gate in _geometry.py
(caption_gate_defects), the same gate apply_captions.py runs before it writes a caption
and fix_captions.py --verify runs after a correction. Patterns:

  T  caption overlaps text (title, body, any text box) by more than 5% of its area
  B  caption bottom within FOOTER_CLEARANCE_EMU of the footer band
  C  caption more than half inside a picture (band and SmartArt-icon captions exempt)
  E  caption overlaps another caption by more than 5% of either box
  O  the caption's longest word is wider than its box (measured at its real font size)
  P  a band caption buries a small or structural picture
  S  caption off the slide

Presence: a picture with a caption in captions.json counts as captioned when a caption
shape carrying its image hash is on its slide. The text may differ from captions.json (a
fix_captions.py --text correction or a hand edit); those are counted as "text edited",
not as missing. Pictures the apply step deliberately left without a visible caption
(no clean slot, repeated background, an alt-text-only run) are known skips, not misses.

Alt-text (--descr, and automatically for a deck captioned with --descr-only): every
picture must be decorative-marked or carry descr. Sub-states are reported separately:
authored by captioner, kept from before, or kept but auto-generated-looking (a file
name such as image.png, or Office's "Description automatically generated"). An
auto-generated-looking descr does NOT count as covered.

Exit codes: 0 clean; 5 a picture is missing its caption; 4 a placement defect;
6 (alt-text checked) a picture with no usable alt-text and no decorative mark;
2 usage/IO error. Precedence: 5, then 4, then 6. The TOTAL line prints every count.

Usage:
  python3 verify.py <work_dir> [--descr]

Reads:
  <work_dir>/captions.json
  <work_dir>/captioned_decks/<deck>_captioned.pptx
  <work_dir>/audit/<deck>_audit.csv        (known skips; descr-only runs)
  <work_dir>/audit/<deck>_descr_audit.csv  (which alt-text captioner wrote)
"""
import csv
import glob
import json
import os
import sys
from collections import Counter

from pptx import Presentation
from _oxml_pics import iter_slide_pics, guess_ext, NS
from _descr_writer import is_decorative_marked, is_autogen_descr, load_descr_oracle
from _geometry import (
    GATE_PATTERNS, picture_hash, repeated_background_hashes, slide_gate_defects,
    slide_caption_shapes, SA_ICON_PREFIX,
)

KNOWN_SKIP_MARKS = ('flagged-', 'overlay-fullbleed', 'skipped-decorative-background')


def load_audit(audit_dir, deck_stem):
    """(known_skip_hashes, descr_only_hashes) from the apply audit CSV, if any."""
    skips, descr_only = set(), set()
    p = os.path.join(audit_dir, f"{deck_stem}_audit.csv")
    if not os.path.exists(p):
        return skips, descr_only
    try:
        with open(p, encoding="utf-8", newline="") as f:
            for row in csv.DictReader(f):
                act, h = row.get("action", ""), row.get("image_hash", "")
                if not h:
                    continue
                if act == "skipped-descr-only":
                    descr_only.add(h)
                elif any(m in act for m in KNOWN_SKIP_MARKS):
                    skips.add(h)
    except Exception:
        pass
    return skips, descr_only


def verify_deck(path, deck, captions, audit_dir, check_descr):
    known_skip, descr_only = load_audit(audit_dir, deck)
    deck_descr = check_descr or bool(descr_only)
    oracle = load_descr_oracle(audit_dir, deck) if deck_descr else {}
    prs = Presentation(path)
    bg = repeated_background_hashes(prs)
    r = Counter()
    for slide in prs.slides:
        # placement gate
        for cap, defects in slide_gate_defects(slide, prs.slide_width, prs.slide_height, bg):
            r['caps'] += 1
            for d in defects:
                r[d] += 1
        # presence, by image hash in the caption shape's name
        on_slide = Counter()
        texts = {}
        for c in slide_caption_shapes(slide):
            if not c['name'].startswith(SA_ICON_PREFIX):
                on_slide[c['hash']] += 1
                texts.setdefault(c['hash'], []).append(c['text'].strip())
        for pic in iter_slide_pics(slide):
            if pic["rid"] is None:
                continue
            r['pics'] += 1
            h = picture_hash(slide, pic["rid"])
            if h is None:
                r['unhashable'] += 1
                continue
            if deck_descr:
                cnvpr = pic["el"].find(".//p:cNvPr", NS)
                dv = (pic.get("old_descr") or "").strip()
                if is_decorative_marked(cnvpr):
                    r['d_dec'] += 1
                elif not dv:
                    r['d_miss'] += 1
                elif oracle.get(h, "").strip() == dv:
                    r['d_auth'] += 1
                elif is_autogen_descr(dv):
                    r['d_auto'] += 1
                else:
                    r['d_pres'] += 1
            try:
                ext = guess_ext(slide.part.related_part(pic["rid"]))
            except Exception:
                ext = ""
            expected = captions.get(f"{deck}/{h}.{ext}")
            if not expected or expected.strip().lower() in ("[decorative]", "decorative"):
                continue   # intentionally uncaptioned
            if h in known_skip or h in descr_only:
                r['skips'] += 1
                continue
            if on_slide[h] > 0:
                on_slide[h] -= 1
                r['match'] += 1
                if expected.strip() not in texts.get(h, []):
                    r['edited'] += 1
            else:
                r['text_miss'] += 1
    return r, deck_descr


def main():
    argv = sys.argv[1:]
    check_descr = '--descr' in argv
    pos = [a for a in argv if a != '--descr']
    if len(pos) != 1 or pos[0].startswith('-'):
        print(__doc__); sys.exit(2)
    work = os.path.abspath(pos[0])
    captions_path = os.path.join(work, "captions.json")
    if not os.path.exists(captions_path):
        print(f"ERROR: {captions_path} not found"); sys.exit(2)
    with open(captions_path, encoding="utf-8") as f:
        captions = json.load(f)
    captioned_dir = os.path.join(work, "captioned_decks")
    audit_dir = os.path.join(work, "audit")
    decks = sorted(glob.glob(os.path.join(captioned_dir, "*_captioned.pptx")))
    if not decks:
        print(f"ERROR: no *_captioned.pptx in {captioned_dir}"); sys.exit(2)

    print(f"{'Deck':<34}{'Pics':>5}{'Cap':>4}{'Skp':>4}"
          + "".join(f"{p:>3}" for p in GATE_PATTERNS) + f"{'Miss':>5}{'OK':>4}")
    print("=" * 82)
    grand = Counter()
    any_descr = False
    for path in decks:
        deck = os.path.basename(path)[:-len("_captioned.pptx")]
        r, deck_descr = verify_deck(path, deck, captions, audit_dir, check_descr)
        any_descr |= deck_descr
        ok = "✓" if (not any(r[p] for p in GATE_PATTERNS) and r['text_miss'] == 0) else "✗"
        print(f"{deck[:33]:<34}{r['pics']:>5}{r['caps']:>4}{r['skips']:>4}"
              + "".join(f"{r[p]:>3}" for p in GATE_PATTERNS) + f"{r['text_miss']:>5}{ok:>4}")
        if deck_descr:
            d_ok = "✓" if (r['d_miss'] + r['d_auto']) == 0 else "✗"
            note = "" if check_descr else "  (alt-text-only run: alt-text checked automatically)"
            print(f"{'':<34}alt-text: authored={r['d_auth']} kept={r['d_pres']} "
                  f"decorative={r['d_dec']} AUTO-GENERATED={r['d_auto']} MISSING={r['d_miss']} "
                  f"{d_ok}{note}")
        grand.update(r)
        grand['decks'] += 1

    print("=" * 82)
    print(f"TOTAL: {grand['decks']} decks | "
          + " ".join(f"{p}={grand[p]}" for p in GATE_PATTERNS)
          + f" | text-miss={grand['text_miss']} | text edited after captioning={grand['edited']}"
          f" | known-skips={grand['skips']} | unhashable={grand['unhashable']}")
    if any_descr:
        print(f"ALT-TEXT: authored={grand['d_auth']} | kept from before={grand['d_pres']} | "
              f"decorative-marked={grand['d_dec']} | AUTO-GENERATED (not counted as covered)="
              f"{grand['d_auto']} | MISSING={grand['d_miss']}")
        if grand['d_auto']:
            print("  Alt-text that is a file name or Office's auto text is read aloud as is. "
                  "Re-run apply_captions.py with --replace-autogen-descr.")
    if grand['text_miss'] > 0:
        sys.exit(5)
    if any(grand[p] for p in GATE_PATTERNS):
        sys.exit(4)
    if any_descr and (grand['d_miss'] + grand['d_auto']) > 0:
        sys.exit(6)
    sys.exit(0)


if __name__ == "__main__":
    main()
