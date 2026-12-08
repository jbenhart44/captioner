#!/usr/bin/env python3
"""One placement gate: apply_captions.py, verify.py and fix_captions.py --verify agree (v0.6.0).

Runs the real scripts on the bundled deck (examples/sample.pptx, captions from
examples/sample_captions.json). Before v0.6.0 each script had its own copy of the defect
rules, with different thresholds, and they disagreed (review Fix 6):

  1. after `fix_captions.py --text`, verify.py reported the picture as missing its caption (exit 5)
  2. after `fix_captions.py --move bottom`, verify.py flagged the caption as inside its picture
     (exit 4), because the shape kept its ordinary name
  3. "no matching caption" exited 4, while the docs said 2
  4. apply checked overflow at 10 pt whatever --font-size said, so it could write a caption
     verify.py then failed
  5. (v0.6.2) `fix_captions.py --text` changed the caption but not the alt-text written from it

Run:  python3 tests/test_gate.py     (exit 0 = all pass, 1 = a failure)
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
SAMPLE = REPO / "examples" / "sample.pptx"
FIXTURE = REPO / "examples" / "sample_captions.json"
FAILS = []


def check(name, cond, detail=""):
    print(f"  {'PASS' if cond else 'FAIL'}  {name}")
    if not cond:
        FAILS.append(name)
        if detail:
            print("        " + detail.strip().replace("\n", "\n        ")[-1200:])


def run(script, *args):
    return subprocess.run([sys.executable, str(SCRIPTS / script), *map(str, args)],
                          capture_output=True, text=True)


def fresh_work(tmp: Path, name: str, *apply_flags):
    work = tmp / name
    run("extract_images.py", SAMPLE, work, "--no-context-prompt")
    shutil.copy(FIXTURE, work / "captions.json")
    r = run("apply_captions.py", work, *apply_flags)
    return work, work / "captioned_decks" / "sample_captioned.pptx", r


def slide_alts(deck: Path, slide_no: int):
    """The alt-text (descr) of every picture on a slide, read from the saved file."""
    out = []
    for sh in Presentation(str(deck)).slides[slide_no - 1].shapes:
        if sh.shape_type == 13:   # MSO_SHAPE_TYPE.PICTURE
            out.append(sh._element.nvPicPr.cNvPr.get("descr", ""))
    return out


def shape_names(deck: Path, slide_no: int):
    return [sh.name for sh in Presentation(str(deck)).slides[slide_no - 1].shapes]


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="capgate_"))
    try:
        work, deck, r = fresh_work(tmp, "a")
        v0 = run("verify.py", work)
        check("a fresh captioned deck passes verify.py (positive control)",
              r.returncode == 0 and v0.returncode == 0, r.stdout + v0.stdout)

        # 1. retext: still captioned, just edited
        f1 = run("fix_captions.py", deck, "--slide", 2, "--text", "Illustration: a red block.", "--verify")
        v1 = run("verify.py", work)
        check("after fix --text, fix --verify is clean", f1.returncode == 0, f1.stdout)
        check("after fix --text, verify.py is clean too (was exit 5)", v1.returncode == 0, v1.stdout)
        check("verify.py counts the corrected caption as edited, not missing",
              "text edited after captioning=1" in v1.stdout and "text-miss=0" in v1.stdout, v1.stdout)

        # 2. move into the picture's bottom band: renamed, so the gate treats it as a band
        f2 = run("fix_captions.py", deck, "--slide", 3, "--move", "bottom", "--verify")
        names = shape_names(deck, 3)
        v2 = run("verify.py", work)
        check("fix --move bottom renames the caption to a band caption",
              any(n.startswith("captioner_capband_") for n in names)
              and not any(n.startswith("captioner_caption_") for n in names), str(names))
        check("after fix --move bottom, fix --verify is clean", f2.returncode == 0, f2.stdout)
        # the caption must really be in the band (inside the picture, 1.37M-4.11M EMU), or a
        # refused move would leave the deck untouched and this check would pass vacuously
        cap_tops = [sh.top for sh in Presentation(str(deck)).slides[2].shapes
                    if (sh.name or "").startswith(("captioner_capband_", "captioner_caption_"))]
        in_band = bool(cap_tops) and all(1_371_600 < t < 4_114_800 for t in cap_tops)
        check("move bottom then verify.py is clean (was exit 4)",
              in_band and v2.returncode == 0, f"tops={cap_tops}\n{v2.stdout}")

        # moving it back out makes it an ordinary caption again
        run("fix_captions.py", deck, "--slide", 3, "--move", "below")
        check("moving a band caption out renames it back",
              any(n.startswith("captioner_caption_") for n in shape_names(deck, 3)))

        # 3. both checks fail on the same planted defect: a caption forced into the middle of its
        #    picture (caption top 4.16M EMU -> 2.66M; the picture spans 1.37M-4.11M)
        f3 = run("fix_captions.py", deck, "--slide", 2, "--nudge-y", -1_500_000, "--force", "--verify")
        v3 = run("verify.py", work)
        check("a forced overlap: fix --verify fails (exit 4)", f3.returncode == 4, f3.stdout)
        check("a forced overlap: verify.py fails the same way (exit 4)", v3.returncode == 4, v3.stdout)

        # 4. no matching caption is a usage error, exit 2 as documented
        f4 = run("fix_captions.py", deck, "--slide", 2, "--hash", "ffffffffffff", "--shrink-box")
        check("no matching caption exits 2", f4.returncode == 2, f4.stdout)

        # 5. apply runs verify's gate at the font size it writes
        work5, deck5, r5 = fresh_work(tmp, "big", "--font-size", 48)
        v5 = run("verify.py", work5)
        audit = (work5 / "audit" / "sample_audit.csv").read_text(encoding="utf-8")
        check("at 48 pt apply refuses captions that would overflow (flagged, not written)",
              "flagged-self-check-overflow" in audit, audit)
        check("a caption apply writes passes verify.py (48 pt run is clean)", v5.returncode == 0, v5.stdout)

        # 6. v0.6.2: fix --text corrects the alt-text too, when it was written from the caption
        work6, deck6, _ = fresh_work(tmp, "alt", "--write-descr", "--replace-autogen-descr")
        before6 = slide_alts(deck6, 2)
        f6 = run("fix_captions.py", deck6, "--slide", 2, "--text", "Illustration: a red block.")
        check("fix --text also corrects alt-text that was written from the caption",
              before6 == ["solid red rectangle on white."] and slide_alts(deck6, 2) == ["a red block."],
              f"{before6} -> {slide_alts(deck6, 2)}\n{f6.stdout}")
        v6 = run("verify.py", work6, "--descr")
        check("after that correction the deck still passes verify.py --descr", v6.returncode == 0, v6.stdout)

        # ...and keeps alt-text that was not written from the caption
        work7, deck7, _ = fresh_work(tmp, "own", "--write-descr")   # the file name is kept here
        f7 = run("fix_captions.py", deck7, "--slide", 2, "--text", "Illustration: a red block.")
        check("fix --text keeps alt-text that was not written from the caption",
              slide_alts(deck7, 2) == ["red.png"] and "alt-text kept" in f7.stdout,
              f"{slide_alts(deck7, 2)}\n{f7.stdout}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"test_gate: {len(FAILS)} failed" if FAILS else "test_gate: all passed")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
