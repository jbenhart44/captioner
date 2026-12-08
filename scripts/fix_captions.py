#!/usr/bin/env python3
"""fix_captions.py — per-slide, in-place corrections to an already-captioned deck.

The /captioner pipeline (extract -> caption -> apply -> verify) produces a deck where
every caption is a named text box: shape name `captioner_caption_<hash>` (normal) or
`captioner_capband_<hash>` (in-picture bottom band). This script lets a human who is
REVIEWING that finished deck make surgical fixes by SLIDE NUMBER — "slide 5's caption
box is too big", "slide 12's caption overlaps the photo, move it below", "slide 3's
caption is wrong" — WITHOUT re-running the whole pipeline or re-reading any images.

It edits ONLY the caption shapes on the named slides. Every other slide, every other
shape, and the pictures themselves are left byte-for-byte untouched. The original deck
is backed up to `<deck>.pptx.bak.pptx` before the first write (unless --no-backup).

Each moved or resized caption is re-checked with the SAME gate verify.py runs
(_geometry.caption_gate_defects: text, footer, inside a picture, caption overlap,
overflow, a band burying a small picture, off-slide). A correction that would CREATE a
defect is refused and reported, unless --force. --move bottom turns the caption into an
in-picture band caption (shape renamed captioner_capband_<hash>), so the gate treats it
as one; moving a band caption out of the picture turns it back into an ordinary caption.

------------------------------------------------------------------------------
USAGE — one or more correction groups, each opened by --slide N
------------------------------------------------------------------------------
  python3 fix_captions.py <deck.pptx> \
      --slide 5  --shrink-box \
      --slide 12 --move below \
      --slide 3  --font-size 8 --font-color 222222 \
      --slide 7  --text "Photo: solar farm at dusk"

  # affect a specific caption when a slide has more than one picture/caption:
  --slide 9 --which 2 --move right        # the 2nd caption on slide 9 (top-to-bottom)
  --slide 9 --hash a1b2c3d4e5f6 --shrink-box   # the caption for that image hash

Flags reset at each new --slide, so corrections are independent per group.

Resize        --height EMU | --height-in INCHES | --shrink-box (fit text)
              | --width EMU | --width-in INCHES
Reposition    --move {below|above|left|right|bottom}   (re-placed cleanly next to its picture)
              --nudge-x EMU --nudge-y EMU              (relative shift; +y = down)
Restyle       --font-size PT | --font-color HEX | --italic {true|false}
              --font-name NAME | --bg-color HEX (""=transparent) | --border-color HEX
Retext        --text "new caption wording"   (also corrects the picture's alt-text when that
              alt-text was written from the old caption; a person's own alt-text is kept)

  --which N        target the Nth caption on the slide (1-based, top-to-bottom). Default: all.
  --hash HEX       target only the caption whose shape-name ends with this image hash.
  --force          apply even if the result would overlap an obstacle (still reports it).
  --dry-run        report what WOULD change; write nothing.
  --no-backup      skip the .bak.pptx copy.
  --verify         after saving, run the placement gate on the deck (the same gate as
                   verify.py; it does not check that every picture has a caption, which
                   needs the work folder: run verify.py on it for that).

Exit codes: 0 clean · 4 a fix was refused (it would create a placement defect and
--force was not given) or --verify found a defect · 2 usage / IO / no matching caption.

A later apply_captions.py run in the same work folder will not silently overwrite a deck
corrected here: it keeps a copy and refuses (exit 7) unless --overwrite-output.
"""
import sys, os, argparse, shutil

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE

import _geometry as G
from _oxml_pics import iter_slide_pics, resolve_blob
from _descr_writer import (iter_live_pic_cnvprs, derive_alt_text, get_descr, set_descr,
                           is_decorative_marked)

CAPTION_PREFIX = 'captioner_caption_'
BAND_PREFIX    = 'captioner_capband_'
ALL_PREFIXES   = (CAPTION_PREFIX, BAND_PREFIX)
EMU_PER_INCH   = 914400


# ---------------------------------------------------------------------------
# Locating caption shapes on a slide
# ---------------------------------------------------------------------------
def caption_shapes(slide):
    """Captioner caption shapes on this slide, sorted top-to-bottom then left-to-right.

    Returns list of dicts: {shape, name, hash, is_band, left, top, width, height}."""
    out = []
    for sh in slide.shapes:
        try:
            name = sh.name or ''
        except Exception:
            continue
        if not name.startswith(ALL_PREFIXES):
            continue
        is_band = name.startswith(BAND_PREFIX)
        h = name[len(BAND_PREFIX if is_band else CAPTION_PREFIX):]
        out.append({
            'shape': sh, 'name': name, 'hash': h, 'is_band': is_band,
            'left': int(sh.left or 0), 'top': int(sh.top or 0),
            'width': int(sh.width or 0), 'height': int(sh.height or 0),
        })
    out.sort(key=lambda c: (c['top'], c['left']))
    return out


def own_picture_rect(slide, cap_hash):
    """(L,T,R,B) of the picture this caption belongs to (matched by image hash),
    or None if it cannot be matched (e.g. hash collision / linked image)."""
    import hashlib
    for pic in iter_slide_pics(slide):
        rid = pic.get('rid')
        ox, oy, cx, cy = (pic.get('off_x'), pic.get('off_y'),
                          pic.get('ext_cx'), pic.get('ext_cy'))
        if None in (ox, oy, cx, cy) or rid is None:
            continue
        try:
            digest = hashlib.sha256(resolve_blob(slide, rid)).hexdigest()[:12]
        except Exception:
            continue
        if digest == cap_hash:
            return (int(ox), int(oy), int(ox) + int(cx), int(oy) + int(cy))
    return None


# ---------------------------------------------------------------------------
# The gate — the same function verify.py and apply_captions.py use
# ---------------------------------------------------------------------------
def defects_for(rect, slide, slide_w, slide_h, exclude_shape, name, text, font_pt, bg_hashes):
    """Gate pattern names if a caption named `name` sat at `rect` (L,T,R,B) on this slide.
    Empty list == clean. `exclude_shape` is the caption being changed, so it does not
    count as an obstacle to itself."""
    excl_el = getattr(exclude_shape, '_element', None)
    others = [c['rect'] for c in G.slide_caption_shapes(slide)
              if c['shape']._element is not excl_el]
    pics = [r for _h, r in G.slide_picture_rects(slide, bg_hashes)]
    letters = G.caption_gate_defects(
        rect, name, text, font_pt, G.slide_text_obstacle_rects(slide),
        G.slide_footer_top(slide, slide_h, exclude_caption_shapes=True),
        pics, others, slide_w, slide_h)
    return [G.PATTERN_NAMES[x] for x in letters]


def _font_pt(shape):
    try:
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size is not None:
                    return run.font.size.pt
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# The corrections
# ---------------------------------------------------------------------------
def estimate_shrunk_height(shape, width):
    """Height a SHAPE_TO_FIT box would take for its current text at `width`."""
    try:
        txt = shape.text_frame.text
    except Exception:
        txt = ''
    return G.estimate_caption_height(txt, width)


def candidate_rect_for_move(cap, pic_rect, direction, gap=50000):
    """Compute a new (L,T,R,B) for moving caption `cap` to `direction` of its picture.
    Preserves current width/height. Returns None if pic_rect unknown."""
    if pic_rect is None:
        return None
    pl, pt, pr, pb = pic_rect
    w, h = cap['width'], cap['height']
    if direction == 'below':
        return (pl, pb + gap, pl + w, pb + gap + h)
    if direction == 'above':
        return (pl, pt - gap - h, pl + w, pt - gap)
    if direction == 'right':
        cy = pt + (pb - pt - h) // 2
        return (pr + gap, cy, pr + gap + w, cy + h)
    if direction == 'left':
        cy = pt + (pb - pt - h) // 2
        return (pl - gap - w, cy, pl - gap, cy + h)
    if direction == 'bottom':  # inside picture bottom band
        return (pl, pb - h, pl + w, pb)
    return None


def apply_correction(slide, cap, g, slide_w, slide_h, force, dry, bg_hashes=()):
    """Apply one correction group `g` (argparse Namespace) to one caption `cap`.
    Returns (changed: bool, messages: list[str], defect_after: list[str])."""
    sh = cap['shape']
    msgs = []
    # work on a trial rect; commit to the shape only if accepted
    L, T = cap['left'], cap['top']
    W, H = cap['width'], cap['height']

    # --- resize ---
    if g.width is not None:
        W = int(g.width)
    if g.width_in is not None:
        W = int(round(g.width_in * EMU_PER_INCH))
    if g.height is not None:
        H = int(g.height)
    if g.height_in is not None:
        H = int(round(g.height_in * EMU_PER_INCH))
    if g.shrink_box:
        H = estimate_shrunk_height(sh, W)
        msgs.append(f"shrink-box -> height {H} EMU (~{H/EMU_PER_INCH:.2f}in)")

    # --- reposition (absolute, by direction relative to own picture) ---
    if g.move:
        pic_rect = own_picture_rect(slide, cap['hash'])
        if pic_rect is None:
            msgs.append(f"WARN: cannot match own picture for hash {cap['hash']}; "
                        f"--move ignored (use --nudge-x/--nudge-y for a relative shift)")
        else:
            # use the (possibly resized) W/H for the moved box
            tmp = dict(cap); tmp['width'] = W; tmp['height'] = H
            rect = candidate_rect_for_move(tmp, pic_rect, g.move)
            if rect:
                L, T = rect[0], rect[1]
                W, H = rect[2] - rect[0], rect[3] - rect[1]
                msgs.append(f"move {g.move} -> ({L},{T})")

    # --- nudge (relative) ---
    if g.nudge_x:
        L += int(g.nudge_x); msgs.append(f"nudge-x {g.nudge_x}")
    if g.nudge_y:
        T += int(g.nudge_y); msgs.append(f"nudge-y {g.nudge_y}")

    new_rect = (L, T, L + W, T + H)

    # --move bottom makes this an in-picture band caption; moving out makes it ordinary again.
    new_name = cap['name']
    if g.move == 'bottom':
        new_name = BAND_PREFIX + cap['hash']
    elif g.move in ('below', 'above', 'left', 'right') and cap['is_band']:
        new_name = CAPTION_PREFIX + cap['hash']

    # Re-run the gate whenever something it reads changes: position, size, kind, text, font.
    try:
        cur_text = sh.text_frame.text
    except Exception:
        cur_text = ''
    new_text = g.text if g.text is not None else cur_text
    new_font = g.font_size if g.font_size is not None else _font_pt(sh)
    geometry_changed = (L, T, W, H) != (cap['left'], cap['top'], cap['width'], cap['height'])
    gate_inputs_changed = (geometry_changed or new_name != cap['name']
                           or g.text is not None or g.font_size is not None)
    defect_after = (defects_for(new_rect, slide, slide_w, slide_h, sh, new_name,
                                new_text, new_font, bg_hashes)
                    if gate_inputs_changed else [])

    if defect_after and not force:
        msgs.append(f"REFUSED — would create: {', '.join(defect_after)} "
                    f"(use --force to apply anyway)")
        return (False, msgs, defect_after)

    if dry:
        if geometry_changed:
            msgs.append(f"[dry-run] would set rect ({L},{T}) {W}x{H} EMU")
        if g.text is not None:
            msgs.append(sync_alt_text(slide, cap['hash'], cur_text, g.text, dry=True))
        return (geometry_changed or _has_style_change(g), msgs, defect_after)

    # commit geometry
    if geometry_changed:
        sh.left, sh.top, sh.width, sh.height = Emu(L), Emu(T), Emu(W), Emu(H)
    if new_name != cap['name']:
        sh._element.nvSpPr.cNvPr.set('name', new_name)
        msgs.append(f"renamed {cap['name']} -> {new_name}")
    if defect_after and force:
        msgs.append(f"FORCED despite: {', '.join(defect_after)}")

    # commit style / text
    changed_style = _apply_style_text(sh, g, msgs)
    if g.text is not None:
        msgs.append(sync_alt_text(slide, cap['hash'], cur_text, g.text, dry=False))

    return (geometry_changed or new_name != cap['name'] or changed_style, msgs, defect_after)


def picture_cnvpr_for_hash(slide, cap_hash):
    """The LIVE <p:cNvPr> of the picture with this image hash (a write persists on save),
    or None. Pairs iter_slide_pics with iter_live_pic_cnvprs by position and checks the
    pic_id, the same discipline apply_captions uses (never write a guess)."""
    pics = iter_slide_pics(slide)
    live = iter_live_pic_cnvprs(slide)
    for k, pic in enumerate(pics):
        if G.picture_hash(slide, pic.get('rid')) != cap_hash:
            continue
        if k < len(live) and live[k][1] is not None and live[k][2] == pic.get('pic_id'):
            return live[k][1]
    return None


def sync_alt_text(slide, cap_hash, old_text, new_text, dry):
    """v0.6.2: a --text correction also corrects the picture's alt-text, when (and only
    when) that alt-text was written from the old caption, i.e. it equals the old caption
    with its category prefix stripped. A person's own alt-text, a decorative mark, or no
    alt-text at all is left as it is, and the message says why."""
    c = picture_cnvpr_for_hash(slide, cap_hash)
    if c is None:
        return "alt-text: picture not found on this slide; not changed"
    if is_decorative_marked(c):
        return "alt-text: picture is marked decorative; not changed"
    cur = get_descr(c).strip()
    if not cur:
        return "alt-text: none on this picture; not added (run apply with --write-descr for that)"
    if cur != (derive_alt_text(old_text) or '').strip():
        return "alt-text kept: it was not written from this caption"
    new_alt = derive_alt_text(new_text)
    if dry:
        return f'[dry-run] alt-text would become "{new_alt}"'
    set_descr(c, new_alt)
    return f'alt-text -> "{new_alt}"'


def _has_style_change(g):
    return any(v is not None for v in (g.font_size, g.font_color, g.italic,
                                       g.font_name, g.bg_color, g.border_color, g.text))


def _apply_style_text(sh, g, msgs):
    changed = False
    try:
        tf = sh.text_frame
    except Exception:
        if _has_style_change(g):
            msgs.append("WARN: shape has no text frame; style/text changes skipped")
        return False

    if g.text is not None:
        # preserve the first run's formatting; replace text content
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
        # clear all paragraphs but the first, set first run text
        p0 = tf.paragraphs[0]
        for extra_p in list(tf.paragraphs[1:]):
            extra_p._p.getparent().remove(extra_p._p)
        if p0.runs:
            p0.runs[0].text = g.text
            for r in list(p0.runs[1:]):
                r._r.getparent().remove(r._r)
        else:
            p0.add_run().text = g.text
        changed = True
        msgs.append(f'text -> "{g.text}"')

    # style applies to every run in the box
    for para in tf.paragraphs:
        for run in para.runs:
            if g.font_size is not None:
                run.font.size = Pt(g.font_size); changed = True
            if g.font_color is not None:
                run.font.color.rgb = RGBColor.from_string(g.font_color); changed = True
            if g.italic is not None:
                run.font.italic = g.italic; changed = True
            if g.font_name is not None:
                run.font.name = g.font_name; changed = True
    if g.font_size is not None:  msgs.append(f"font-size {g.font_size}pt")
    if g.font_color is not None: msgs.append(f"font-color #{g.font_color}")
    if g.italic is not None:     msgs.append(f"italic {g.italic}")
    if g.font_name is not None:  msgs.append(f"font-name {g.font_name}")

    if g.bg_color is not None:
        if g.bg_color == '':
            try:
                sh.fill.background()
            except Exception:
                pass
            msgs.append("bg transparent")
        else:
            sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor.from_string(g.bg_color)
            msgs.append(f"bg #{g.bg_color}")
        changed = True
    if g.border_color is not None:
        if g.border_color == '':
            try:
                sh.line.fill.background()
            except Exception:
                pass
            msgs.append("border off")
        else:
            sh.line.color.rgb = RGBColor.from_string(g.border_color)
            sh.line.width = Emu(6350)
            msgs.append(f"border #{g.border_color}")
        changed = True
    return changed


# ---------------------------------------------------------------------------
# CLI — parse interleaved --slide groups
# ---------------------------------------------------------------------------
def build_group_parser():
    p = argparse.ArgumentParser(add_help=False)
    p.add_argument('--slide', type=int, required=True)
    p.add_argument('--which', type=int, default=None,
                   help='1-based index of the caption on the slide (top-to-bottom). Default: all.')
    p.add_argument('--hash', dest='hash', default=None,
                   help='Target only the caption whose shape name ends with this image hash.')
    # resize
    p.add_argument('--height', type=int, default=None)
    p.add_argument('--height-in', dest='height_in', type=float, default=None)
    p.add_argument('--width', type=int, default=None)
    p.add_argument('--width-in', dest='width_in', type=float, default=None)
    p.add_argument('--shrink-box', dest='shrink_box', action='store_true')
    # reposition
    p.add_argument('--move', choices=['below', 'above', 'left', 'right', 'bottom'], default=None)
    p.add_argument('--nudge-x', dest='nudge_x', type=int, default=0)
    p.add_argument('--nudge-y', dest='nudge_y', type=int, default=0)
    # restyle
    p.add_argument('--font-size', dest='font_size', type=float, default=None)
    p.add_argument('--font-color', dest='font_color', default=None)
    p.add_argument('--italic', dest='italic', type=lambda v: v.lower() in ('1', 'true', 'yes', 'y'),
                   default=None)
    p.add_argument('--font-name', dest='font_name', default=None)
    p.add_argument('--bg-color', dest='bg_color', default=None)
    p.add_argument('--border-color', dest='border_color', default=None)
    # retext
    p.add_argument('--text', default=None)
    return p


def split_groups(argv):
    """Split argv into per-`--slide` chunks. Returns (deck_path, global_opts_argv, [group_argv,...])."""
    # first non-flag token before the first --slide is the deck path
    groups, cur = [], None
    deck = None
    globals_argv = []
    i = 0
    GLOBAL_FLAGS = {'--force', '--dry-run', '--no-backup', '--verify'}
    while i < len(argv):
        tok = argv[i]
        if tok == '--slide':
            if cur is not None:
                groups.append(cur)
            cur = ['--slide']
            i += 1
            continue
        if cur is None:
            # pre-slide region: deck path or a global flag
            if tok in GLOBAL_FLAGS:
                globals_argv.append(tok)
            elif deck is None and not tok.startswith('-'):
                deck = tok
            else:
                globals_argv.append(tok)
        else:
            if tok in GLOBAL_FLAGS:
                globals_argv.append(tok)
            else:
                cur.append(tok)
        i += 1
    if cur is not None:
        groups.append(cur)
    return deck, globals_argv, groups


def main():
    argv = sys.argv[1:]
    if not argv or argv[0] in ('-h', '--help'):
        print(__doc__); sys.exit(0 if argv else 2)

    deck, globals_argv, group_argvs = split_groups(argv)
    if not deck or not os.path.isfile(deck):
        print(f"ERROR: deck not found: {deck!r}"); sys.exit(2)
    if not group_argvs:
        print("ERROR: no --slide correction groups given (see --help)"); sys.exit(2)

    gp = argparse.ArgumentParser(add_help=False)
    gp.add_argument('--force', action='store_true')
    gp.add_argument('--dry-run', dest='dry_run', action='store_true')
    gp.add_argument('--no-backup', dest='no_backup', action='store_true')
    gp.add_argument('--verify', action='store_true')
    gopts, _ = gp.parse_known_args(globals_argv)

    grp_parser = build_group_parser()
    groups = [grp_parser.parse_args(ga) for ga in group_argvs]

    prs = Presentation(deck)
    slides = list(prs.slides)
    n_slides = len(slides)

    bg_hashes = G.repeated_background_hashes(prs)
    any_change = False
    any_refused = False      # a fix refused by the gate -> exit 4
    any_unmatched = False    # a slide out of range or no matching caption -> exit 2
    print(f"Deck: {deck}  ({n_slides} slides)")
    print(f"Mode: {'DRY-RUN (no write)' if gopts.dry_run else 'EDIT IN PLACE'}"
          f"{'  [--force]' if gopts.force else ''}\n")

    for g in groups:
        if g.slide < 1 or g.slide > n_slides:
            print(f"slide {g.slide}: OUT OF RANGE (1..{n_slides}) — skipped"); any_unmatched = True
            continue
        slide = slides[g.slide - 1]
        caps = caption_shapes(slide)
        # filter by hash / which
        if g.hash:
            caps = [c for c in caps if c['hash'].endswith(g.hash) or c['hash'] == g.hash]
        if g.which is not None:
            caps = caps[g.which - 1: g.which] if 1 <= g.which <= len(caps) else []
        if not caps:
            print(f"slide {g.slide}: no matching captioner caption "
                  f"({'hash=' + g.hash + ' ' if g.hash else ''}"
                  f"{'which=' + str(g.which) if g.which is not None else 'any'}) — nothing to fix")
            any_unmatched = True
            continue
        for c in caps:
            label = f"slide {g.slide} [{c['name']}]"
            try:
                changed, msgs, defect = apply_correction(
                    slide, c, g, prs.slide_width, prs.slide_height,
                    force=gopts.force, dry=gopts.dry_run, bg_hashes=bg_hashes)
            except Exception as e:
                print(f"  {label}: ERROR {e}"); any_refused = True; continue
            tag = 'CHANGED' if changed else ('REFUSED' if defect else 'no-op')
            if changed:
                any_change = True
            if defect and not changed:
                any_refused = True
            print(f"  {label}: {tag}")
            for m in msgs:
                print(f"      - {m}")

    if any_change and not gopts.dry_run:
        if not gopts.no_backup:
            bak = deck + '.bak.pptx'
            try:
                shutil.copy(deck, bak)
                print(f"\nBackup: {bak}")
            except Exception as e:
                print(f"\nWARN: backup failed ({e}); proceeding to save anyway")
        prs.save(deck)
        print(f"Saved: {deck}")
    elif gopts.dry_run:
        print("\n(dry-run — no file written)")
    else:
        print("\nNo changes applied.")

    # optional post-fix verification gate
    if gopts.verify and not gopts.dry_run:
        defects = run_inline_verify(deck)
        if defects:
            print("\nVERIFY: remaining placement defects after fix:")
            for d in defects:
                print(f"  - {d}")
            sys.exit(4)
        print("\nVERIFY: clean — no caption placement defects.")

    if any_refused and not gopts.force:
        sys.exit(4)
    sys.exit(2 if any_unmatched else 0)


def run_inline_verify(deck):
    """Run the placement gate (the same one verify.py runs) on every caption of the
    saved deck. Returns 'slide N [name]: <defect>' strings; empty == clean."""
    out = []
    prs = Presentation(deck)
    bg = G.repeated_background_hashes(prs)
    for idx, slide in enumerate(prs.slides, 1):
        for c, letters in G.slide_gate_defects(slide, prs.slide_width, prs.slide_height, bg):
            for x in letters:
                out.append(f"slide {idx} [{c['name']}]: {G.PATTERN_NAMES[x]}")
    return out


if __name__ == '__main__':
    main()
