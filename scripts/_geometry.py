"""Shared geometry for captioner: placement helpers and the one placement gate.

Imported by apply_captions.py, verify.py and fix_captions.py so all three agree on
footer clearance, obstacle rects and what counts as a defect.

`caption_gate_defects` is the gate. verify.py and `fix_captions.py --verify` run it
on every caption, and apply_captions.py runs it on each caption just before writing
it, so a caption apply writes always passes verify. apply's placement search adds
its own, stricter tolerances on top; those decide WHERE a caption goes, the gate
decides whether a placed caption is a defect.

Obstacle tests are 2D (`clear_all_obstacles_2d`): a caption is blocked only when it
overlaps an obstacle in both axes.
"""
import hashlib
from pptx.enum.shapes import PP_PLACEHOLDER
from _oxml_pics import iter_slide_pics, resolve_blob

# ---------------------------------------------------------------------------
# Geometry constants — single source of truth for all three pipelines.
# ---------------------------------------------------------------------------
MIN_CAPTION_HEIGHT  = 250_000   # ~0.27 in — absolute floor for a readable caption box.
FOOTER_CLEARANCE_EMU = 91_440   # ~0.10 in — visual gap between caption bottom and footer band.
MIN_CAPTION_WIDTH_EMU = 1_828_800  # ~2.00 in — minimum width so a 30-50 char caption fits in 1 line.
EMU_PER_CHAR_DEFAULT  = 114_000  # ~0.125 in/char — conservative estimate for 10pt italic Calibri.
                                 # See "Fix-D heuristic" in SKILL.md "Known limits."
LOW_BAND_FRACTION   = 0.86       # bottom 14% of slide = "footer band" search zone.

# Placeholder type sets — kept here so apply/audit/verify agree on what counts
# as a "title" obstacle vs a "body" obstacle vs a "footer" land-mine.
TITLE_TYPES  = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
BODY_TYPES   = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.SUBTITLE,
                PP_PLACEHOLDER.OBJECT}  # CONTENT alias = OBJECT in python-pptx
FOOTER_TYPES = {PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE,
                PP_PLACEHOLDER.SLIDE_NUMBER}

# captioner_capband_ = a caption deliberately placed in the bottom strip of its
# OWN picture (v0.2.3 fallback) — better than covering text or skipping. The
# audit / verify in-picture checks exempt this prefix (the overlap is intended).
CAPTION_NAME_PREFIXES = ('captioner_caption_', 'captioner_sa_icon_', 'captioner_capband_')


# ---------------------------------------------------------------------------
# Footer band: the y-coordinate below which captions must not extend.
# ---------------------------------------------------------------------------
def slide_footer_top(slide, slide_h, exclude_caption_shapes=True):
    """Return the topmost y (EMU) of the reserved bottom band. Considers
    FOOTER/DATE/SLIDE_NUMBER placeholders on slide/layout/master AND any
    low-band text shape (catches branded master footers like "Pearson").
    A footer-typed placeholder PARKED AT THE TOP of a master (top < band)
    is NOT a bottom footer — ignore it (else the band collapses to the
    slide top). When called on a captioned deck, caption shapes are
    excluded so they don't pollute their own footer line.
    """
    limit = slide_h - 274_320  # ~0.30 in universal bottom safety margin
    band  = int(slide_h * LOW_BAND_FRACTION)

    sources = [slide]
    try:
        sources.append(slide.slide_layout)
        sources.append(slide.slide_layout.slide_master)
    except Exception:
        pass

    for src in sources:
        try:
            shapes = list(src.shapes)
        except Exception:
            continue
        for sh in shapes:
            try:
                if exclude_caption_shapes:
                    nm = sh.name or ''
                    if any(nm.startswith(p) for p in CAPTION_NAME_PREFIXES):
                        continue
                top = sh.top
                if top is None or top < band:
                    continue
                is_foot = False
                try:
                    pf = sh.placeholder_format
                    if pf is not None and pf.type in FOOTER_TYPES:
                        is_foot = True
                except Exception:
                    pass
                has_txt = bool(getattr(sh, 'has_text_frame', False)
                               and sh.text_frame.text.strip())
                if is_foot or has_txt:
                    limit = min(limit, int(top))
            except Exception:
                continue
    return max(0, limit)


def _visible_text_rect(sh):
    """(L, T, R, B) approximating the VISIBLE text region of a text shape, not its
    full bounding box. A title placeholder is often a tall box with one top-anchored
    line of text — using the full bbox makes a caption sitting below the title text
    (but inside the empty lower bbox) look like an overlap. Estimate the text height
    from paragraph/character counts and anchor it (top/middle/bottom) within the box.
    Conservative: never smaller than one line, never larger than the box."""
    l, t, w, hgt = int(sh.left), int(sh.top), int(sh.width), int(sh.height)
    try:
        tf = sh.text_frame
        # Font-aware line counting. A fixed 10pt char width badly under-counts
        # lines for large fonts (a 37pt title wraps in ~1/4 the chars), and
        # paragraphs carry explicit line breaks (\n, and \x0b/\v for a soft
        # Shift+Enter break) that must each start a new visual line. Under-counting
        # lines shrinks the obstacle so a caption lands on the title's 2nd line.
        sizes = [r.font.size.pt for para in tf.paragraphs for r in para.runs
                 if r.font.size is not None]
        font_pt = max(sizes) if sizes else 18.0
        char_w = max(1.0, font_pt * _EM_FRACTION * _EMU_PER_PT)
        cpl = max(4, int(w / char_w))
        lines = 0
        for para in tf.paragraphs:
            txt = (para.text or '')
            if not txt.strip():
                continue
            for seg in txt.replace('\x0b', '\n').replace('\v', '\n').split('\n'):
                lines += max(1, (len(seg) + cpl - 1) // cpl) if seg.strip() else 1
        lines = max(1, lines)
        line_emu = int(font_pt * 1.3 * _EMU_PER_PT)  # font-scaled line height
        vis_h = min(hgt, lines * line_emu + 40_000)  # + small padding
        anchor = None
        try:
            anchor = tf.vertical_anchor  # MSO_ANCHOR or None (None ~ top)
        except Exception:
            anchor = None
        a = str(anchor) if anchor is not None else 'TOP'
        if 'BOTTOM' in a:
            vt = t + hgt - vis_h
        elif 'MIDDLE' in a or 'CENTER' in a:
            vt = t + (hgt - vis_h) // 2
        else:                       # TOP / unknown / inherited
            vt = t
        return (l, vt, l + w, vt + vis_h)
    except Exception:
        return (l, t, l + w, t + hgt)


def slide_text_obstacle_rects(slide):
    """List of (L, T, R, B) EMU rects for the VISIBLE text region of EVERY shape on
    the slide that carries text — title, body/subtitle, AND ordinary text boxes /
    auto-shapes (AUTO_SHAPE, TEXT_BOX) that are NOT placeholders. v0.2.3 closed the
    gap where captions covered text in plain text boxes; v0.2.3.1 narrows each
    obstacle to its estimated visible-text region (anchor-aware) so a caption below
    a top-anchored title's text isn't falsely blocked by the title's tall empty box.
    Excludes captioner's own shapes and footer/date/slide-number placeholders.
    """
    rects = []
    for sh in slide.shapes:
        try:
            nm = sh.name or ''
            if nm.startswith(CAPTION_NAME_PREFIXES):
                continue
            try:
                pf = sh.placeholder_format
                if pf is not None and pf.type in FOOTER_TYPES:
                    continue
            except Exception:
                pass
            if not (getattr(sh, 'has_text_frame', False)
                    and sh.text_frame.text.strip()):
                continue
            if None in (sh.left, sh.top, sh.width, sh.height):
                continue
            rects.append(_visible_text_rect(sh))
        except Exception:
            continue
    return rects


def estimate_caption_height(text, box_width_emu, line_height_emu=160_000,
                            margin_emu=40_000, nominal_emu=MIN_CAPTION_HEIGHT):
    """Estimate the rendered height of an auto-sizing caption box so placement and
    overlap math use the height the box will ACTUALLY occupy (a 2-line caption in a
    1-line box otherwise grows down onto whatever is below it). Conservative: floors
    at `nominal_emu`, assumes ~EMU_PER_CHAR_DEFAULT per character for wrap."""
    if not text:
        return nominal_emu
    cpl = max(8, int(box_width_emu // EMU_PER_CHAR_DEFAULT))
    lines = max(1, (len(text) + cpl - 1) // cpl)
    return max(nominal_emu, lines * line_height_emu + margin_emu)


# ---------------------------------------------------------------------------
# Vertical overlap predicates.
# ---------------------------------------------------------------------------
def _voverlap_band(c_top, c_h, y_top, y_bottom, frac=0.15):
    """True if caption interval [c_top, c_top+c_h] vertically overlaps the
    band [y_top, y_bottom] by more than `frac` of caption height."""
    if y_top is None or y_bottom is None:
        return False
    iy = max(0, min(c_top + c_h, y_bottom) - max(c_top, y_top))
    return iy > frac * c_h


# ---------------------------------------------------------------------------
# 2D obstacle clearance (v0.2.2) — require overlap in BOTH axes to block.
# ---------------------------------------------------------------------------
def _to_ltrb(obs):
    """Normalize an obstacle into an (L, T, R, B) rect, or None if it can't be.
      - 4-tuple already (L, T, R, B)  -> as-is
      - 2-tuple (y_top, y_bottom)     -> full-width band (no horizontal info):
        return None so the caller can fall back to a vertical-only test rather
        than guess an x-extent. (All v0.2.2 apply-side obstacles are 4-tuples.)
    """
    if obs is None:
        return None
    if len(obs) == 4:
        return (obs[0], obs[1], obs[2], obs[3])
    return None


def _rects_block(cap, obs, vfrac=0.15):
    """True if caption rect `cap`=(L,T,R,B) is BLOCKED by obstacle `obs`=(L,T,R,B):
    they share horizontal extent (ix > 0) AND vertically overlap by more than
    `vfrac` of the caption's height. Both conditions required — a horizontally
    disjoint obstacle never blocks (the core v0.2.2 fix)."""
    cl, ct, cr, cb = cap
    ol, ot, orr, ob = obs
    ix = min(cr, orr) - max(cl, ol)
    iy = min(cb, ob) - max(ct, ot)
    c_h = max(1, cb - ct)
    return ix > 0 and iy > vfrac * c_h


def clear_all_obstacles_2d(cap_rect, obstacles, vfrac=0.15):
    """True if caption `cap_rect`=(L,T,R,B) clears EVERY obstacle in 2D.
    A 4-tuple obstacle is tested in 2D; a 2-tuple (y_top,y_bottom) obstacle,
    which lacks horizontal extent, falls back to the legacy vertical-only test
    (conservative — treats it as full-width)."""
    cl, ct, cr, cb = cap_rect
    c_h = max(1, cb - ct)
    for obs in obstacles:
        r = _to_ltrb(obs)
        if r is None:
            # No horizontal info — vertical-only fallback (full-width band).
            if obs is not None and len(obs) == 2:
                if _voverlap_band(ct, c_h, obs[0], obs[1], vfrac):
                    return False
            continue
        if _rects_block(cap_rect, r, vfrac):
            return False
    return True


# ---------------------------------------------------------------------------
# 2D rect intersection — used by audit for caption-caption overlap detection.
# ---------------------------------------------------------------------------
def rect_intersect_area(a, b):
    """Area of intersection of two (l, t, w, h) rects. 0 if disjoint."""
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ix = max(0, min(ax + aw, bx + bw) - max(ax, bx))
    iy = max(0, min(ay + ah, by + bh) - max(ay, by))
    return ix * iy


# ---------------------------------------------------------------------------
# v0.2.4 — text-overflow + structural-picture-coverage detection.
# A single word cannot wrap, so a caption box narrower than its longest word
# overflows horizontally. Char width uses a conservative em-fraction LOWER bound
# (0.50 of font size) so the check never under-reports. Icon captions render at
# 8pt / 20000-EMU side margins; regular + band captions at 10pt / 50000.
# ---------------------------------------------------------------------------
_EMU_PER_PT = 12700.0
_EM_FRACTION = 0.50

def _char_w(is_icon, font_pt=None):
    # font_pt overrides the nominal size — used when an icon caption is scaled
    # DOWN to match a small icon (so the width math tracks the real glyph size).
    pt = font_pt if font_pt else (8.0 if is_icon else 10.0)
    return pt * _EM_FRACTION * _EMU_PER_PT  # 50800 @8pt, 63500 @10pt

def required_caption_width(text, is_icon=False, headroom=1.20, font_pt=None):
    """Box width (EMU) that comfortably fits the longest single word on one line.
    `_char_w` is a deliberate LOWER bound (0.50 em); real italic glyphs run wider,
    so SIZING adds `headroom` (default +20%) above the detection threshold — the
    box ends up comfortably wider than the word, not exactly at the edge. The
    `caption_overflows` gate keeps using the bare bound so it never false-flags.
    `font_pt` lets a down-scaled icon caption size its box to the smaller glyphs."""
    words = (text or "").split()
    if not words:
        return 0
    ml = 20000 if is_icon else 50000
    return int(max(len(w) for w in words) * _char_w(is_icon, font_pt) * headroom + 2 * ml)

def caption_overflows(text, box_width, is_icon=False, font_pt=None):
    """True if the longest word in `text` cannot fit on one line in `box_width`
    (horizontal overflow — the box must be widened or the caption shortened).
    `font_pt` must match the caption's actual rendered size so the gate agrees
    with how the box was sized in apply (else a down-scaled icon false-flags)."""
    words = (text or "").split()
    if not words:
        return False
    ml = 20000 if is_icon else 50000
    return max(len(w) for w in words) * _char_w(is_icon, font_pt) > (box_width - 2 * ml)

def band_covers_structural_picture(cap_ltrb, pic_ltrb):
    """True if a bottom-band caption AT (cap_ltrb) over picture (pic_ltrb) is
    AT-RISK of burying meaningful picture content — i.e. the picture is small,
    thin, or a tall-narrow structural column (numbered chevron / icon / banner),
    as opposed to a large photo where a thin bottom strip is harmless. Thresholds
    from the 49-deck corpus scan (2026-05-30)."""
    pw = pic_ltrb[2] - pic_ltrb[0]
    ph = pic_ltrb[3] - pic_ltrb[1]
    if pw <= 0 or ph <= 0:
        return False
    frac_h = (cap_ltrb[3] - cap_ltrb[1]) / ph
    inch = 914400.0
    min_edge = min(pw, ph)
    ar = pw / ph
    if frac_h > 0.40:
        return True
    if min_edge < 1.6 * inch and frac_h > 0.25:
        return True
    if ar < 0.85 and ph < 2.5 * inch and frac_h > 0.25:
        return True
    return False


# ---------------------------------------------------------------------------
# Picture coverage (informational column on flagged-self-check audit rows).
# ---------------------------------------------------------------------------
def visible_coverage(p_left, p_top, p_width, p_height, slide_w, slide_h):
    """Fraction of slide area that the picture's on-slide-visible region
    covers. Clamps to slide bounds (a picture that overflows the slide
    edges doesn't get credit for the off-slide portion)."""
    vis_left   = max(0, p_left)
    vis_top    = max(0, p_top)
    vis_right  = min(slide_w, p_left + p_width)
    vis_bottom = min(slide_h, p_top + p_height)
    vis_w = max(0, vis_right - vis_left)
    vis_h = max(0, vis_bottom - vis_top)
    return (vis_w * vis_h) / (slide_w * slide_h)


# ---------------------------------------------------------------------------
# The placement gate (v0.6.0) — ONE definition of a caption defect, shared by
# apply_captions.py (pre-write), verify.py and fix_captions.py --verify.
# ---------------------------------------------------------------------------
CAPTION_PREFIX = 'captioner_caption_'
BAND_PREFIX = 'captioner_capband_'
SA_ICON_PREFIX = 'captioner_sa_icon_'
BG_REPEAT_THRESHOLD = 4   # default of apply_captions --bg-repeat-threshold

# Pattern letters, in report order.
#   T text overlap · B footer · C inside a picture · E caption on caption
#   O text overflow · P band buries a small/structural picture · S off-slide
GATE_PATTERNS = ('T', 'B', 'C', 'E', 'O', 'P', 'S')
PATTERN_NAMES = {'T': 'text-overlap', 'B': 'footer', 'C': 'inside-picture',
                 'E': 'caption-overlap', 'O': 'overflow', 'P': 'covers-small-picture',
                 'S': 'off-slide'}


def _ltrb_intersect(a, b):
    ix = min(a[2], b[2]) - max(a[0], b[0])
    iy = min(a[3], b[3]) - max(a[1], b[1])
    return ix * iy if (ix > 0 and iy > 0) else 0


def caption_gate_defects(cap, name, text, font_pt, text_rects, footer_top,
                         pic_rects, other_caps, slide_w, slide_h):
    """Defect pattern letters for one caption; an empty list means clean.

    cap, every text rect, picture rect and other-caption rect are (L, T, R, B) EMU.
    pic_rects are the pictures that count as obstacles (repeated backgrounds are
    left out by the caller); a caption's own picture is included, because only band
    and SmartArt-icon captions may sit inside a picture. `name` is the shape name:
    its prefix says whether the caption is a band or an icon caption."""
    l, t, r, b = cap
    w, h = r - l, b - t
    area = max(1, w * h)
    is_icon = name.startswith(SA_ICON_PREFIX)
    is_band = name.startswith(BAND_PREFIX)
    out = []
    if any(_ltrb_intersect(cap, tr) > 0.05 * area for tr in text_rects):
        out.append('T')
    if b > footer_top - FOOTER_CLEARANCE_EMU:
        out.append('B')
    if not (is_icon or is_band) and any(_ltrb_intersect(cap, pr) > 0.50 * area
                                        for pr in pic_rects):
        out.append('C')
    for oc in other_caps:
        ov = _ltrb_intersect(cap, oc)
        oa = max(1, (oc[2] - oc[0]) * (oc[3] - oc[1]))
        if ov and (ov / area > 0.05 or ov / oa > 0.05):
            out.append('E')
            break
    if caption_overflows(text, w, is_icon=is_icon, font_pt=font_pt):
        out.append('O')
    if is_band:
        best, best_ov = None, 0
        for pr in pic_rects:
            ov = _ltrb_intersect(cap, pr)
            if ov > best_ov:
                best, best_ov = pr, ov
        if best is not None and band_covers_structural_picture(cap, best):
            out.append('P')
    if l < 0 or t < 0 or r > slide_w or b > slide_h:
        out.append('S')
    return out


def picture_hash(slide, rid):
    """12-hex-char sha256 of a picture's bytes (the key captions.json uses), or None."""
    if rid is None:
        return None
    try:
        return hashlib.sha256(resolve_blob(slide, rid)).hexdigest()[:12]
    except Exception:
        return None


def repeated_background_hashes(prs, threshold=BG_REPEAT_THRESHOLD):
    """Hashes of images that appear on >= threshold distinct slides. These are template
    backgrounds: never a placement obstacle, never given a visible caption."""
    seen = {}
    for si, slide in enumerate(prs.slides):
        for p in iter_slide_pics(slide):
            h = picture_hash(slide, p.get('rid'))
            if h:
                seen.setdefault(h, set()).add(si)
    return {h for h, s in seen.items() if threshold and len(s) >= threshold}


def slide_picture_rects(slide, bg_hashes=()):
    """[(hash, (L, T, R, B)), ...] for every placed picture on the slide, repeated
    backgrounds left out."""
    out = []
    for p in iter_slide_pics(slide):
        ox, oy, cx, cy = p.get('off_x'), p.get('off_y'), p.get('ext_cx'), p.get('ext_cy')
        if None in (ox, oy, cx, cy):
            continue
        h = picture_hash(slide, p.get('rid'))
        if h in bg_hashes:
            continue
        out.append((h, (int(ox), int(oy), int(ox) + int(cx), int(oy) + int(cy))))
    return out


def slide_caption_shapes(slide):
    """Every captioner caption on the slide, as dicts with shape, name, hash (the image
    hash in the shape name; '' for icon captions), rect (L, T, R, B), text and font_pt
    (the first run's size, so the overflow test measures the real glyphs)."""
    out = []
    for sh in slide.shapes:
        nm = sh.name or ''
        prefix = next((p for p in (CAPTION_PREFIX, BAND_PREFIX, SA_ICON_PREFIX)
                       if nm.startswith(p)), None)
        if prefix is None or None in (sh.left, sh.top, sh.width, sh.height):
            continue
        txt, fpt = '', None
        try:
            if getattr(sh, 'has_text_frame', False):
                txt = sh.text_frame.text
                for para in sh.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.size is not None:
                            fpt = run.font.size.pt
                            break
                    if fpt is not None:
                        break
        except Exception:
            pass
        l, t = int(sh.left), int(sh.top)
        out.append({'shape': sh, 'name': nm,
                    'hash': '' if prefix == SA_ICON_PREFIX else nm[len(prefix):],
                    'rect': (l, t, l + int(sh.width), t + int(sh.height)),
                    'text': txt, 'font_pt': fpt})
    return out


def slide_gate_defects(slide, slide_w, slide_h, bg_hashes=()):
    """Run the gate on every caption of one finished slide.
    Returns [(caption dict, [pattern letters]), ...] for every caption."""
    text_rects = slide_text_obstacle_rects(slide)
    footer_top = slide_footer_top(slide, slide_h, exclude_caption_shapes=True)
    pics = [r for _h, r in slide_picture_rects(slide, bg_hashes)]
    caps = slide_caption_shapes(slide)
    out = []
    for i, c in enumerate(caps):
        others = [o['rect'] for j, o in enumerate(caps) if j != i]
        out.append((c, caption_gate_defects(c['rect'], c['name'], c['text'], c['font_pt'],
                                            text_rects, footer_top, pics, others,
                                            slide_w, slide_h)))
    return out
