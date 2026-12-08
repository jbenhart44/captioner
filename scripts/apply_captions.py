"""Apply captions from captions.json to every deck listed in manifest.json.

Usage:
  python3 apply_captions.py <work_dir> [--dry-run] [--write-descr | --descr-only]
                            [--replace-autogen-descr] [--update-existing]
                            [--overwrite-output] [--spellcheck] [--dateqc] [...]
  python3 apply_captions.py --help      (every flag, with its default)

Expects:
  <work_dir>/manifest.json    (from extract_images.py)
  <work_dir>/captions.json    (written by Claude after reading images)
      Format: {"<deck>/<hash>.<ext>": "<short caption>", ...}
      Special value "[decorative]" -> no visible caption; alt-text marks it decorative

Produces:
  <work_dir>/captioned_decks/<deck>_captioned.pptx
  <work_dir>/audit/<deck>_audit.csv            (one row per picture: what was done)
  <work_dir>/audit/<deck>_descr_audit.csv      (with --write-descr / --descr-only)
  <work_dir>/coverage_report.csv

Every run rebuilds the output from the SOURCE deck. Exit codes:
  0  done
  2  usage error (no manifest.json / captions.json)
  3  --spellcheck was asked for but pyspellchecker is not installed (captions still applied)
  4  refused: the source deck already holds captioner shapes (pass --update-existing)
  7  refused: the captioned deck in captioned_decks/ was changed after captioner wrote it
     (a hand edit or a fix_captions.py correction). A copy was kept; pass --overwrite-output
     to rebuild from the source anyway.
"""
import sys, os, json, shutil, csv, hashlib, argparse, re, datetime
from collections import Counter
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu, Pt
from _oxml_pics import iter_slide_pics, resolve_blob, guess_ext
from _descr_writer import (
    iter_live_pic_cnvprs, decide_descr, apply_decision, derive_alt_text,
    is_decorative_marked, get_descr, load_descr_oracle, write_descr_audit,
    load_descr_priors, effective_oracle,
    DECORATIVE_MARK,
)
from _descr_writer import is_autogen_descr
from _geometry import (
    slide_footer_top as _g_slide_footer_top,
    slide_text_obstacle_rects as _g_text_rects,
    clear_all_obstacles_2d, visible_coverage, estimate_caption_height,
    required_caption_width, caption_overflows, band_covers_structural_picture,
    caption_gate_defects, PATTERN_NAMES,
    FOOTER_CLEARANCE_EMU, MIN_CAPTION_WIDTH_EMU, EMU_PER_CHAR_DEFAULT,
)
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE

CAPTION_SHAPE_NAME_PREFIX = 'captioner_caption_'  # idempotency marker
CAPTION_BAND_NAME_PREFIX = 'captioner_capband_'   # caption deliberately in own-picture bottom strip
BAND_FONT_PT = 6   # in-picture band captions render SMALL — overlap less photo, fit tight spots
SMARTART_SHAPE_NAME_PREFIX = 'captioner_smartart_'  # idempotency marker for SmartArt captions
SMARTART_ICON_SHAPE_NAME_PREFIX = 'captioner_sa_icon_'  # idempotency marker for per-icon SmartArt captions
CAPTIONER_SHAPE_PREFIXES = (CAPTION_SHAPE_NAME_PREFIX, CAPTION_BAND_NAME_PREFIX,
                            SMARTART_SHAPE_NAME_PREFIX, SMARTART_ICON_SHAPE_NAME_PREFIX)
EXIT_ALREADY_CAPTIONED = 4
EXIT_OUTPUT_EDITED = 7
MIN_CAPTION_HEIGHT = 250000

# Audit actions that mean "a visible caption is on the slide" (dry-run forms stripped first).
PLACED_ACTIONS = ('added', 'inside-bottom', 'fallback-above', 'side-right', 'side-left',
                  'added-smartart-icon')


def tally_actions(action_counter):
    """Coverage numbers from an audit-action Counter. ONE definition, used by the printed
    per-deck line, the TOTAL line and coverage_report.csv, so they cannot disagree.
    Every 'flagged-*' action is a real gap: a picture left without a visible caption."""
    t = Counter()
    for act, n in action_counter.items():
        a = act.replace('dry-run-would-', '')
        if a in PLACED_ACTIONS:
            t['placed'] += n
        elif a.startswith('flagged-'):
            t['no_slot'] += n
        elif a == 'skipped-decorative':
            t['decorative'] += n
        elif a == 'skipped-decorative-background':
            t['decorative_bg'] += n
        elif a == 'skipped-smartart-text-only':
            t['text_only_sa'] += n
        elif a == 'skipped-descr-only':
            t['descr_only'] += n
        elif a in ('skipped-no-caption', 'skipped-linked-no-embed',
                   'skipped-image-extract-failed'):
            t['errored'] += n
    return t


class AlreadyCaptionedError(Exception):
    """The source deck already holds captioner shapes and --update-existing was not passed."""


class OutputEditedError(Exception):
    """The output deck changed after captioner wrote it and --overwrite-output was not passed."""


def _sha256_file(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


def _written_record(audit_dir, deck):
    return os.path.join(audit_dir, f"{deck}_written.sha256")


def read_written_sha(audit_dir, deck):
    """sha256 of the output deck as captioner last saved it, or None if there is no record."""
    try:
        with open(_written_record(audit_dir, deck), encoding='utf-8') as f:
            return f.read().split()[0]
    except (OSError, IndexError):
        return None


def record_written_sha(audit_dir, deck, dst):
    with open(_written_record(audit_dir, deck), 'w', encoding='utf-8') as f:
        f.write(f"{_sha256_file(dst)}  {os.path.basename(dst)}\n")


def guard_edited_output(dst, audit_dir, deck, overwrite_output):
    """Fix 5 (v0.6.0). A re-run rebuilds the output from the source deck, so anything done
    to the old output since captioner wrote it (a hand edit, a fix_captions.py correction)
    would be lost. If the output differs from what captioner last wrote, keep a copy and
    refuse, unless overwrite_output. Returns the copy's path, or None if nothing was at risk."""
    if not os.path.exists(dst):
        return None
    recorded = read_written_sha(audit_dir, deck)
    if recorded is not None and recorded == _sha256_file(dst):
        return None   # untouched since captioner wrote it: safe to rebuild
    stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
    keep = f"{dst[:-5]}.edited-{stamp}.pptx"
    shutil.copy2(dst, keep)
    if overwrite_output:
        return keep
    why = ("was changed after captioner wrote it" if recorded is not None
           else "has no record of being written by this captioner work folder")
    raise OutputEditedError(
        f"{os.path.basename(dst)} {why}. Re-running rebuilds it from the source deck, which "
        f"would lose those changes, so nothing was written. Your version is kept at "
        f"{os.path.basename(keep)}. To rebuild anyway (the copy stays), pass --overwrite-output.")


def count_captioner_shapes(prs):
    """Number of shapes captioner added to this deck in an earlier run (any of its name prefixes)."""
    n = 0
    for slide in prs.slides:
        for sh in slide.shapes:
            try:
                name = sh.name or ''
            except Exception:
                continue
            if name.startswith(CAPTIONER_SHAPE_PREFIXES):
                n += 1
    return n

NS_A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'

# ---------------------------------------------------------------------------
# Spell-check and date/template QC: OFF unless asked for (--spellcheck, --dateqc;
# v0.6.0). FLAG-ONLY: never edits the .pptx, never auto-corrects. Suspects go to
# qc/<deck>_spellcheck.csv for a human. A user-extensible whitelist
# (spellcheck_whitelist.txt) keeps domain terms and names from being flagged.
# ---------------------------------------------------------------------------
WHITELIST_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'spellcheck_whitelist.txt')
# Typos a generic dictionary does not suggest well: {'misspelling': 'correction'}.
# Empty by default; add your own course's names here.
SPELL_KNOWN_BAD = {}


def _load_whitelist():
    wl = set()
    try:
        with open(WHITELIST_PATH, encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#'):
                    continue
                for tok in line.split():
                    wl.add(tok.lower())
    except OSError:
        pass
    return wl


def init_spellcheck(enabled):
    """Return (SpellChecker|None, whitelist set, status str). Degrades gracefully
    if pyspellchecker is not installed (feature is optional)."""
    if not enabled:
        return None, set(), 'disabled'
    wl = _load_whitelist()
    try:
        from spellchecker import SpellChecker
    except ImportError:
        return None, wl, 'unavailable'  # documented optional dependency
    return SpellChecker(distance=1), wl, 'ready'


def spell_scan(text, source, s_idx, sp, wl, seen, rows):
    """Append suspected-misspelling rows for `text`. FLAG-ONLY — no mutation.
    `source` is 'caption' or 'slide-text'. `seen` dedupes (source, slide, word)."""
    if not text:
        return
    low_line = text.lower()
    if 'http' in low_line or 'www.' in low_line or '://' in low_line \
            or any(d in low_line for d in ('.com', '.org', '.ai', '.io',
                                           '.gov', '.edu', '.net', '.co/')):
        return  # URL / citation / product-domain line: not prose
    for tok in re.findall(r"[A-Za-z][A-Za-z'\-]+", text):
        low = tok.lower().strip("'-")
        if low in SPELL_KNOWN_BAD:
            sug, known = SPELL_KNOWN_BAD[low], True
        else:
            if len(low) < 4 or tok.isupper():
                continue
            if any(ch.isdigit() for ch in tok) or "'" in tok or '-' in tok:
                continue
            # Plural-of-acronym (NPVs, IRRs, CEOs, KPIs, MNCs, SVMs, CNNs, GPTs):
            # the singular form is an all-caps acronym -> not a misspelling.
            if low.endswith('s') and len(tok) >= 3 and tok[:-1].isupper():
                continue
            if low in wl or sp is None:
                continue
            if not sp.unknown([low]):
                continue
            sug = sp.correction(low)
            if not sug or sug == low:
                continue
            known = False
        # Likely proper noun (Capitalized, not all-caps) -> the agent must
        # web-verify the canonical spelling before presenting it as a fix.
        verify_name = bool(tok[:1].isupper() and not tok.isupper())
        key = (source, s_idx, low)
        if key in seen:
            continue
        seen.add(key)
        rows.append({
            'slide': s_idx, 'source': source, 'term': tok,
            'suggestion': sug, 'known_bad': known,
            'verify_name': verify_name,
            'context': text.strip()[:110].replace('\n', ' '),
        })


_QC_PLACEHOLDER = ("click to add", "lorem ipsum", "[gap", "tbd", "xxx",
                   "placeholder text", "insert text here", "your text here")
_QC_DOUBLE = re.compile(r"\b(\w{3,})\s+\1\b", re.IGNORECASE)
_QC_DATE = re.compile(r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
                      r"[a-z]*\.?\s+\d{1,2}(?:,?\s*\d{4})?\b")


def qc_scan(text, source, s_idx, seen, rows):
    """READ-ONLY date / doubled-word / leftover-template scan. FLAG-ONLY — never
    edits the .pptx. Generic (no course-specific year/code rules). `seen` dedupes.
    Date strings are tagged 'date-review' (informational, not asserted wrong)."""
    if not text:
        return
    low = text.lower()
    for ph in _QC_PLACEHOLDER:
        if ph in low:
            k = ('placeholder', s_idx, ph)
            if k not in seen:
                seen.add(k)
                rows.append({'slide': s_idx, 'source': source, 'kind': 'leftover-template',
                             'detail': ph, 'context': text.strip()[:110].replace('\n', ' ')})
    for m in set(w.lower() for w in _QC_DOUBLE.findall(text)):
        if m in ('that', 'had', 'is', 'the'):  # common legitimate repeats
            continue
        k = ('double', s_idx, m)
        if k not in seen:
            seen.add(k)
            rows.append({'slide': s_idx, 'source': source, 'kind': 'doubled-word',
                         'detail': f"{m} {m}", 'context': text.strip()[:110].replace('\n', ' ')})
    for m in _QC_DATE.findall(text):
        k = ('date', s_idx, m.strip())
        if k not in seen:
            seen.add(k)
            rows.append({'slide': s_idx, 'source': source, 'kind': 'date-review',
                         'detail': m.strip(), 'context': text.strip()[:110].replace('\n', ' ')})


def resolve_ph_geometry(slide, ph_idx):
    """A picture content-placeholder's geometry is inherited from the layout/
    master; the <p:pic> itself often has NO <a:xfrm>. python-pptx resolves the
    inheritance, so match the slide placeholder by idx and read its effective
    box. Returns (left, top, width, height) EMU or None. (The 2026-05-18
    off-page-caption bug: placeholder pics fell back to (0, 50000).)"""
    try:
        for ph in slide.placeholders:
            pf = ph.placeholder_format
            if pf is not None and pf.idx == ph_idx:
                if None not in (ph.left, ph.top, ph.width, ph.height):
                    return int(ph.left), int(ph.top), int(ph.width), int(ph.height)
    except Exception:
        pass
    return None


def iter_slide_body_text(shapes):
    """Yield instructor-authored text (text frames + tables), recursing groups,
    skipping captioner's own added shapes."""
    for sh in shapes:
        try:
            name = sh.name or ''
        except Exception:
            name = ''
        if name.startswith((CAPTION_SHAPE_NAME_PREFIX, SMARTART_SHAPE_NAME_PREFIX,
                            SMARTART_ICON_SHAPE_NAME_PREFIX)):
            continue
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from iter_slide_body_text(sh.shapes)
                continue
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            yield cell.text
                continue
        except Exception:
            pass
        if getattr(sh, 'has_text_frame', False):
            t = sh.text_frame.text
            if t and t.strip():
                yield t


def iter_smartart_frames(slide):
    """Yield graphicFrame shapes that contain SmartArt (diagram) content."""
    for sh in slide.shapes:
        try:
            if not sh._element.tag.endswith('}graphicFrame'):
                continue
            for child in sh._element.iter():
                ctag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
                if ctag == 'graphicData' and 'diagram' in (child.get('uri') or ''):
                    yield sh
                    break
        except Exception:
            continue


def _camel_to_words(s):
    """Icons_VideoCamera -> 'video camera'. CheckMark -> 'check mark'."""
    s = s.replace('Icons_', '').replace('Icon_', '')
    # Insert space before each capital letter (except first), then lowercase
    out = re.sub(r'(?<!^)(?=[A-Z])', ' ', s).lower()
    return out.strip()


def extract_smartart_icon_placements(slide_part, frame):
    """For each icon embedded in this SmartArt, return its name + slide-absolute bounding box.

    Returns list of dicts: {name, x, y, cx, cy} in EMU (slide-absolute).
    Strategy: walk slide.part.rels for the diagramDrawing part (Microsoft cache that
    contains the rendered SmartArt with explicit per-shape geometry), iterate its <dsp:sp>
    elements, follow each shape's <a:blip r:embed=...> to the SVG image, parse the SVG id
    to get the icon name, and compute slide-absolute coords by adding the frame offset.
    """
    NS_DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram'
    DRAWING_RELTYPE = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing'
    try:
        # Find the diagramDrawing part referenced by this slide (PowerPoint caches it
        # under the slide's rels, not the diagramData's rels)
        drawing_part = None
        for rel in slide_part.rels.values():
            if rel.reltype == DRAWING_RELTYPE:
                drawing_part = rel.target_part
                break
        if drawing_part is None:
            return []
        # Build rId -> svg-id lookup for this drawing part
        rid_to_svg_name = {}
        for rel in drawing_part.rels.values():
            if not rel.reltype.endswith('/image'):
                continue
            tp = rel.target_part
            if not str(getattr(tp, 'partname', '')).lower().endswith('.svg'):
                continue
            try:
                text = tp.blob.decode('utf-8', errors='ignore')
            except Exception:
                continue
            m = re.search(r'<svg[^>]*\bid="([^"]+)"', text)
            if m:
                rid_to_svg_name[rel.rId] = _camel_to_words(m.group(1))
        if not rid_to_svg_name:
            return []
        from lxml import etree
        root = etree.fromstring(drawing_part.blob)
        out = []
        f_left, f_top = frame.left, frame.top
        for sp in root.iter(f'{{{NS_DSP}}}sp'):
            # Prefer <asvg:svgBlip r:embed=rId> (points at the SVG which carries the icon name);
            # fall back to <a:blip> (points at the PNG, which has no name) for shapes without SVG.
            embed_rid = None
            for el in sp.iter():
                ltag = el.tag.split('}')[-1] if '}' in el.tag else el.tag
                if ltag == 'svgBlip':
                    for k, v in el.attrib.items():
                        if k.endswith('}embed') or k == 'embed':
                            embed_rid = v
                            break
                    if embed_rid:
                        break
            if not embed_rid:
                for blip in sp.iter(f'{NS_A}blip'):
                    for k, v in blip.attrib.items():
                        if k.endswith('}embed') or k == 'embed':
                            embed_rid = v
                            break
                    if embed_rid:
                        break
            if not embed_rid or embed_rid not in rid_to_svg_name:
                continue
            # Find the xfrm geometry
            off_x = off_y = ext_cx = ext_cy = None
            for xfrm in sp.iter():
                tag = xfrm.tag.split('}')[-1]
                if tag != 'xfrm':
                    continue
                for child in xfrm:
                    ctag = child.tag.split('}')[-1]
                    if ctag == 'off':
                        off_x = int(child.get('x', 0))
                        off_y = int(child.get('y', 0))
                    elif ctag == 'ext':
                        ext_cx = int(child.get('cx', 0))
                        ext_cy = int(child.get('cy', 0))
                if off_x is not None and ext_cx is not None:
                    break
            if off_x is None or ext_cx is None:
                continue
            out.append({
                'name': rid_to_svg_name[embed_rid],
                'x': f_left + off_x,
                'y': f_top + off_y,
                'cx': ext_cx,
                'cy': ext_cy,
            })
        return out
    except Exception:
        return []


def remove_previous_smartart_icon_caption_shapes(slide):
    spTree = slide.shapes._spTree
    to_remove = []
    for sh in slide.shapes:
        try:
            name = sh.name or ''
        except Exception:
            continue
        if name.startswith(SMARTART_ICON_SHAPE_NAME_PREFIX):
            to_remove.append(sh._element)
    for el in to_remove:
        spTree.remove(el)
    return len(to_remove)


def remove_previous_smartart_caption_shapes(slide):
    """Remove SmartArt caption text boxes previously added by /captioner."""
    spTree = slide.shapes._spTree
    to_remove = []
    for sh in slide.shapes:
        try:
            name = sh.name or ''
        except Exception:
            continue
        if name.startswith(SMARTART_SHAPE_NAME_PREFIX):
            to_remove.append(sh._element)
    for el in to_remove:
        spTree.remove(el)
    return len(to_remove)


def remove_previous_caption_shapes(slide, target_pic_hash=None):
    """Remove the caption text boxes (ordinary and in-picture band) that captioner added.

    If target_pic_hash is given, only the captions for that picture's hash (the shape-name
    suffix) are removed. Returns the number removed. --update-existing calls this on a source
    deck that already holds captioner captions, so the new run replaces them instead of adding
    a second set. Hand edits to those captions are not carried over: a re-run rebuilds
    captions from captions.json (v0.6.0)."""
    spTree = slide.shapes._spTree
    to_remove = []
    for sh in slide.shapes:
        try:
            name = sh.name or ''
        except Exception:
            continue
        prefix = next((p for p in (CAPTION_SHAPE_NAME_PREFIX, CAPTION_BAND_NAME_PREFIX)
                       if name.startswith(p)), None)
        if prefix is None:
            continue
        if target_pic_hash is not None and not name.endswith(target_pic_hash):
            continue
        to_remove.append(sh._element)
    for el in to_remove:
        spTree.remove(el)
    return len(to_remove)


def apply_to_deck(deck_info, captions, captioned_dir, audit_dir, style, opts):
    deck = deck_info['deck']
    src = deck_info['deck_path']
    src_base = os.path.basename(src)

    dst_name = f"{deck}_captioned.pptx" if not deck.endswith('_captioned') else f"{deck}.pptx"
    dst = os.path.join(captioned_dir, dst_name)
    if src_base.endswith('_captioned.pptx'):
        print(f"  WARN: input {src_base} already ends in _captioned; the output is {dst_name}")
    if os.path.abspath(src) == os.path.abspath(dst):
        raise ValueError(f"the source deck {src_base} is this work folder's own output; "
                         f"copy it somewhere else first")

    # v0.5.0: refuse to caption a deck that already carries captioner shapes unless asked to
    # replace them. Checked BEFORE anything is copied or written, so a refused deck leaves no output.
    if not opts['update_existing']:
        n_prior = count_captioner_shapes(Presentation(src))
        if n_prior:
            raise AlreadyCaptionedError(
                f"{src_base} already holds {n_prior} captioner caption shape(s); a re-run would "
                f"duplicate them. Pass --update-existing to replace them, or run on the original, "
                f"uncaptioned deck.")

    # v0.6.0: never silently overwrite an output someone changed after captioner wrote it.
    if not opts['dry_run']:
        kept = guard_edited_output(dst, audit_dir, deck, opts.get('overwrite_output', False))
        if kept:
            print(f"  NOTE: {dst_name} had changed since captioner wrote it; your version is "
                  f"kept at {os.path.basename(kept)} (--overwrite-output)")

    # v0.3 alt-text: prior descr-audit oracle (hash -> last captioner-written
    # descr). Loaded BEFORE this run overwrites the descr audit, so a value
    # that no longer matches reads as a human hand-edit (preserved).
    descr_oracle = (load_descr_oracle(audit_dir, deck)
                    if opts['write_descr'] else {})
    # v0.6.1: what the SOURCE had at the last run, so an unchanged source on a re-run
    # in the same folder is not mistaken for a hand edit (see effective_oracle).
    descr_priors = (load_descr_priors(audit_dir, deck)
                    if opts['write_descr'] else {})
    descr_rows = []
    _run_ts = datetime.datetime.now().isoformat(timespec='seconds')

    if opts['dry_run']:
        # Don't copy; we'll only inspect
        prs = Presentation(src)
    else:
        shutil.copy(src, dst)
        prs = Presentation(dst)

    slide_w = prs.slide_width
    slide_h = prs.slide_height
    audit_rows = []
    n_caption_shapes_removed = 0
    spell_rows = []
    spell_seen = set()
    qc_rows = []
    qc_seen = set()
    sp_engine, sp_wl = opts.get('_sp'), opts.get('_wl', set())

    # v0.2.5: repeated-background detection. An image whose identical hash
    # appears as a structural picture on >= bg_repeat_threshold distinct slides
    # is template/background chrome (e.g. a slide-wide brick-wall texture). Per-
    # image vision sometimes mislabels these as informative; captioning the same
    # background on every slide is clutter, not accessibility. For such hashes we
    # override a NON-decorative caption to a decorative skip. Hashes the vision
    # pass already marked [decorative] are left untouched (it got those right).
    _bg_thr = opts.get('bg_repeat_threshold', 4)
    _hash_slides = {}
    for _p in deck_info.get('pictures', []):
        _hash_slides.setdefault(_p.get('image_hash'), set()).add(_p.get('slide'))
    bg_hashes = {h for h, sl in _hash_slides.items()
                 if h and _bg_thr and len(sl) >= _bg_thr}

    for s_idx, slide in enumerate(prs.slides, 1):
        # v0.2.1: per-slide placement geometry (shared by SmartArt-icon and
        # main caption paths). Must be defined BEFORE the SmartArt loop so
        # icon captions inherit the same footer clearance + obstacle list.
        footer_limit = _g_slide_footer_top(slide, slide_h)
        effective_footer_limit = footer_limit - FOOTER_CLEARANCE_EMU
        # v0.2.3: EVERY non-empty text frame is a hard obstacle (title, body,
        # AND plain text boxes / auto-shapes — the question/answer/label text the
        # v0.2.2 model was blind to). A caption must never cover any of these.
        text_rects = _g_text_rects(slide)
        # v0.2.2: collect every picture's full (L,T,R,B) rect so a caption
        # for picture-N never lands inside picture-M on the same slide. The
        # caption's own picture is filtered out at use-time so it can still be
        # placed adjacent to its own picture. (Upgraded from y-band to 2D so a
        # caption beside a picture isn't falsely blocked.)
        all_pic_rects: list[tuple[int, int, int, int, str]] = []  # (L,T,R,B,pic_id)
        for _pic_scan in iter_slide_pics(slide):
            _o_left = _pic_scan.get('off_x')
            _o_top = _pic_scan.get('off_y')
            _o_w   = _pic_scan.get('ext_cx')
            _o_h   = _pic_scan.get('ext_cy')
            if None in (_o_left, _o_top, _o_w, _o_h):
                continue
            # v0.2.5: a repeated-background image (see bg_hashes) is NOT a
            # placement obstacle. A full-bleed background texture covers the whole
            # slide, so leaving it in the obstacle set makes every candidate look
            # ">50% inside a picture" and forces flagged-no-slot for the REAL
            # photos on that slide. We don't caption the background, and a caption
            # card sitting over it is fine — so exclude it from obstacles. Real
            # pictures, titles, body text and footers still block captions.
            _rid = _pic_scan.get('rid')
            if _rid is not None and bg_hashes:
                try:
                    if hashlib.sha256(resolve_blob(slide, _rid)).hexdigest()[:12] in bg_hashes:
                        continue
                except Exception:
                    pass
            all_pic_rects.append((int(_o_left), int(_o_top),
                                  int(_o_left) + int(_o_w), int(_o_top) + int(_o_h),
                                  _pic_scan.get('pic_id', '')))
        # Per-slide accumulator for Fix-E (caption-caption overlap avoidance).
        # Stores full (L,T,R,B) rects so clear_all_obstacles_2d reads them
        # correctly (v0.2.1 stored (l,t,w,h), which the (L,T,R,B) obstacle test
        # silently misread as a degenerate band — disabling cap-cap avoidance).
        # MUST reset here, at the top of each slide loop — not before, not inside pic loop.
        placed_caps: list[tuple[int, int, int, int]] = []
        if opts['spellcheck'] or opts['dateqc']:
            for body_text in iter_slide_body_text(slide.shapes):
                if opts['spellcheck']:
                    spell_scan(body_text, 'slide-text', s_idx, sp_engine, sp_wl,
                               spell_seen, spell_rows)
                if opts['dateqc']:
                    qc_scan(body_text, 'slide-text', s_idx, qc_seen, qc_rows)
        # Idempotency: if --update-existing AND not dry-run, strip any prior captioner shapes
        # on this slide before adding new ones.
        if opts['update_existing'] and not opts['dry_run']:
            n_caption_shapes_removed += remove_previous_caption_shapes(slide)
            n_caption_shapes_removed += remove_previous_smartart_caption_shapes(slide)
            n_caption_shapes_removed += remove_previous_smartart_icon_caption_shapes(slide)

        # SmartArt frames: caption deterministically from extracted text content
        if opts['caption_smartart']:
            for sa_idx, frame in enumerate(iter_smartart_frames(slide)):
                placements = extract_smartart_icon_placements(slide.part, frame)
                # Per-icon caption boxes: short label directly under each icon.
                # Text-only SmartArts (no icons) get NO caption — the visible text is
                # already accessible via the slide's own text layer.
                if placements and not opts['dry_run']:
                    icon_h = 200000  # ~0.22"
                    icon_gap = 20000  # tiny gap below icon
                    for ic_idx, p in enumerate(placements):
                        # v0.2.2: apply Fix-B (footer clearance) + Fix-D (widening)
                        # to the SmartArt-icon caption path so it inherits the same
                        # placement-quality guarantees as the main caption path.
                        # Fix-D FIRST: width determines wrap, which determines the
                        # box's RENDERED height (auto_size grows it). Compute width,
                        # then estimate height, so the footer math below uses the
                        # height the box will actually occupy — not the nominal
                        # 200k (a long label wrapping to 3 lines near the footer
                        # otherwise grows down past it: a near-footer long-label case).
                        name_text = p['name'] or ''
                        # v0.2.5: icon-proportional sizing. A small icon gets a
                        # smaller caption so the card never dwarfs it. Font scales
                        # 6–8pt with icon width; the width floor, per-char estimate,
                        # per-line height, AND required_caption_width all track the
                        # chosen font so the text still fits and the verify overflow
                        # gate (which reads the real font size) agrees.
                        if p['cx'] < 400000:        # < ~0.44" (tiny icon-strip clip art)
                            ic_font_pt = 5
                        elif p['cx'] < 650000:      # < ~0.71"
                            ic_font_pt = 6
                        elif p['cx'] < 900000:      # < ~0.98"
                            ic_font_pt = 7
                        else:
                            ic_font_pt = 8
                        _emu_per_char = max(1, int(EMU_PER_CHAR_DEFAULT * ic_font_pt / 8))
                        # Small floor only — the box should hug the icon/text, not a
                        # fixed minimum. required_caption_width (longest word) below
                        # widens it whenever the text actually needs more, so a short
                        # label like "new" gets a tight box instead of 0.33".
                        _w_floor = int(150000 * ic_font_pt / 8)
                        ic_width = p['cx'] if p['cx'] >= _w_floor else _w_floor
                        chars_per_line = max(6, ic_width // _emu_per_char)
                        if name_text and len(name_text) > 2 * chars_per_line:
                            # 2-line target. Floor scales with the icon (the full
                            # MIN_CAPTION_WIDTH_EMU floor is for body captions and
                            # would give a tiny icon a huge card).
                            needed = max(_w_floor,
                                         (len(name_text) // 2 + 1) * _emu_per_char)
                            ic_width = min(slide_w - p['x'], needed)
                        # v0.2.4: a single WORD cannot wrap, so the box must be at
                        # least as wide as the longest word (the slide-8 "workflow"
                        # / "electrician" overflow). Widen + RE-CENTER on the icon.
                        _need_w = required_caption_width(name_text, is_icon=True, font_pt=ic_font_pt)
                        if _need_w > ic_width:
                            ic_width = min(slide_w, _need_w)
                        # v0.2.5: cap the box so a tiny icon never gets an oversized
                        # card — at most ~3× the icon width (min ~0.5"), but never
                        # narrower than the longest word (auto_size grows height to
                        # wrap a multi-word label instead of ballooning the width).
                        # ~3x icon width keeps multi-word labels short enough that
                        # they don't wrap tall and collide on dense, near-footer icon
                        # strips (a dense near-footer icon-caption case). The 5pt font
                        # above is what makes the card smaller; over-narrowing width
                        # just trades width for height and reintroduces overlaps.
                        _w_cap = max(_need_w, min(ic_width, max(p['cx'] * 3, 460000)))
                        ic_width = _w_cap
                        _icon_cx = p['x'] + p['cx'] // 2
                        ic_left = max(0, min(_icon_cx - ic_width // 2, slide_w - ic_width))
                        # Estimate rendered height from wrap (≈160k EMU/line at 8pt,
                        # scaled by font + box margins); never less than a scaled
                        # nominal floor.
                        eff_cpl = max(6, ic_width // _emu_per_char)
                        est_lines = max(1, (len(name_text) + eff_cpl - 1) // eff_cpl)
                        # Tight height: hug the wrapped text (~1.25x line spacing per
                        # line + small top/bottom margins) so the card never extends
                        # below the text. auto_size (SHAPE_TO_FIT_TEXT) also re-fits
                        # in PowerPoint; this keeps the STORED height correct too.
                        _line_emu = int(ic_font_pt * 1.25 * 12700)
                        ic_h = est_lines * _line_emu + 12000  # +2x 6000 EMU margins
                        # Try below the icon first; if that would intrude the footer
                        # clearance band, try above; clamp on-slide as last resort.
                        below_ic_top = p['y'] + p['cy'] + icon_gap
                        above_ic_top = max(0, p['y'] - icon_gap - ic_h)
                        if below_ic_top + ic_h <= effective_footer_limit:
                            ic_top = below_ic_top
                        elif above_ic_top + ic_h <= p['y']:  # fits above icon
                            ic_top = above_ic_top
                        else:
                            ic_top = max(0, effective_footer_limit - ic_h)
                        # v0.2.2: guarantee footer safety regardless of branch.
                        # An icon that itself sits in/below the footer band (a
                        # SmartArt overflowing into the footer zone — a footer-
                        # overflowing icon case) would otherwise push its 'above'
                        # caption into the band. Clamp the bottom to the limit.
                        ic_top = min(ic_top, max(0, effective_footer_limit - ic_h))
                        # v0.2.2 Fix-E for SmartArt icons: nudge the icon caption
                        # DOWN past any already-placed caption it would overlap
                        # (the v0.2.1 path placed every icon caption blindly,
                        # producing stacks of 6+ overlapping boxes on icon-heavy
                        # SmartArts). Cap the nudges so we never push past footer.
                        ic_rect = (ic_left, ic_top, ic_left + ic_width, ic_top + ic_h)
                        _tries = 0
                        while (_tries < 8
                               and not clear_all_obstacles_2d(ic_rect, placed_caps, vfrac=0.02)
                               and (ic_top + ic_h + icon_gap + ic_h)
                                   <= effective_footer_limit):
                            ic_top = ic_top + ic_h + icon_gap
                            ic_rect = (ic_left, ic_top, ic_left + ic_width, ic_top + ic_h)
                            _tries += 1
                        # If it STILL overlaps another caption and can't move clear
                        # (e.g. a 6-icon strip whose last icon sits in the footer
                        # zone, so its caption is clamped up into its neighbour —
                        # a dense near-footer icon-caption case), SKIP rather than ship
                        # an overlap. Parity with the main-caption no-slot policy.
                        if not clear_all_obstacles_2d(ic_rect, placed_caps, vfrac=0.02):
                            audit_rows.append({
                                'slide': s_idx, 'pic_id': '',
                                'image_hash': f'smartart_{sa_idx}_icon_{ic_idx}',
                                'caption': p['name'], 'char_len': len(p['name']),
                                'in_group_depth': 0, 'action': 'flagged-no-slot',
                            })
                            continue
                        # Track this icon caption as an obstacle (full L,T,R,B
                        # rect) for subsequent icon + main-caption placements.
                        placed_caps.append((ic_left, ic_top, ic_left + ic_width, ic_top + ic_h))
                        itb = slide.shapes.add_textbox(ic_left, ic_top, ic_width, ic_h)
                        try:
                            itb._element.nvSpPr.cNvPr.set('name', f"{SMARTART_ICON_SHAPE_NAME_PREFIX}{sa_idx}_{ic_idx}")
                        except Exception:
                            pass
                        if style['bg_color']:
                            itb.fill.solid()
                            itb.fill.fore_color.rgb = RGBColor.from_string(style['bg_color'])
                        if style['border_color']:
                            itb.line.color.rgb = RGBColor.from_string(style['border_color'])
                            itb.line.width = Emu(6350)
                        itf = itb.text_frame
                        itf.word_wrap = True
                        # Auto-grow vertical to fit wrapped text (icons can be narrow)
                        itf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
                        itf.margin_left = Emu(20000); itf.margin_right = Emu(20000)
                        itf.margin_top = Emu(6000); itf.margin_bottom = Emu(6000)
                        ip = itf.paragraphs[0]
                        ip.alignment = PP_ALIGN.CENTER
                        irun = ip.add_run()
                        irun.text = p['name']
                        irun.font.size = Pt(ic_font_pt)
                        irun.font.italic = style['italic']
                        irun.font.name = style['font_name']
                        irun.font.color.rgb = RGBColor.from_string(style['font_color'])
                        audit_rows.append({
                            'slide': s_idx, 'pic_id': '', 'image_hash': f'smartart_{sa_idx}_icon_{ic_idx}',
                            'caption': p['name'], 'char_len': len(p['name']), 'in_group_depth': 0,
                            'action': 'added-smartart-icon',
                        })
                # Note: SmartArts with NO icons (text-only diagrams) get NO caption.
                # The visible text already lives in the slide's accessible text layer.
                if not placements:
                    audit_rows.append({
                        'slide': s_idx, 'pic_id': '', 'image_hash': f'smartart_{sa_idx}',
                        'caption': '', 'char_len': 0, 'in_group_depth': 0,
                        'action': 'skipped-smartart-text-only',
                    })

        # (per-slide geometry init moved above the SmartArt loop)
        # v0.3 alt-text: live-tree cNvPr list, positionally aligned with
        # iter_slide_pics (spike-1 verified: pic['el'] is DETACHED — a descr
        # write through it silently no-ops, so writes go through these).
        _live_cnvprs = iter_live_pic_cnvprs(slide) if opts['write_descr'] else []
        for _pic_i, pic in enumerate(iter_slide_pics(slide)):
            depth = pic['depth']
            pic_id = pic['pic_id']
            if pic['rid'] is None:
                # Linked/external pic (r:link, no r:embed) or malformed blip:
                # cannot hash bytes -> skip + structured audit row (parity
                # with extract_images.py, which also skips + logs these).
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': '',
                    'caption': '', 'char_len': 0, 'in_group_depth': depth,
                    'action': 'skipped-linked-no-embed',
                })
                continue
            try:
                blob = resolve_blob(slide, pic['rid'])
                ext = guess_ext(slide.part.related_part(pic['rid']))
            except Exception:
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': '',
                    'caption': '', 'char_len': 0, 'in_group_depth': depth,
                    'action': 'skipped-image-extract-failed',
                })
                continue
            h = hashlib.sha256(blob).hexdigest()[:12]
            key = f"{deck}/{h}.{ext}"
            caption = captions.get(key)

            # === v0.3 alt-text (OOXML descr) — independent of visible-caption
            # placement; handled BEFORE the decorative/background/no-caption
            # skips so full-bleed / no-slot pictures still get descr. ===
            if opts['write_descr']:
                _live = _live_cnvprs[_pic_i] if _pic_i < len(_live_cnvprs) else None
                if (_live is None or _live[1] is None
                        or _live[2] != pic['pic_id']):
                    # Positional pairing failed the pic_id cross-check: refuse
                    # to write a guess (spike-1 discipline — fail loudly).
                    _d_act, _d_val, _cur = 'descr-skipped-resolve-failed', None, ''
                else:
                    _cur = get_descr(_live[1])
                    _marked = is_decorative_marked(_live[1])
                    # Decorative signals for alt-text: the vision caption says
                    # [decorative], OR the picture already carries PowerPoint's
                    # decorative mark (the instructor's own judgment). Appearing on
                    # many slides is NOT a signal here (v0.6.0): that rule is about
                    # visual clutter, and a diagram reused on every slide still
                    # needs alt-text for a screen-reader user.
                    _dec_sig = ((caption is not None and caption.strip().lower()
                                 in ('[decorative]', 'decorative', ''))
                                or _marked)
                    _alt = (derive_alt_text(caption)
                            if (caption and not _dec_sig) else None)
                    _d_act, _d_val = decide_descr(
                        _cur, effective_oracle(_cur, descr_oracle.get(h), descr_priors.get(h)),
                        _dec_sig, _alt, _marked,
                        replace_autogen=opts['replace_autogen_descr'],
                        force_overwrite_edits=opts.get('force_overwrite_edits',
                                                       False))
                    if not opts['dry_run']:
                        apply_decision(_live[1], _d_val)
                descr_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                    'prior_descr': _cur,
                    'new_descr': ('' if _d_val in (None, DECORATIVE_MARK)
                                  else _d_val),
                    'action': (f'dry-run-would-{_d_act}' if opts['dry_run']
                               else _d_act),
                    'run_timestamp': _run_ts,
                })
                if opts['descr_only']:
                    # Alt-text-only mode: no visible caption. Record that, so verify.py
                    # does not count this picture as a missing caption (v0.6.0).
                    audit_rows.append({
                        'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                        'caption': caption or '', 'char_len': 0,
                        'in_group_depth': depth, 'action': 'skipped-descr-only',
                    })
                    continue
            # === end v0.3 alt-text block ===

            if caption is None:
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                    'caption': '', 'char_len': 0, 'in_group_depth': depth,
                    'action': 'skipped-no-caption',
                })
                continue
            if caption.strip().lower() in ('[decorative]', 'decorative', ''):
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                    'caption': '[decorative]', 'char_len': 0, 'in_group_depth': depth,
                    'action': 'skipped-decorative',
                })
                continue
            if h in bg_hashes:
                # Repeated template/background image (e.g. a slide-wide texture
                # on every slide). Vision gave it a caption, but captioning the
                # same background N times is clutter — skip as decorative.
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                    'caption': '[repeated-background]', 'char_len': 0,
                    'in_group_depth': depth,
                    'action': 'skipped-decorative-background',
                })
                continue

            if opts['spellcheck']:
                spell_scan(caption, 'caption', s_idx, sp_engine, sp_wl,
                           spell_seen, spell_rows)
            if opts['dateqc']:
                qc_scan(caption, 'caption', s_idx, qc_seen, qc_rows)

            # Compute placement. Raw <a:off>/<a:ext> EMU — proven byte-identical
            # to the old python-pptx pic.left/.top/.width/.height for every deck
            # pic in this corpus (incl. group-nested), so caption cards do not
            # move. Defensive 0 default if a pic somehow lacks an xfrm (the
            # off-slide fallback-placement logic below then handles it).
            p_left = pic['off_x']
            p_top = pic['off_y']
            p_width = pic['ext_cx']
            p_height = pic['ext_cy']
            # Placeholder-hosted picture: geometry inherited from the layout.
            # Resolve it via the python-pptx placeholder, else the caption
            # lands off-page at (0, 50000) (the 2026-05-18 slide-3 bug).
            if (None in (p_left, p_top, p_width, p_height)
                    and pic.get('is_placeholder') and pic.get('ph_idx') is not None):
                g = resolve_ph_geometry(slide, pic['ph_idx'])
                if g is not None:
                    p_left, p_top, p_width, p_height = g
            # Last-resort: center a default box on the slide rather than the
            # old degenerate top-left stub.
            if None in (p_left, p_top, p_width, p_height):
                p_width = p_width or min(4000000, slide_w)
                p_height = p_height or 0
                p_left = p_left if p_left is not None else (slide_w - p_width) // 2
                p_top = p_top if p_top is not None else int(slide_h * 0.55)

            gap = opts['gap_emu']
            # --- Width (Fix-D): default = picture width, widen if the caption
            # wouldn't fit in ≤2 lines at that width. Never truncate. ---
            c_left = max(0, min(p_left, slide_w - 500000))
            base_width = min(p_width, slide_w - c_left)
            if base_width < 500000:
                base_width = min(500000, slide_w)
            est_chars_per_line_at_base = max(10, base_width // EMU_PER_CHAR_DEFAULT)
            if len(caption) > 2 * est_chars_per_line_at_base:
                needed = max(MIN_CAPTION_WIDTH_EMU,
                             (len(caption) // 2 + 1) * EMU_PER_CHAR_DEFAULT)
                c_width = min(slide_w - c_left, needed)
            else:
                c_width = base_width
            # v0.2.4: a single WORD cannot wrap — the box must be at least as wide
            # as the longest word or it overflows horizontally (the slide-8 defect).
            _need_w = required_caption_width(caption, is_icon=False)
            if _need_w > c_width:
                c_width = min(slide_w, _need_w)
            if c_left + c_width > slide_w:
                c_left = max(0, slide_w - c_width)

            # --- Rendered height estimate (v0.2.3). The caption box auto-sizes,
            # so a 2-line caption occupies MORE than the nominal height. Use the
            # estimate for every placement/overlap decision so a grown box never
            # spills onto a neighbor (the slide-8 "label falls onto next" defect). ---
            c_height = estimate_caption_height(caption, c_width,
                                               nominal_emu=opts['height_emu'])

            # --- Obstacles (v0.2.3). HARD obstacles a caption must NEVER cover:
            # every text frame on the slide (title, body, AND plain text boxes /
            # auto-shapes — the v0.2.2 model only saw placeholders) plus every
            # OTHER picture. The caption's own picture is NOT a hard obstacle: a
            # clean slot sits just outside it, and its bottom strip is an allowed
            # last-resort band (covering a little image beats covering text). ---
            # Exclude ONLY the caption's own picture from the obstacle set —
            # matched by GEOMETRY, not pic_id. iter_slide_pics assigns the same
            # pic_id (often 0) to multiple pictures on a slide, so a pic_id match
            # wrongly drops a DIFFERENT picture from the obstacles and lets the
            # caption land on it (a two-equation / stacked-figure case). Geometry is
            # unique per visible picture; if two pictures truly coincide, excluding
            # both is harmless (they occupy the same space).
            own_pic = (p_left, p_top, p_left + p_width, p_top + p_height)
            other_pics = [(_l, _t, _r, _b) for _l, _t, _r, _b, _pid in all_pic_rects
                          if (_l, _t, _r, _b) != own_pic]
            # Two tolerances: a caption must BARELY touch text, let alone cover it
            # (TEXT_VFRAC, near-zero) — but a small overlap with a picture's edge is
            # visually fine (PIC_VFRAC). Clean candidates avoid even the own picture;
            # the band (with_own_pic=False) deliberately sits in its own picture.
            TEXT_VFRAC = 0.03
            PIC_VFRAC = 0.15
            CAP_VFRAC = 0.02

            def _clears2(left, top, width, height, with_own_pic=True):
                rect = (left, top, left + width, top + height)
                pics = other_pics + ([own_pic] if with_own_pic else [])
                return (clear_all_obstacles_2d(rect, text_rects, vfrac=TEXT_VFRAC)
                        and clear_all_obstacles_2d(rect, pics, vfrac=PIC_VFRAC)
                        and clear_all_obstacles_2d(rect, placed_caps, vfrac=CAP_VFRAC))

            def _h_for(w):
                return estimate_caption_height(caption, w, nominal_emu=opts['height_emu'])

            # --- Clean external candidates: below -> above -> RIGHT-of-pic ->
            # LEFT-of-pic. v0.2.4 adds the side candidates so a structural picture
            # (numbered chevron / icon) gets a caption BESIDE it instead of a band
            # burying its content. Each is (action, left, top, width). ---
            below_top = p_top + p_height + gap
            above_top = p_top - gap - c_height
            _vc = p_top + max(0, (p_height - c_height) // 2)   # vert-center for side boxes
            pick = None  # (action, left, top, width, height)
            # 1. Below the picture (external, cleanest — no image overlap at all).
            if (below_top + c_height <= effective_footer_limit
                    and _clears2(c_left, below_top, c_width, _h_for(c_width))):
                pick = ('added', c_left, below_top, c_width, _h_for(c_width))
            # 2. Small bottom-of-picture band — PREFERRED over above/beside so the
            #    caption stays WITH its own photo (at its bottom) instead of drifting
            #    up into the title/body text region (the slide-26 case). The band is
            #    small (BAND_FONT_PT). Skipped for a small/thin/structural picture
            #    where a band would bury its content (it then falls to above/beside).
            if pick is None:
                band_w = min(c_width, p_width) if (p_width and p_width >= 500000) else c_width
                _band_cw = max(1, int(BAND_FONT_PT * 0.5 * 12700))      # 0.5em/char
                _band_cpl = max(6, band_w // _band_cw)
                _band_lines = max(1, (len(caption) + _band_cpl - 1) // _band_cpl)
                band_h = int(_band_lines * BAND_FONT_PT * 1.3 * 12700) + 24000
                band_left = max(0, min(p_left, slide_w - band_w))
                band_top = max(0, min(p_top + p_height - band_h,
                                      effective_footer_limit - band_h))
                band_rect = (band_left, band_top, band_left + band_w, band_top + band_h)
                if (band_left + band_w <= slide_w
                        and not band_covers_structural_picture(band_rect, own_pic)
                        and _clears2(band_left, band_top, band_w, band_h, with_own_pic=False)):
                    pick = ('inside-bottom', band_left, band_top, band_w, band_h)
            # 3. Above / beside the picture — last resort before skipping.
            if pick is None:
                cands = []
                if above_top >= 0:
                    cands.append(('fallback-above', c_left, above_top, c_width))
                _r_left = p_left + p_width + gap
                _r_w = min(c_width, slide_w - _r_left)
                if _r_w >= 500000:
                    cands.append(('side-right', _r_left, _vc, _r_w))
                _l_w = min(c_width, p_left - gap)
                if _l_w >= 500000:
                    cands.append(('side-left', max(0, p_left - gap - _l_w), _vc, _l_w))
                for action_name, left, top, w in cands:
                    if _clears2(left, top, w, _h_for(w)):
                        pick = (action_name, left, top, w, _h_for(w)); break
                if pick is None:
                    # Horizontal nudge of the above candidate.
                    for action_name, left, top, w in cands:
                        if action_name != 'fallback-above':
                            continue
                        for step in (w + gap, (w + gap) // 2 + gap):
                            alt = left + step
                            if alt + w <= slide_w and _clears2(alt, top, w, _h_for(w)):
                                pick = (action_name, alt, top, w, _h_for(w)); break
                        if pick is not None:
                            break
            if pick is None:
                # Truly no slot that avoids text — SKIP + flag (never cover text).
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                    'caption': caption, 'char_len': len(caption),
                    'in_group_depth': depth,
                    'action': f'{"dry-run-would-" if opts["dry_run"] else ""}'
                              f'flagged-no-slot',
                })
                continue
            action, c_left, c_top, c_width, c_height = pick
            is_band = (action == 'inside-bottom')

            # Final hard clamp — fully on-slide, footer-safe (band keeps its top
            # so it stays bottom-aligned to the picture).
            c_top = max(0, min(c_top, slide_h - c_height))
            if c_top + c_height > slide_h:
                c_height = max(MIN_CAPTION_HEIGHT, slide_h - c_top)
            if not is_band and c_top + c_height > effective_footer_limit:
                c_height = max(MIN_CAPTION_HEIGHT, effective_footer_limit - c_top)

            # === v0.2.4 PRE-WRITE INVARIANT — the standing guarantee ===
            # Re-verify the FINAL clamped caption rect against EVERY defect class
            # right before writing it. If any upstream step (the clamp, the height
            # estimate, a new/unseen layout, group-nested coordinate drift) produced
            # a defect, REFUSE to place the caption — skip + flag — rather than ship
            # it. A placement defect is therefore impossible to WRITE by construction;
            # verify.py is defense-in-depth, not the only line.
            _final = (c_left, c_top, c_left + c_width, c_top + c_height)
            _viol = None
            if not (c_left >= 0 and c_top >= 0
                    and c_left + c_width <= slide_w and c_top + c_height <= slide_h):
                _viol = 'off-slide'
            elif c_top + c_height > effective_footer_limit + 1:
                _viol = 'footer'
            elif not clear_all_obstacles_2d(_final, text_rects, vfrac=TEXT_VFRAC):
                _viol = 'text-overlap'
            elif not clear_all_obstacles_2d(_final, placed_caps, vfrac=CAP_VFRAC):
                _viol = 'caption-overlap'
            elif caption_overflows(caption, c_width, is_icon=False):
                _viol = 'overflow'
            else:
                _fa = max(1, c_width * c_height)
                _pics_to_check = other_pics if is_band else (other_pics + [own_pic])
                for _pl, _pt, _pr, _pb in _pics_to_check:
                    _ix = max(0, min(c_left + c_width, _pr) - max(c_left, _pl))
                    _iy = max(0, min(c_top + c_height, _pb) - max(c_top, _pt))
                    if (_ix * _iy) / _fa > 0.50:
                        _viol = 'inside-picture'
                        break
            if _viol is None:
                # v0.6.0: then the SAME gate verify.py runs (_geometry.caption_gate_defects),
                # at the font size actually written, so a caption written here always
                # passes verify.py. The checks above are stricter placement tolerances.
                _gate = caption_gate_defects(
                    _final, (CAPTION_BAND_NAME_PREFIX if is_band else CAPTION_SHAPE_NAME_PREFIX) + h,
                    caption, BAND_FONT_PT if is_band else style['font_size'],
                    text_rects, footer_limit, other_pics + [own_pic], placed_caps,
                    slide_w, slide_h)
                if _gate:
                    _viol = PATTERN_NAMES[_gate[0]]
            if _viol is not None:
                cov = visible_coverage(p_left, p_top, p_width, p_height, slide_w, slide_h)
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                    'caption': caption, 'char_len': len(caption),
                    'in_group_depth': depth,
                    'action': f'{"dry-run-would-" if opts["dry_run"] else ""}'
                              f'flagged-self-check-{_viol}',
                    'visible_coverage': round(cov, 3),
                })
                continue  # PRE-WRITE INVARIANT: never write a defective caption
            # === end invariant ===

            # Register this caption (full L,T,R,B rect, at its ESTIMATED grown
            # size) as an obstacle for subsequent pictures on the same slide.
            placed_caps.append((c_left, c_top, c_left + c_width, c_top + c_height))

            if opts['dry_run']:
                audit_rows.append({
                    'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                    'caption': caption, 'char_len': len(caption), 'in_group_depth': depth,
                    'action': f'dry-run-would-{action}',
                })
                continue

            # Add the text box
            tb = slide.shapes.add_textbox(c_left, c_top, c_width, c_height)
            # Idempotency: tag the shape name with our prefix + image hash. Band
            # captions get the band prefix so the audit/verify in-picture checks
            # know their own-picture overlap is intentional (not a defect).
            name_prefix = CAPTION_BAND_NAME_PREFIX if is_band else CAPTION_SHAPE_NAME_PREFIX
            try:
                tb._element.nvSpPr.cNvPr.set('name', f"{name_prefix}{h}")
            except Exception:
                pass  # if naming fails, the caption still renders correctly

            # Solid background fill — ensures caption is readable on dark slide backgrounds
            if style['bg_color']:
                tb.fill.solid()
                tb.fill.fore_color.rgb = RGBColor.from_string(style['bg_color'])
            # Thin border so the caption "card" reads cleanly on any background
            if style['border_color']:
                tb.line.color.rgb = RGBColor.from_string(style['border_color'])
                tb.line.width = Emu(6350)  # 0.5pt

            tf = tb.text_frame
            tf.word_wrap = True
            tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
            _m, _mv = (12000, 6000) if is_band else (50000, 20000)
            tf.margin_left = Emu(_m); tf.margin_right = Emu(_m)
            tf.margin_top = Emu(_mv); tf.margin_bottom = Emu(_mv)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = caption
            run.font.size = Pt(BAND_FONT_PT if is_band else style['font_size'])
            run.font.italic = style['italic']
            run.font.name = style['font_name']
            run.font.color.rgb = RGBColor.from_string(style['font_color'])

            audit_rows.append({
                'slide': s_idx, 'pic_id': pic_id, 'image_hash': h,
                'caption': caption, 'char_len': len(caption), 'in_group_depth': depth,
                'action': action,
            })

    if not opts['dry_run']:
        prs.save(dst)
        record_written_sha(audit_dir, deck, dst)   # v0.6.0: lets the next run see an edit
    if opts['write_descr']:
        # Own CSV (never merged into the visible-caption audit): the record of what
        # captioner wrote, read by the next run and by verify.py. Dry-run writes its own file.
        write_descr_audit(audit_dir, deck, descr_rows, dry_run=opts['dry_run'])
    if audit_rows:
        # Dry-run writes its OWN file so it can never clobber a prior real apply audit.
        audit_name = f"{deck}_audit_dryrun.csv" if opts['dry_run'] else f"{deck}_audit.csv"
        csv_path = os.path.join(audit_dir, audit_name)
        # Union of keys across all rows: some row types carry extra fields.
        all_keys = []
        seen_keys = set()
        for r in audit_rows:
            for k in r.keys():
                if k not in seen_keys:
                    seen_keys.add(k); all_keys.append(k)
        with open(csv_path, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=all_keys, extrasaction='ignore')
            w.writeheader()
            for r in audit_rows:
                w.writerow(r)

    # QC artifacts go to their OWN directory, never the caption audit dir.
    qc_dir = opts['qc_dir']
    if opts['spellcheck'] and spell_rows:
        sc_path = os.path.join(qc_dir, f"{deck}_spellcheck.csv")
        with open(sc_path, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=['slide', 'source', 'term',
                                              'suggestion', 'known_bad',
                                              'verify_name', 'context'])
            w.writeheader()
            for r in spell_rows:
                w.writerow(r)
    if opts['dateqc'] and qc_rows:
        qp = os.path.join(qc_dir, f"{deck}_qc.csv")
        with open(qp, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=['slide', 'source', 'kind',
                                              'detail', 'context'])
            w.writeheader()
            for r in qc_rows:
                w.writerow(r)

    return {
        'deck': deck, 'dst': dst if not opts['dry_run'] else None,
        'rows': audit_rows, 'n_caption_shapes_removed': n_caption_shapes_removed,
        'spell_rows': spell_rows, 'qc_rows': qc_rows,
        'descr_rows': descr_rows,
    }


def build_parser():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('work_dir', help='Directory containing manifest.json and captions.json')
    ap.add_argument('--dry-run', action='store_true', help='Compute placements and write audit/<deck>_audit_dryrun.csv; modify no .pptx')
    # Alt-text (the OOXML descr attribute a screen reader reads)
    ap.add_argument('--write-descr', action='store_true', help='Also write alt-text: descr from the same caption (category prefix such as "Photo:" stripped), and PowerPoint\'s decorative mark for [decorative] pictures. Alt-text the deck already has is kept unless --replace-autogen-descr applies.')
    ap.add_argument('--descr-only', action='store_true', help='Alt-text ONLY: implies --write-descr and adds no visible captions. verify.py then checks alt-text coverage instead of captions.')
    ap.add_argument('--replace-autogen-descr', action='store_true', help='With --write-descr/--descr-only: replace existing alt-text that is a bare file name (image.png), ends "Description automatically generated", or starts "A picture containing". Recommended: python-pptx and many tools leave the file name as alt-text, and without this flag it is kept.')
    # Re-runs
    ap.add_argument('--update-existing', action='store_true', help='Run on a source deck that already holds captioner captions: remove them and add the new set. Without it such a deck is refused (exit 4) so captions are never duplicated.')
    ap.add_argument('--overwrite-output', action='store_true', help='Rebuild captioned_decks/<deck>_captioned.pptx even though it changed after captioner wrote it. A copy of the changed file is kept first. Without it the run is refused (exit 7).')
    ap.add_argument('--force-overwrite-edits', action='store_true', help='Replace alt-text that captioner wrote on an earlier run and someone has since changed (default: keep the change).')
    # Caption look
    ap.add_argument('--font-name', default='Calibri', help='Caption font (default: Calibri)')
    ap.add_argument('--font-size', type=float, default=10.0, help='Caption font size in pt (default: 10)')
    ap.add_argument('--font-color', default='333333', help='Caption hex color, no # (default: 333333)')
    ap.add_argument('--bg-color', default='FFFFFF', help='Caption box fill hex, no # (default: FFFFFF; "" = transparent)')
    ap.add_argument('--border-color', default='CCCCCC', help='Caption box border hex, no # (default: CCCCCC; "" = none)')
    ap.add_argument('--italic', type=lambda v: v.lower() in ('1', 'true', 'yes', 'y'), default=True, help='Caption italic (default: true)')
    ap.add_argument('--gap-emu', type=int, default=50000, help='EMU between picture and caption (default: 50000, about 0.05 in)')
    ap.add_argument('--height-emu', type=int, default=400000, help='Nominal caption box height in EMU (default: 400000, about 0.44 in)')
    # What gets a visible caption
    ap.add_argument('--no-smartart', action='store_true', help='Do not caption PowerPoint icons inside SmartArt (on by default)')
    ap.add_argument('--bg-repeat-threshold', type=int, default=4, help='An image on >= this many slides is a template background: no visible caption, and not a placement obstacle. Alt-text still follows its caption. Default 4; 0 disables.')
    # Optional checks (off by default since v0.6.0)
    ap.add_argument('--spellcheck', action='store_true', help='Flag suspected misspellings in captions and slide text to qc/<deck>_spellcheck.csv (needs pyspellchecker). Never edits anything.')
    ap.add_argument('--dateqc', action='store_true', help='Flag dates, doubled words and leftover template text to qc/<deck>_qc.csv. Never edits anything.')
    ap.add_argument('--quiet', action='store_true', help='Suppress per-deck progress lines')
    # Accepted for scripts written for v0.5 and earlier; they change nothing now.
    for old in ('--quick', '--no-spellcheck', '--no-dateqc'):
        ap.add_argument(old, action='store_true', help=argparse.SUPPRESS)
    return ap


def main():
    args = build_parser().parse_args()
    do_spell = args.spellcheck
    do_dateqc = args.dateqc

    work = os.path.abspath(args.work_dir)
    manifest_path = os.path.join(work, 'manifest.json')
    if not os.path.exists(manifest_path):
        print(f"ERROR: {manifest_path} not found. Run extract_images.py first.")
        sys.exit(2)
    with open(manifest_path, encoding='utf-8') as f:
        manifest = json.load(f)
    captions_path = os.path.join(work, 'captions.json')
    if not os.path.exists(captions_path):
        print(f"ERROR: {captions_path} not found. Write it after reading the images.")
        sys.exit(2)
    with open(captions_path, encoding='utf-8') as f:
        captions = json.load(f)

    captioned_dir = os.path.join(work, 'captioned_decks')
    audit_dir = os.path.join(work, 'audit')
    qc_dir = os.path.join(work, 'qc')
    os.makedirs(captioned_dir, exist_ok=True)
    os.makedirs(audit_dir, exist_ok=True)
    if do_spell or do_dateqc:
        os.makedirs(qc_dir, exist_ok=True)

    style = {
        'font_name': args.font_name, 'font_size': args.font_size,
        'font_color': args.font_color, 'italic': args.italic,
        'bg_color': args.bg_color, 'border_color': args.border_color,
    }
    sp_engine, sp_wl, sp_status = init_spellcheck(do_spell)
    spellcheck_degraded = do_spell and sp_status == 'unavailable'
    opts = {
        'dry_run': args.dry_run, 'update_existing': args.update_existing,
        'overwrite_output': args.overwrite_output,
        'force_overwrite_edits': args.force_overwrite_edits,
        'gap_emu': args.gap_emu, 'height_emu': args.height_emu,
        'caption_smartart': not args.no_smartart and not args.descr_only,
        'bg_repeat_threshold': args.bg_repeat_threshold,
        'spellcheck': do_spell and sp_status == 'ready',
        'dateqc': do_dateqc, 'qc_dir': qc_dir,
        '_sp': sp_engine, '_wl': sp_wl,
        'write_descr': args.write_descr or args.descr_only,
        'descr_only': args.descr_only,
        'replace_autogen_descr': args.replace_autogen_descr,
    }

    if args.dry_run:
        print("=== DRY RUN: no .pptx will be modified ===")
    if spellcheck_degraded:
        os.makedirs(qc_dir, exist_ok=True)
        with open(os.path.join(qc_dir, 'SPELLCHECK_NOT_RUN.txt'), 'w', encoding='utf-8') as mf:
            mf.write("--spellcheck was asked for, but pyspellchecker is not installed in the "
                     "Python that ran apply_captions.py. Captions were applied; the spell-check "
                     "did not run. Install it (python3 -m pip install pyspellchecker) and re-run.\n")
        print("*** --spellcheck: pyspellchecker is not installed, so the spell-check did NOT run.")
        print("*** Captions are applied. Marker: qc/SPELLCHECK_NOT_RUN.txt (exit code 3)")
    elif opts['spellcheck']:
        print(f"=== spell-check ON (flag-only, whitelist={len(sp_wl)} terms): qc/<deck>_spellcheck.csv ===")
    if opts['dateqc']:
        print("=== date/template QC ON (flag-only): qc/<deck>_qc.csv ===")
    if opts['write_descr']:
        mode_label = ('alt-text ONLY (no visible captions)' if opts['descr_only']
                      else 'visible captions + alt-text')
        print(f"=== alt-text (descr) ON: {mode_label}; existing alt-text kept"
              f"{'; file-name / auto-generated alt-text replaced' if opts['replace_autogen_descr'] else ''}"
              " ===")

    total_removed = total_errored = 0
    total_spell = total_qc = total_verify = 0
    decks_with_errors = []
    decks_refused = []           # already captioned and no --update-existing (exit 4)
    decks_edited = []            # output changed since captioner wrote it (exit 7)
    action_counter = Counter()   # audit actions across all decks
    descr_counter = Counter()    # alt-text actions across all decks
    for i, (deck_name, deck_info) in enumerate(manifest.items(), 1):
        if 'error' in deck_info:
            total_errored += 1
            decks_with_errors.append(deck_name)
            if not args.quiet:
                print(f"[{i}/{len(manifest)}] {deck_name:<35} SKIPPED (extract error: {deck_info['error'][:60]})")
            continue
        try:
            result = apply_to_deck(deck_info, captions, captioned_dir, audit_dir, style, opts)
        except AlreadyCaptionedError as e:
            decks_refused.append(deck_name)
            print(f"[{i}/{len(manifest)}] {deck_name:<35} REFUSED: {e}")
            continue
        except OutputEditedError as e:
            decks_edited.append(deck_name)
            print(f"[{i}/{len(manifest)}] {deck_name:<35} REFUSED: {e}")
            continue
        except Exception as e:
            total_errored += 1
            decks_with_errors.append(deck_name)
            if not args.quiet:
                print(f"[{i}/{len(manifest)}] {deck_name:<35} ERROR: {type(e).__name__}: {str(e)[:120]}")
            continue
        rows = result['rows']
        deck_counter = Counter(r['action'] for r in rows)
        action_counter.update(deck_counter)
        descr_counter.update(r['action'] for r in result.get('descr_rows', []))
        if not args.quiet:
            t = tally_actions(deck_counter)
            verb = 'would place' if args.dry_run else 'placed'
            dst_label = os.path.basename(result['dst']) if result['dst'] else '(dry run, no output)'
            removed_note = (f"  removed-prior:{result['n_caption_shapes_removed']}"
                            if result['n_caption_shapes_removed'] else '')
            print(f"[{i}/{len(manifest)}] {deck_name:<35} {t['placed']:>3}/{len(rows)} {verb}"
                  f"  {t['no_slot']:>2} no-slot{removed_note}  -> {dst_label}")
        total_removed += result['n_caption_shapes_removed']
        sr = result.get('spell_rows', [])
        total_spell += len(sr)
        total_verify += sum(1 for r in sr if r.get('verify_name'))
        total_qc += len(result.get('qc_rows', []))

    t = tally_actions(action_counter)
    print(f"\n{'='*72}")
    print(f"TOTAL: {t['placed']} visible captions {'would be placed (dry run)' if args.dry_run else 'placed'}, "
          f"{t['no_slot']} pictures with no clean slot, {total_errored} deck-level errors")
    if total_removed:
        print(f"Earlier captioner captions removed (--update-existing): {total_removed}")
    if opts['spellcheck']:
        print(f"Spell-check flags (review only, nothing edited): {total_spell}; see {qc_dir}")
        if total_verify:
            print(f"  {total_verify} look like proper nouns: check the spelling at a source "
                  "before suggesting a fix.")
    if opts['dateqc']:
        print(f"Date/template flags (review only): {total_qc}; see {qc_dir}")
    if spellcheck_degraded:
        print("SPELL-CHECK DID NOT RUN: pyspellchecker missing (qc/SPELLCHECK_NOT_RUN.txt).")
    if decks_with_errors:
        print(f"Decks with errors: {decks_with_errors}")
    if not args.dry_run:
        print(f"Captioned decks: {captioned_dir}")
    print(f"Audit CSVs:      {audit_dir}")

    # ---- Coverage report: a real gap (a picture left without a visible caption) is kept
    # apart from decorative and text-only cases, which are not gaps.
    cov_path = os.path.join(work, 'coverage_report.csv')
    with open(cov_path, 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(['category', 'count', 'is_accessibility_gap', 'note'])
        w.writerow(['captions_placed', t['placed'], 'no', 'visible caption added'])
        w.writerow(['no_clean_slot', t['no_slot'], 'YES',
                    'no visible caption: no clean placement (flagged-* rows); needs human review'])
        w.writerow(['decorative', t['decorative'], 'no', 'classified decorative; intentionally uncaptioned'])
        w.writerow(['decorative_background', t['decorative_bg'], 'no',
                    'image on >= bg-repeat-threshold slides; no visible caption'])
        w.writerow(['smartart_text_only', t['text_only_sa'], 'no',
                    'text-only SmartArt; text already in the accessible layer'])
        w.writerow(['descr_only', t['descr_only'], 'no',
                    'alt-text-only run (--descr-only); no visible caption by request'])
        w.writerow(['extract_or_link_error', t['errored'], 'maybe',
                    'image could not be read/hashed, or has no caption in captions.json'])
        for act, cnt in sorted(action_counter.items()):
            w.writerow([f'raw:{act}', cnt, '', ''])
    print(f"Coverage report: {cov_path}")
    print(f"  captions placed: {t['placed']} | no-clean-slot (REAL gap): {t['no_slot']} "
          f"| decorative: {t['decorative']} | repeated-background: {t['decorative_bg']} "
          f"| text-only SmartArt: {t['text_only_sa']}"
          + (f" | alt-text only: {t['descr_only']}" if t['descr_only'] else "")
          + (f" | errors/no caption: {t['errored']}" if t['errored'] else ""))
    if t['no_slot']:
        print(f"  ! {t['no_slot']} pictures have NO visible caption (no clean slot): see the "
              "flagged-* rows in the audit CSV.")
    if opts['write_descr'] and descr_counter:
        # Alt-text sub-states, reported separately: kept alt-text is never counted as authored.
        def _dsum(*acts):
            return sum(cnt for a, cnt in descr_counter.items()
                       if a.replace('dry-run-would-', '') in acts)
        d_auth = _dsum('descr-authored', 'descr-authored-forced',
                       'descr-updated', 'descr-replaced-autogen')
        d_ours = _dsum('descr-unchanged')
        d_pre = _dsum('descr-preserved-pre-existing')
        d_auto = _dsum('descr-preserved-autogen')
        d_edit = _dsum('descr-preserved-hand-edit')
        d_dec = _dsum('descr-decorative-marked', 'descr-decorative-marked-forced',
                      'descr-decorative-replaced-autogen', 'descr-decorative-unchanged')
        d_none = _dsum('descr-skipped-no-caption')
        d_fail = _dsum('descr-skipped-resolve-failed')
        print(f"Alt-text (descr): authored/updated={d_auth} unchanged-ours={d_ours} "
              f"decorative-marked={d_dec} | kept existing={d_pre} kept hand-edit={d_edit} "
              f"| no-caption={d_none}"
              + (f" | RESOLVE-FAILED={d_fail} (pairing refused; inspect)" if d_fail else ""))
        if d_auto:
            print(f"  ! {d_auto} pictures kept alt-text that looks auto-generated (a file name or "
                  "Office's 'Description automatically generated'). A screen reader reads it "
                  "aloud as is. Re-run with --replace-autogen-descr to replace it.")
    if decks_refused:
        print(f"REFUSED (already captioned; pass --update-existing to replace): {decks_refused}")
    if decks_edited:
        print(f"REFUSED (output changed since captioner wrote it; a copy was kept; pass "
              f"--overwrite-output to rebuild): {decks_edited}")
    print(f"{'='*72}")
    if decks_refused:
        sys.exit(EXIT_ALREADY_CAPTIONED)
    if decks_edited:
        sys.exit(EXIT_OUTPUT_EDITED)
    if spellcheck_degraded:
        sys.exit(3)


if __name__ == '__main__':
    main()
