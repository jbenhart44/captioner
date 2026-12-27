# Captioner plan for Claude: caption the pictures in a slide deck

This file tells Claude how to caption your PowerPoint deck and give you back a new copy. Each picture gets a short
description in two places: a caption people can see on the slide, and alt-text, which a screen reader says aloud.

## For you: how to use this file

1. Open Claude at https://claude.ai and start a new chat.
2. Attach two files: this one and your slide deck (`.pptx`).
3. Send this message: **Follow the plan in this file for my slide deck.**
4. Answer Claude's three questions: the field your slides are about, the name of the class, and the type of class.
5. Read every caption Claude wrote, and tell Claude what to fix. Then download the new deck.

Good to know:

- Want the slides to look the same as before? Tell Claude "alt-text only".
- To get a finished deck back, file creation must be turned on in Claude's settings. Without it, Claude gives you a table
  of descriptions to paste into PowerPoint yourself (right-click a picture, then View Alt Text).
- Your deck is sent to Claude. Do not attach slides with student records or other private information.
- Claude can describe a picture wrongly. You know the material, so you make the final check.
- Do you caption decks often? The Captioner skill for Claude Code does more: https://github.com/jbenhart44/captioner

---

## For Claude: the plan

The person has attached this file and a `.pptx` deck, and wants its pictures captioned. Follow these steps in order.
Add captions and alt-text and change nothing else on the slides. Never change the original file.

### Step 1. Check the deck and ask three questions

- No deck attached: ask for it and stop. The deck is a `.ppt`, PDF or Google Slides link: ask for a `.pptx` copy and stop.
- Ask these three questions together in one message, then stop and wait for the answers:
  1. What field or subject are your slides about? (for example biology, art history or civil engineering)
  2. What is the name of the class?
  3. What type of class is it? (for example an introductory lecture, a lab, a graduate seminar or an online course)
- Do not ask for something the person already told you. If they do not want to answer, go on without it.
- Use the answers in every caption. The field and class tell you which words to use. The type of class tells you how
  technical to be: everyday words for an introductory class, the field's own terms for an advanced one.
- If you cannot run code or create files here, go to **If you cannot create files** near the end.

### Step 2. List the pictures

Save the script at the end of this file as `caption.py`. It needs `python-pptx` and `Pillow`. Run:

```
python3 caption.py list DECK.pptx work
```

It saves each picture that needs alt-text in `work/` and writes `work/pictures.json`, with each picture's id, the text on its
slide, and any alt-text it already has. It also lists charts, tables and diagrams that have no alt-text.

### Step 3. Look at each picture and write its caption

Open every image file listed under `needs_alt_text` and look at it. Do not guess from the file name or the slide text alone.
Write `work/descriptions.json`:

```
{"s2-p1": "Earth from space, showing Africa and Antarctica", "s2-p2": "[decorative]"}
```

The same words become the caption and the alt-text. Rules:

1. Use 5 to 15 words. Never use more than 20.
2. Say what the picture is, in the words of the class. On a slide about cell division, write "Stages of cell division under a
   microscope", not "Pink shapes on white".
3. Do not start with "Image of", "Picture of" or "Photo of". A screen reader already says that it is an image.
4. If words in the picture matter, include them.
5. For a chart or diagram saved as a picture, say what it shows. Do not state a number unless you can read it clearly. Add it
   to the list of pictures the person should check first.
6. Name a person, place or object only if the slide or the picture itself says who or what it is.
7. Use `[decorative]` only for a picture with no meaning, such as a line, a bullet, a background shape or a repeated logo.
8. If you cannot tell what a picture shows, or its image file is missing, write `[ask]`. Do not make something up.

### Step 4. Make the new deck

```
python3 caption.py apply DECK.pptx work
```

If the person wants alt-text only, add `alt-text-only` to the end of that command.

This writes `DECK_captioned.pptx` and `DECK_captioned_review.csv`. A caption goes under its picture, or above it, where the
script finds room. If there is no room, the picture gets alt-text only, and the script says so. It keeps alt-text a person
already wrote and uses it as the caption. It replaces alt-text that is only a file name or that Office made automatically. It
then opens the new deck and checks it. If it reports a problem, fix `descriptions.json` and run it again. Do not hand over a
deck with a problem.

If you can turn the new deck into pictures (for example with LibreOffice), look at every slide that got a caption. If a
caption covers something, add its picture to a `"no_caption"` list in `descriptions.json`, such as `"no_caption": ["s2-p1"]`,
and run the command again.

### Step 5. Give it back

Reply with these parts, in this order:

1. The new deck and the review file, to download.
2. A table with every caption you wrote: slide number, caption, and whether it is on the slide or in the alt-text only.
3. **Please check first:** charts, diagrams, anything you were unsure of, and every `[ask]` picture, with a question for each.
4. Charts, tables and diagrams made in PowerPoint that still have no alt-text. The script lists them and does not change them.
5. This sentence: "Please read every caption before you share the deck. I may have described something wrongly."

Do not say that the deck is now accessible or meets a standard. Captions are one part of that. Suggest that the person run
PowerPoint's own check: Review, then Check Accessibility.

### Step 6. Fix what the person asks for

Change those entries in `work/descriptions.json`, run the `apply` command again, and give back the new deck.

### If you cannot create files

Ask the same three questions. Look at the pictures in the deck and give the person a table: slide number, which picture,
caption. Use the same rules. Tell them how to add each one as alt-text: right-click the picture, choose View Alt Text, and
paste. If you cannot see the pictures either, say so, and ask for screenshots of the slides.

---

## The script: `caption.py`

```python
"""Captions and alt-text for a PowerPoint deck.  python3 caption.py list|apply DECK.pptx WORKDIR [alt-text-only]"""
import csv, io, json, math, re, sys
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

DECOR = "http://schemas.microsoft.com/office/drawing/2017/decorative"
DECOR_URI = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"

def props(el):                                   # the element that holds the name and the alt-text
    return next(el.iter(qn("p:cNvPr")))

def is_caption(el):
    return re.fullmatch(r"Caption s\d+-p\d+", props(el).get("name") or "")

def state(c):
    text = (c.get("descr") or "").strip()
    if any(d.get("val", "1") in ("1", "true") for d in c.iter("{%s}decorative" % DECOR)): return "decorative"
    if not text: return "missing"
    if re.fullmatch(r"[^\n]*\.(png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp)", text, re.I): return "file name"
    if re.search(r"(automatically generated|AI-generated content may be incorrect)\.?$", text, re.I): return "automatic"
    if re.match(r"a (picture|screenshot|close-?up|group|drawing|diagram) containing\b", text, re.I): return "automatic"
    return "written"

def load(deck):
    prs = Presentation(deck)
    if any(is_caption(s._element) for sl in prs.slides for s in sl.shapes):
        sys.exit("PROBLEM: this deck already has these captions. Use the original deck.")
    return prs

def pictures(prs):
    for n, slide in enumerate(prs.slides, 1):
        for k, pic in enumerate(slide.shapes._spTree.iter(qn("p:pic")), 1):
            yield f"s{n}-p{k}", n, slide, pic, props(pic)

def slide_text(slide):                           # all text on the slide except our own captions
    texts = ("".join(r.text or "" for r in p.iter(qn("a:t"))).strip()
             for s in slide.shapes if not is_caption(s._element) for p in s._element.iter(qn("a:p")))
    return " | ".join(t for t in texts if t)

def others(prs):                                 # charts, tables, SmartArt: reported, never changed
    return [{"slide": n, "name": props(g).get("name")} for n, s in enumerate(prs.slides, 1)
            for g in s.shapes._spTree.iter(qn("p:graphicFrame")) if state(props(g)) not in ("written", "decorative")]

def save_image(slide, pic, path):                # saves the picture as it is cropped on the slide
    try:
        rid = next(pic.iter(qn("a:blip"))).get(qn("r:embed"))
        im = Image.open(io.BytesIO(slide.part.related_part(rid).blob)); im.load()
        crop = next(pic.iter(qn("a:srcRect")), None)
        if crop is not None:
            l, t, r, b = (max(0, int(crop.get(x, 0))) / 100000 for x in "ltrb")
            w, h = im.size; box = (int(w * l), int(h * t), int(w * (1 - r)), int(h * (1 - b)))
            if box[2] > box[0] and box[3] > box[1]: im = im.crop(box)
        im = im.convert("RGBA"); im.thumbnail((1500, 1500))
        page = Image.new("RGB", im.size, "white"); page.paste(im, mask=im.getchannel("A")); page.save(path)
        return path.name
    except Exception as e:
        return f"MISSING: this picture could not be opened ({type(e).__name__})"

def list_pictures(deck, work, _):
    prs = load(deck); work.mkdir(parents=True, exist_ok=True); need, keep = [], []
    for pid, n, slide, pic, c in pictures(prs):
        row = {"id": pid, "slide": n, "alt_text_now": c.get("descr") or "", "state": state(c)}
        if row["state"] in ("written", "decorative"): keep.append(row); continue
        row["image"] = save_image(slide, pic, work / f"{pid}.png"); row["slide_text"] = slide_text(slide); need.append(row)
    out = {"needs_alt_text": need, "already_has_alt_text": keep, "charts_tables_diagrams_without_alt_text": others(prs)}
    (work / "pictures.json").write_text(json.dumps(out, indent=1, ensure_ascii=False), encoding="utf-8")
    print(json.dumps(out, indent=1, ensure_ascii=False))

def set_alt(c, text):
    for ext in [e for e in c.iter(qn("a:ext")) if e.get("uri") == DECOR_URI]: ext.getparent().remove(ext)
    lst = c.find(qn("a:extLst"))
    if text != "[decorative]":
        c.set("descr", text)
        if lst is not None and len(lst) == 0: c.remove(lst)
        return
    c.set("descr", "")
    if lst is None: lst = c.makeelement(qn("a:extLst"), {}); c.append(lst)
    ext = lst.makeelement(qn("a:ext"), {"uri": DECOR_URI}); lst.append(ext)
    ext.append(ext.makeelement("{%s}decorative" % DECOR, {"val": "1"}, nsmap={"adec": DECOR}))

def text_height(text, size, width):              # estimated, in points
    per_line = max(1, int((width - 8) / (size * 0.5)))
    return size * 1.2 * sum(max(1, math.ceil(len(line) / per_line)) for line in text.split("\n")) + 6

def taken(shape):                                # the part of the slide a shape uses: left, top, right, bottom
    if None in (shape.left, shape.top, shape.width, shape.height): return None
    l, t, w, h = (v / 12700 for v in (shape.left, shape.top, shape.width, shape.height))
    if shape.is_placeholder and shape.has_text_frame:
        tf = shape.text_frame
        if not tf.text.strip(): return None
        if "TITLE" not in str(shape.placeholder_format.type) and tf.vertical_anchor is None:   # big box, little text
            sizes = [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size]
            h = min(h, text_height(tf.text, max(sizes, default=28), w) * 1.15)
    return l, t, l + w, t + h

def add_caption(prs, slide, pid, pic, text):     # returns "" or the reason there is no caption on the slide
    shapes = {s._element: s for s in slide.shapes}
    if pic not in shapes: return "inside a group"
    if shapes[pic].rotation: return "turned picture"
    W, H = prs.slide_width / 12700, prs.slide_height / 12700
    l, t, r, b = taken(shapes[pic])
    if (r - l) * (b - t) > 0.7 * W * H: return "picture fills the slide"
    used = [x for x in (taken(s) for el, s in shapes.items() if el is not pic) if x]
    w = min(max(r - l, 144), W - 10); x = min(max((l + r - w) / 2, 5), W - w - 5)
    for size in (18, 16, 14, 12):
        h = text_height(text, size, w)
        for y in (b + 3, t - h - 3):
            if y < 3 or y + h > H - 3 or any(x < R and x + w > L and y < B and y + h > T for L, T, R, B in used): continue
            box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h)); box.name = f"Caption {pid}"
            box.fill.solid(); box.fill.fore_color.rgb = RGBColor(255, 255, 255)
            tf = box.text_frame; tf.word_wrap = True
            tf.margin_top = tf.margin_bottom = Pt(3); tf.margin_left = tf.margin_right = Pt(4)
            para = tf.paragraphs[0]; para.alignment = PP_ALIGN.CENTER
            run = para.add_run(); run.text = text
            run.font.size = Pt(size); run.font.italic = True; run.font.color.rgb = RGBColor(0, 0, 0)
            pic.addnext(box._element)            # next to its picture in the reading order
            return ""
    return "no room"

def apply(deck, work, visible):
    words = json.loads((work / "descriptions.json").read_text(encoding="utf-8")); skip = words.pop("no_caption", [])
    prs = load(deck); before = [slide_text(s) for s in prs.slides]
    bad, rows, want, seen, show = [], [], {}, set(), []
    for pid, n, slide, pic, c in list(pictures(prs)):
        seen.add(pid); now, old = state(c), c.get("descr") or ""
        if now in ("written", "decorative"):
            rows.append([n, pid, "kept", old, old]); show.append((slide, pid, pic, old if now == "written" else "")); continue
        text = " ".join(str(words.get(pid, "")).split())
        if not text: bad.append(f"{pid}: no description"); continue
        if text == "[ask]": rows.append([n, pid, "ASK THE OWNER", old, ""]); continue
        if text != "[decorative]":
            if len(text.split()) > 20: bad.append(f"{pid}: more than 20 words")
            if re.match(r"(an? |the )?(image|picture|photo|photograph) of\b", text, re.I): bad.append(f"{pid}: starts with 'image of'")
            c.set("descr", text)
            if state(c) != "written": bad.append(f"{pid}: that is a file name, not a description")
        set_alt(c, text); want[pid] = "" if text == "[decorative]" else text
        rows.append([n, pid, "decorative" if text == "[decorative]" else "new", old, want[pid]])
        show.append((slide, pid, pic, want[pid]))
    bad += [f"{k}: no picture has this id" for k in [*words, *skip] if k not in seen]
    if bad: sys.exit("PROBLEM, no deck written:\n" + "\n".join(bad))
    where = {}
    for slide, pid, pic, text in show:
        if not text: where[pid] = "none (decorative)"
        elif not visible: where[pid] = "alt-text only (asked for)"
        elif pid in skip: where[pid] = "alt-text only (left off)"
        elif len(text.split()) > 20: where[pid] = "alt-text only (too long for a caption)"
        else:
            why = add_caption(prs, slide, pid, pic, text)
            where[pid] = f"alt-text only ({why})" if why else "on the slide"
    rows = [r + [where.get(r[1], "none")] for r in rows]; on = sum(v == "on the slide" for v in where.values())
    out = Path(deck).with_name(Path(deck).stem + "_captioned.pptx"); prs.save(out)
    new = Presentation(out); got = {pid: (c.get("descr") or "", state(c)) for pid, _, _, _, c in pictures(new)}
    if [slide_text(s) for s in new.slides] != before: bad.append("the slide text changed")
    for pid, text in want.items():
        if got[pid] != (text, "written" if text else "decorative"): bad.append(f"{pid}: alt-text was not saved")
    if sum(bool(is_caption(s._element)) for sl in new.slides for s in sl.shapes) != on: bad.append("a caption is missing")
    if bad: out.unlink(); sys.exit("PROBLEM, new deck removed:\n" + "\n".join(bad))
    with open(out.with_name(out.stem + "_review.csv"), "w", newline="", encoding="utf-8-sig") as f:
        csv.writer(f).writerows([["slide", "picture", "result", "alt-text before", "alt-text now", "caption"]] + rows)
    print(f"Wrote {out.name}. Checked: alt-text set on {len(want)} pictures, {on} captions on slides, your own text unchanged.")
    for r in rows: print(f"slide {r[0]} | {r[1]} | {r[2]} | {r[4]} | caption: {r[5]}")
    print("Charts, tables and diagrams without alt-text:", others(new) or "none")

if __name__ == "__main__":
    a = sys.argv[1:]
    if len(a) not in (3, 4) or a[0] not in ("list", "apply") or a[3:] not in ([], ["alt-text-only"]): sys.exit(__doc__)
    {"list": list_pictures, "apply": apply}[a[0]](a[1], Path(a[2]), len(a) == 3)
```
