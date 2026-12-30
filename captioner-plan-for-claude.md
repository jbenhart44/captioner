# Captioner plan for Claude: caption the pictures in a slide deck

This file tells Claude how to caption your PowerPoint deck and give you back a new copy. Each picture gets a short
description, and you choose where it goes: in the alt-text, which a screen reader says aloud, in a caption people can see on the
slide, or both.

## For you: how to use this file

1. Save this file to your computer. On GitHub, click the **Download raw file** button (an arrow pointing down) above the text.
2. Open Claude at https://claude.ai and start a new chat.
3. Attach two files: this one and your slide deck (`.pptx`, up to 30 MB). Your deck is sent to Claude, so do not use slides
   with student records or other private information.
4. Send this message: **Follow the plan in this file for my slide deck.**
5. Answer Claude's three questions: the field your slides are about, the name of the class, and whether you want alt-text, captions
   on the slides, or both.
6. Download the new deck, look through every slide, and read every caption. Tell Claude what to change, in your own words: what a
   caption says, which side of the picture it is on, its text size, its text color, or whether it is on the slide at all.
7. Make changes by hand last. Each time Claude changes something, it makes a new copy from your original deck, so changes you
   made in an earlier copy are not in it.

Good to know:

- Want the slides to look the same as before? Choose alt-text. Choose it too if your students use screen readers and hearing the
  same words twice, once as alt-text and once as the caption, would get in their way.
- If you choose captions without alt-text, pictures that have no alt-text stay that way, and PowerPoint's own check will list them.
- A caption can give away the answer on a quiz slide. Tell Claude which slides to leave without captions.
- No new deck? In Claude, open Settings, then Capabilities, and turn on **Code execution and file creation**. Without it,
  Claude gives you a table of descriptions to paste into PowerPoint yourself (right-click a picture, then View Alt Text).
- Claude can describe a picture wrongly. You know the material, so you make the final check.
- Charts, tables and diagrams made in PowerPoint are not captioned. Claude lists them so you can describe them yourself.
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
  3. Do you want alt-text, captions on the slides, or both? (Alt-text is what a screen reader says aloud, and the slides look the
     same as before. Captions are words on the slide that everyone can see.)
- If they do not answer question 3, do both, and say so. If they choose captions only, do that, and say once that pictures without
  alt-text stay that way and PowerPoint's own check will list them.
- Do not ask for something the person already told you. If they do not want to answer, go on without it.
- Use the answers in every caption. The field and class tell you which words to use. Be as technical as the slides
  are: everyday words for an introductory class, the field's own terms for an advanced one.
- If you cannot run code or create files here, go to **If you cannot create files** near the end.

### Step 2. List the pictures

Save the script at the end of this file as `caption.py`, in a folder where you can write files. Copy it exactly; do not write
your own version. It needs `python-pptx` and `Pillow`. Run:

```
python3 caption.py list DECK.pptx work
```

`DECK.pptx` can be a full path to the attached file. The command saves each picture in `work/` and writes
`work/pictures.json`, with each picture's id, the text and speaker notes of its slide, and any alt-text it already has. It also lists charts,
tables, diagrams and picture-filled shapes that have no alt-text.

### Step 3. Look at each picture and write its caption

Open every image file listed under `needs_alt_text` and look at it. Do not guess from the file name, the slide text or the speaker notes alone. Speaker notes can help you know what a picture is, but
students may never see them: do not put an answer, a private remark or a web address from the notes in a caption or alt-text.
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
6. Name a person only if the slide, its speaker notes or words in the picture say who it is. Never name a person from their
   face or looks. You may name a well-known place or thing that you clearly recognize, such as Africa on a globe or the Eiffel
   Tower. If you are not sure, describe it without a name.
7. Use `[decorative]` only for a picture with no meaning, such as a line, a bullet, a background shape or a repeated logo.
8. If you cannot tell what a picture shows, write `[ask]`. Do not make something up.
9. If an image is marked `MISSING` (often an old EMF or WMF picture), look at the whole slide instead if you can turn the deck
   into pictures, for example with LibreOffice. If you cannot see it, write `[ask]`.

Four more things to put in the same file:

- A chart, diagram, screenshot or picture of text often says more than 15 words can hold, and a person who cannot see it needs that
  content. Give it a short caption and a fuller alt-text of up to 60 words:
  `"s4-p1": {"caption": "Lab safety rules", "alt_text": "Lab safety rules: wear goggles, tie back long hair, no food or drink."}`
  If the person later changes only the caption, keep the fuller alt-text, unless the change corrects what the picture shows.
- Read each `alt_text_now` under `already_has_alt_text` and look at its picture and its slide's text. If the words do not describe the picture (a web
  address, a camera file name, search text, or the wrong picture), write a new description under its id and list the id like this:
  `"replace": ["s3-p1"]`. Tell the person which ones you replaced. If the words are good, leave them alone.
- A picture under `already_has_alt_text` with `needs_short_caption` has alt-text of more than 15 words. Write a caption of 5 to
  15 words from that alt-text, under the picture's id. The person's alt-text stays as it is.
- When there is no room around a picture, the script puts the caption on a strip along the picture's bottom edge. That is
  fine for a photo and wrong for a picture with something to read there. List every chart, diagram, table, screenshot and
  picture of text like this: `"no_strip": ["s4-p1", "s7-p2"]`.

If the deck has many pictures, work through them about 20 at a time, and do not skip any.

### Step 4. Make the new deck

```
python3 caption.py apply DECK.pptx work
```

For both, use the command as it is. If the person chose alt-text, add `alt-text-only` to the end. If they chose captions, add
`captions-only` to the end: no alt-text in the deck changes.

This writes `DECK_captioned.pptx` and `DECK_captioned_review.csv` beside the `work` folder. A caption goes under its picture, or
above it, beside it, or on a strip along its bottom edge, wherever the script finds room. If there is no room, the picture gets
alt-text only, and the script says so. Good alt-text that was already there is kept and used as the caption. Alt-text that is
only a file name, or that a program made automatically, is replaced. The script then opens the new deck and checks it. If it
reports a problem, fix `descriptions.json` and run it again. Do not hand over a deck with a problem.

If you can turn the new deck into pictures (for example with LibreOffice), look at every slide that got a caption. If a
caption covers something, or the person asked for no caption there, add the picture to a `"no_caption"` list in
`descriptions.json`, such as `"no_caption": ["s2-p1"]`, and run the command again. The picture still gets its alt-text.

### Step 5. Give it back

Reply with these parts, in this order:

1. The new deck and the review file, to download.
2. A table with every caption you wrote: slide number, caption, whether it is on the slide or in the alt-text only, and the
   alt-text wherever its words differ from the caption.
3. **Please check first:** charts, diagrams, anything you were unsure of, and every `[ask]` picture, with a question for each.
4. Every alt-text that was replaced, with the old words and the new words. The script marks each one `replaced`.
5. Charts, tables, diagrams and picture-filled shapes that still have no alt-text. The script lists them and does not change them.
   With captions only, also give the slides whose pictures have no alt-text, which the script lists too.
6. These sentences: "Please look through every slide for a caption in a bad place, and read every caption before you share the
   deck. I may have described something wrongly. Tell me anything you want changed: what a caption says, which side of the
   picture it is on, its text size or color, or whether it is on the slide at all."

Use everyday words. Do not mention scripts, folders or picture ids to the person.

Do not say that the deck is now accessible or meets a standard. Captions are one part of that. Suggest that the person run
PowerPoint's own check: Review, then Check Accessibility.

### Step 6. Change what the person asks for

Change `work/descriptions.json`, run the `apply` command again (with `alt-text-only` or `captions-only` on the end if the person chose
that), and give back the new deck. Keep every change they asked for earlier in the file, with the newest request last in `"style"`, because each
run starts from the original deck.

| The person wants | What to change in `descriptions.json` |
|---|---|
| Different words | The entry under the picture's id |
| Different words for alt-text the deck already had | The entry under the picture's id, and the id in `"replace"` |
| No caption on the slide | The id in `"no_caption"` |
| A caption in another place, or in another text size or color | The id in `"style"`, as below |

If a correction is about what the picture shows, correct the alt-text too (add the id to `"replace"` if the deck already had that
alt-text). After any change of words, tell the person what a screen reader will now say for that picture.

```
"style": {"s2-p1": {"place": "above", "size": 20, "color": "1F3864"}, "all": {"size": 16}}
```

- Use only the parts the person asked for. `"all"` is for every caption; a picture's own entry comes first.
- `place` is `below`, `above`, `left`, `right` or `strip` (along the bottom edge, inside the picture; it covers that part, so say
  so when you offer it). `"all"` never puts a strip on a picture in `"no_strip"`.
- `size` is in points, from 10 to 40. If they ask for less than 12, make the change and say that small text is hard to read.
- `color` is the text color as six letters and numbers, such as `1F3864` for dark blue. The caption box is white, so the script
  refuses a color that is too light to read. Tell the person, and offer a darker shade of the same color.
- `NOT AS ASKED` in the result means there was no room for that place or size. Tell the person where the caption is now and
  what they could try. Do not say that the change was made.
- `CHANGED` in the result lists every caption that moved, changed size, color or words, appeared or left the slide since the last
  copy. Tell the person about each one, even if they did not ask for it, and ask them to look at that slide.
- For anything else, such as an exact spot or another font, tell them to change it by hand in PowerPoint after everything else.
- Do not change the person's own text or pictures. If they ask for that, say that this plan changes only captions and alt-text.

Tell the person what you changed, and that this is a new copy made from the original deck, so anything they changed by hand in an
earlier copy is not in it. Ask them to finish their changes here first and make changes by hand last.

### If you cannot create files

Ask the first two questions. Look at the pictures in the deck and give the person a table: slide number, which picture,
caption. Use the same rules. Tell them how to add each one as alt-text: right-click the picture, choose View Alt Text, and
paste. If you cannot see the pictures either, say so, and ask for screenshots of the slides.

---

## The script: `caption.py`

```python
"""Captions and alt-text for a PowerPoint deck.  python3 caption.py list|apply DECK.pptx WORKDIR [alt-text-only|captions-only]"""
import csv, io, json, re, sys, textwrap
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
    if re.match(r"(a (picture|screenshot|close-?up|group|drawing|diagram) containing|image results? for)\b", text, re.I): return "automatic"
    if re.fullmatch(r"(https?://|www\.)\S+", text, re.I): return "web address"
    if " " not in text and re.search(r"\\|\.(png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp)\b", text, re.I): return "file name"
    if re.fullmatch(r"(img|dsc[a-z]?|pxl|scan|image|picture|photo|screenshot)[_-]?\d[\w-]*", text, re.I): return "file name"    # IMG_4032
    if re.fullmatch(r"(picture|image|photo|graphic|screen ?shot|img|dsc|logo)[\s_-]*\d*", text, re.I): return "automatic"
    return "written"

def load(deck):
    prs = Presentation(deck)
    if any(is_caption(s._element) for sl in prs.slides for s in sl.shapes):
        sys.exit("PROBLEM: this deck already has these captions. Use the original deck.")
    for sl in prs.slides:                        # some programs save positions such as 609447.5, which must be whole numbers
        for el in sl.shapes._spTree.iter(qn("a:off"), qn("a:ext"), qn("a:chOff"), qn("a:chExt")):
            for k, v in el.items():
                if k in ("x", "y", "cx", "cy") and "." in v: el.set(k, str(round(float(v))))
    return prs

def pictures(prs):
    for n, slide in enumerate(prs.slides, 1):
        for k, pic in enumerate(slide.shapes._spTree.iter(qn("p:pic")), 1):
            yield f"s{n}-p{k}", n, slide, pic, props(pic)

def slide_text(slide):                           # all text on the slide except our own captions
    texts = ("".join(r.text or "" for r in p.iter(qn("a:t"))).strip()
             for s in slide.shapes if not is_caption(s._element) for p in s._element.iter(qn("a:p")))
    return " | ".join(t for t in texts if t)

def notes(slide):                                # speaker notes, shortened if they are very long
    box = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return " ".join(box.text.split())[:1500] if box is not None else ""

def others(prs):                                 # charts, tables, SmartArt, picture-filled shapes: reported, never changed
    return [{"slide": n, "name": props(g).get("name")} for n, s in enumerate(prs.slides, 1)
            for g in s.shapes._spTree.iter(qn("p:graphicFrame"), qn("p:sp")) if state(props(g)) not in ("written", "decorative")
            and (g.tag == qn("p:graphicFrame") or g.find(qn("p:spPr") + "/" + qn("a:blipFill")) is not None)]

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
        row = {"id": pid, "slide": n, "alt_text_now": c.get("descr") or "", "state": state(c), "slide_text": slide_text(slide), "speaker_notes": notes(slide)}
        if row["state"] in ("written", "decorative"):
            if len(row["alt_text_now"].split()) > 15: row["needs_short_caption"] = True
            if row["state"] == "written": row["image"] = save_image(slide, pic, work / f"{pid}.png")
            keep.append(row); continue
        row["image"] = save_image(slide, pic, work / f"{pid}.png"); need.append(row)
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
    letter = size * (0.55 if max(map(ord, text), default=0) < 0x2E80 else 1.05)      # Chinese, Japanese and Korean are wider
    per_line = max(1, int((width - 8) / letter))
    return size * 1.2 * sum(max(1, len(textwrap.wrap(line, per_line))) for line in text.split("\n")) + 6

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

def contrast(color):                             # against the white caption box; 4.5 or more is readable (WCAG AA)
    rgb = [int(color[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    r, g, b = (v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in rgb)
    return 1.05 / (0.2126 * r + 0.7152 * g + 0.0722 * b + 0.05)

def style_problems(pid, s):                      # s is what the person asked for: {"place": ..., "size": ..., "color": ...}
    if not isinstance(s, dict) or set(s) - {"place", "size", "color"}: return [f"{pid}: a style has only place, size and color"]
    bad, size, color = [], s.get("size", 18), str(s.get("color", "000000")).lstrip("#")
    if s.get("place", "below") not in ("below", "above", "left", "right", "strip"): bad.append(f"{pid}: place is below, above, left, right or strip")
    if not isinstance(size, (int, float)) or not 10 <= size <= 40: bad.append(f"{pid}: size is a number from 10 to 40")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", color): bad.append(f"{pid}: color is six letters and numbers, such as 1F3864")
    elif contrast(color) < 4.5: bad.append(f"{pid}: color {color} is too light to read on the white caption box; use a darker one")
    return bad

def add_caption(prs, slide, pid, pic, text, band, ask):   # returns where the caption is, or why it is not on the slide
    shapes = {s._element: s for s in slide.shapes}; place, points = ask.get("place"), ask.get("size")
    if pic not in shapes: return "alt-text only (inside a group)"
    if shapes[pic].rotation: return "alt-text only (turned picture)"
    W, H = prs.slide_width / 12700, prs.slide_height / 12700
    l, t, r, b = taken(shapes[pic])
    if (r - l) * (b - t) > 0.7 * W * H and place != "strip": return "alt-text only (picture fills the slide)"
    used = []
    for el, s in shapes.items():
        at = taken(s) if el is not pic else None
        frame = at and at[0] <= l and at[1] <= t and at[2] >= r and at[3] >= b and not (s.has_text_frame and s.text_frame.text.strip())
        if at and not (frame and el.tag == qn("p:sp")): used.append(at)      # an empty box behind the picture is not in the way
    for s in [*slide.slide_layout.shapes, *slide.slide_layout.slide_master.shapes]:     # logos and footers in the design
        at = None if s.is_placeholder else taken(s)
        if at and (at[2] - at[0]) * (at[3] - at[1]) < 0.3 * W * H: used.append(at)
    wide = min(max(r - l, 144), W - 10); mid = min(max((l + r - wide) / 2, 5), W - wide - 5)
    def near(size):
        h = text_height(text, size, wide); return [("below", mid, b + 3, wide, h, size), ("above", mid, t - h - 3, wide, h, size)]
    def beside(size):                            # at most five lines
        tall = [(w, text_height(text, size, w)) for w in (240, 190, 150)]
        return [s for w, h in tall if h <= size * 6 + 7 for s in (("right", r + 3, b - h, w, h, size), ("left", l - w - 3, b - h, w, h, size))]
    def strip(size):                             # along the bottom of the picture
        h = text_height(text, size, r - l); return [("strip", l, b - h, r - l, h, size)] if r - l >= 144 and h <= 0.2 * (b - t) else []
    def spots(sizes): return [s for z in sizes for s in near(z) + beside(z) + strip(z)]
    usual = near(18) + near(16) + near(14) + beside(18) + beside(16) + beside(14) + beside(12) + near(12) + (strip(14) + strip(12) if band else [])
    def fitting(sizes): return [s for s in spots(sizes) if s[0] == (place or s[0]) and (band or s[0] != "strip")]
    asked = fitting([points] if points else (18, 16, 14, 12)) if place or points else []; near_miss = fitting((18, 16, 14, 12)) if place else []
    for k, (side, x, y, w, h, size) in enumerate(asked + near_miss + usual):      # what was asked, then that place in another size
        if x < -0.1 or x + w > W + 0.1 or y < -0.1 or y + h > H + 0.1: continue
        if any(x < R - 0.1 and x + w > L + 0.1 and y < B - 0.1 and y + h > T + 0.1 for L, T, R, B in used): continue
        box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h)); box.name = f"Caption {pid}"
        box.fill.solid(); box.fill.fore_color.rgb = RGBColor(255, 255, 255)
        tf = box.text_frame; tf.word_wrap = True
        tf.margin_top = tf.margin_bottom = Pt(3); tf.margin_left = tf.margin_right = Pt(4)
        para = tf.paragraphs[0]; para.alignment = PP_ALIGN.CENTER
        run = para.add_run(); run.text = text
        run.font.size = Pt(size); run.font.italic = True; run.font.color.rgb = RGBColor.from_string(str(ask.get("color", "000000")).lstrip("#").upper())
        pic.addnext(box._element)                # next to its picture in the reading order
        return f"on the slide ({side}, {size:g} pt)" + (", NOT AS ASKED: no room for that" if (place or points) and k >= len(asked) else "")
    return "alt-text only (no room)"

def captions(prs):                               # each caption's slide, spot, size, color and words, to compare two copies
    out = {}
    for n, slide in enumerate(prs.slides, 1):
        for s in slide.shapes:
            r = s.text_frame.paragraphs[0].runs if is_caption(s._element) else []
            if r: out[s.name[8:]] = n, (round(s.left / 12700), round(s.top / 12700)), r[0].font.size.pt, str(r[0].font.color.rgb), r[0].text
    return out

def changes(last, now):
    for pid in sorted({*last, *now}, key=lambda p: [int(k) for k in re.findall(r"\d+", p)]):
        a, b = last.get(pid), now.get(pid)
        if a == b: continue
        if not (a and b): what = "is now on the slide" if b else "is no longer on the slide"
        else: what = ", ".join(w for w, x, y in zip(("", "moved", f"{a[2]:g} pt is now {b[2]:g} pt", "new color", "new words"), a, b) if x != y)
        yield f"slide {(b or a)[0]} | {pid} | {what}"

def apply(deck, work, mode):                     # mode: both, alt-text-only or captions-only
    words = json.loads((work / "descriptions.json").read_text(encoding="utf-8")); skip = words.pop("no_caption", [])
    no_strip, replace, style = words.pop("no_strip", []), words.pop("replace", []), words.pop("style", {}); prs = load(deck)
    before = [slide_text(s) for s in prs.slides]; every = style.get("all", {}); set_words = mode != "captions-only"
    def alts(p): return {pid: (c.get("descr") or "", state(c)) for pid, _, _, _, c in pictures(p)}
    first = alts(prs)
    bad, rows, want, seen, show = [p for k, s in style.items() for p in style_problems(k, s)], [], {}, set(), []
    for pid, n, slide, pic, c in list(pictures(prs)):
        seen.add(pid); now, old = state(c), c.get("descr") or ""
        item = words.get(pid, ""); item = item if isinstance(item, dict) else {"caption": item, "alt_text": item}
        caption, text = (" ".join(str(item.get(k, "")).split()) for k in ("caption", "alt_text"))
        if now in ("written", "decorative") and pid not in replace:      # the person's alt-text stays
            rows.append([n, pid, "kept", old, old]); show.append((slide, pid, pic, (caption or old) if now == "written" else "")); continue
        if not text or not caption: bad.append(f"{pid}: no description"); continue
        if text == "[ask]": rows.append([n, pid, "ASK THE OWNER", old, ""]); continue
        if text != "[decorative]":
            if len(caption.split()) > 20: bad.append(f"{pid}: caption of more than 20 words")
            if len(text.split()) > 60: bad.append(f"{pid}: alt-text of more than 60 words")
            if re.match(r"(an? |the )?(image|picture|photo|photograph) of\b", text, re.I): bad.append(f"{pid}: starts with 'image of'")
            if state(c.makeelement(c.tag, {"descr": text})) != "written": bad.append(f"{pid}: that is a file name, not a description")
        show.append((slide, pid, pic, caption if text != "[decorative]" else ""))
        if not set_words: rows.append([n, pid, "alt-text not changed", old, old]); continue
        set_alt(c, text); want[pid] = "" if text == "[decorative]" else text
        rows.append([n, pid, f"replaced \"{old}\"" if old else "decorative" if text == "[decorative]" else "new", old, want[pid]])
    bad += [f"{k}: no picture has this id" for k in [*words, *skip, *no_strip, *replace, *(k for k in style if k != "all")] if k not in seen]
    if bad: sys.exit("PROBLEM, no deck written:\n" + "\n".join(bad))
    where, moved = {}, []
    for slide, pid, pic, text in show:
        if not text: where[pid] = "none (decorative)"
        elif mode == "alt-text-only": where[pid] = "alt-text only (asked for)"
        elif pid in skip: where[pid] = "alt-text only (left off)"
        elif len(text.split()) > 20: where[pid] = "alt-text only (too long for a caption)"
        else:
            where[pid] = add_caption(prs, slide, pid, pic, text, pid not in no_strip, every)
            if pid in style: moved.append((slide, pid, pic, text))
    moved.sort(key=lambda x: list(style).index(x[1]))      # the newest request goes last, so it does not move an earlier one
    for slide, pid, pic, text in 2 * moved:      # then only the ones the person asked about, one at a time, so no other caption moves
        for s in [s for s in slide.shapes if s.name == f"Caption {pid}"]: s._element.getparent().remove(s._element)
        own = style[pid]; where[pid] = add_caption(prs, slide, pid, pic, text, pid not in no_strip or own.get("place") == "strip", {**every, **own})
    if not set_words: where = {pid: v.replace("alt-text only", "no caption") for pid, v in where.items()}
    on = sum(v.startswith("on the slide") for v in where.values()); said = {pid: text for _, pid, _, text in show}
    rows = [r + [where.get(r[1], "none") + (f": {said[r[1]]}" if said.get(r[1], r[4]) != r[4] else "")] for r in rows]
    out = work.resolve().parent / (Path(deck).stem + "_captioned.pptx")      # the deck's own folder may be read-only
    last = captions(Presentation(out)) if out.exists() else None; prs.save(out)
    new = Presentation(out); got = alts(new)
    if [slide_text(s) for s in new.slides] != before: bad.append("the slide text changed")
    if not set_words and got != first: bad.append("alt-text changed")
    for pid, text in want.items():
        if got[pid] != (text, "written" if text else "decorative"): bad.append(f"{pid}: alt-text was not saved")
    if sum(bool(is_caption(s._element)) for sl in new.slides for s in sl.shapes) != on: bad.append("a caption is missing")
    if bad: out.unlink(); sys.exit("PROBLEM, new deck removed:\n" + "\n".join(bad))
    with open(out.with_name(out.stem + "_review.csv"), "w", newline="", encoding="utf-8-sig") as f:
        csv.writer(f).writerows([["slide", "picture", "result", "alt-text before", "alt-text now", "caption"]] + rows)
    print(f"Wrote {out.name}. Checked: alt-text set on {len(want)} pictures, {on} captions on slides, your own text unchanged.")
    for r in rows: print(f"slide {r[0]} | {r[1]} | {r[2]} | {r[4]} | caption: {r[5]}")
    print("Charts, tables and diagrams without alt-text:", others(new) or "none")
    if not set_words: print("Slides with a picture that has no alt-text:", sorted({n for pid, n, _, _, _ in pictures(new) if got[pid][1] not in ("written", "decorative")}) or "none")
    if last is not None: print("CHANGED since the last copy:", *(list(changes(last, captions(new))) or ["nothing"]), sep="\n")

if __name__ == "__main__":
    a = sys.argv[1:]
    if len(a) not in (3, 4) or a[0] not in ("list", "apply") or a[3:] not in ([], ["alt-text-only"], ["captions-only"]): sys.exit(__doc__)
    {"list": list_pictures, "apply": apply}[a[0]](a[1], Path(a[2]), (a[3:] or ["both"])[0])
```
