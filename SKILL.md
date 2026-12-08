---
name: captioner
description: Write screen-reader alt-text (the OOXML descr attribute) and short visible captions for the pictures in PowerPoint (.pptx) decks. Reads each picture, writes a 5-15 word caption, and puts it on the slide, into the alt-text, or both. Keeps alt-text a deck already has, replaces file-name alt-text on request, marks decorative pictures decorative, never covers slide text, and checks every result with a verification gate.
---

# /captioner — alt-text and captions for PowerPoint pictures

## Purpose
Give every picture in one or more `.pptx` decks a short, subject-identifying description, in
two independent layers:

- **Alt-text** (`descr`): what a screen reader announces. Nothing on the slide changes.
- **Visible caption**: a small italic text box under the picture, for every reader.

The user picks one layer or both (Step 1b). Alt-text a deck already has is kept, except
alt-text that is only a file name or Office's automatic text, which is replaced when the user
agrees (`--replace-autogen-descr`). Writing `descr` fills a required field; it does not by itself
make a deck WCAG-conformant, and no script checks that a description is *correct*. A person should
read the wording (Step 6.5).

**Paths.** Every command below runs a script from this skill's own folder,
`${CLAUDE_SKILL_DIR}`. If that text was not replaced with a real path when this skill loaded
(an older Claude Code), use the folder this SKILL.md is in, usually `~/.claude/skills/captioner`.

## Caption style — STRICT RULES

1. **Brief**: 5 to 15 words, hard cap 20.
2. **Subject-identifying, not descriptive.**
   - ✗ "Top-down view of a white ceramic mug filled with milky coffee, casting a long shadow on a vivid red surface."
   - ✓ "Photo: coffee mug on red background."
3. **Lead with a category** when useful: `Photo:`, `Chart:`, `Diagram:`, `Screenshot:`, `Logo:`, `Map:`, `Illustration:`. The category is stripped from the alt-text, because a screen reader already says "image".
4. **No "image of" / "picture of"** filler.
5. **Decorative pictures** (bullet markers, dividers, a logo repeated on every slide): value `[decorative]`. No visible caption; the alt-text layer marks the picture decorative so a screen reader skips it.
6. **Use the context**: the slide text and the `--context` line. A picture of cells on a slide titled "Mitosis" is "Diagram: cell mitosis stages", not "Photo: pink shapes on white."
7. **A picture you cannot read** (EMF/WMF vector files often come through blank): write the caption from the slide text if it is clear what the picture shows; otherwise leave it out of `captions.json` and list it for the user to describe.

## Workflow

### Step 1 — Parse arguments
- A `.pptx` path: that file. A folder: every `.pptx` in it (not recursive); files ending `_captioned.pptx` are skipped.
- No argument: ask for a path.

#### Step 1a — Ask for the subject (every run)
Ask the deck's owner for a one-line subject, e.g. *"What course and topic are these slides for? One line such as 'Biology 101 — cell mitosis' helps me use the right words."* Pass it as `--context`. If the request already says, do not ask again. If they have none, go on without it.

#### Step 1b — Ask which layer they want
*"Do you want (a) alt-text only — screen readers get descriptions and the slides look unchanged; (b) visible captions only; or (c) both?"* Then:

| Answer | `apply_captions.py` flags |
|---|---|
| (a) alt-text only | `--descr-only --replace-autogen-descr` |
| (b) visible captions only | none |
| (c) both | `--write-descr --replace-autogen-descr` |

`--replace-autogen-descr` replaces existing alt-text only when it is a bare file name
(`image.png`), ends in "Description automatically generated", or starts "A picture containing".
Pictures inserted by a script or by many tools carry their file name as alt-text, and a screen
reader reads it aloud as is. Leave the flag off only if the user wants every existing alt-text
kept untouched; apply then reports those pictures separately and `verify.py --descr` does not
count them as covered.

### Step 2 — Extract the pictures
```bash
python3 "${CLAUDE_SKILL_DIR}/scripts/extract_images.py" <deck-or-folder> <work-dir> --context "<subject>" --no-context-prompt
```
Writes `<work-dir>/manifest.json` and `<work-dir>/images/<deck>/<hash>.<ext>`. A corrupt or
password-protected deck is recorded in the manifest with an `error` and skipped, not crashed on.

### Step 3 — Read the pictures and write captions.json
For each unique image: `Read` it, write a caption by the rules above, and build
`<work-dir>/captions.json` as `{"<deck>/<hash>.<ext>": "<caption>", ...}`. Read 20-30 images per
message. For many decks, finish one deck end to end before reading the next deck's images, or hand
each deck to a subagent, so image reads do not pile up in one context.

### Step 4 — Dry run
```bash
python3 "${CLAUDE_SKILL_DIR}/scripts/apply_captions.py" <work-dir> --dry-run [layer flags]
```
Writes `audit/<deck>_audit_dryrun.csv` and changes no `.pptx`. Show the user what would happen.

### Step 5 — Apply
```bash
python3 "${CLAUDE_SKILL_DIR}/scripts/apply_captions.py" <work-dir> [layer flags]
```
Writes `captioned_decks/<deck>_captioned.pptx` (the source deck is never changed),
`audit/<deck>_audit.csv`, `audit/<deck>_descr_audit.csv` (alt-text runs) and
`coverage_report.csv`. Every run rebuilds the output from the source deck. Two refusals protect it:

- **Exit 4**: the *source* deck already holds captioner captions (it is an earlier output). Pass `--update-existing` to replace them, or run on the original deck.
- **Exit 7**: the *output* changed after captioner wrote it (a hand edit, or a `fix_captions.py` correction). A dated copy is kept beside it and nothing is written. Pass `--overwrite-output` only if the user wants it rebuilt anyway; the copy stays.

### Step 6 — Verify
```bash
python3 "${CLAUDE_SKILL_DIR}/scripts/verify.py" <work-dir> [--descr]
```
Runs the placement gate on every caption and checks that every captioned picture has its caption.
With `--descr`, and automatically for a deck captioned with `--descr-only`, it also checks that
every picture has usable alt-text or a decorative mark.

| Pattern | Defect |
|---|---|
| T | caption covers text (title, body, any text box) |
| B | caption runs into the footer clearance |
| C | caption more than half inside a picture (band and icon captions exempt) |
| E | caption overlaps another caption |
| O | the caption's longest word is wider than its box, at its real font size |
| P | a band caption buries a small or structural picture |
| S | caption off the slide |

**Exit codes:** `0` clean · `5` a picture is missing its caption · `4` a placement defect ·
`6` a picture with no usable alt-text (missing, or a file name / auto text) and no decorative mark ·
`2` usage error. A non-zero exit means do not hand the deck over until it is fixed.

The same gate runs inside `apply_captions.py` before each caption is written, and inside
`fix_captions.py --verify`, so the three never disagree.

### Step 6.5 — Spot-check the wording
No script checks that a caption describes its picture correctly. Before the deck goes to anyone
else, open a handful of images and compare. A confident wrong caption (a chart labelled "hot air
balloon") is the failure nothing else catches.

### Step 7 — Report
From `coverage_report.csv` and the apply summary:
- captions placed, and **pictures with no clean slot** (`flagged-*` rows). These have no visible caption; say so plainly, not as "skipped".
- decorative, repeated-background and text-only-SmartArt pictures (not gaps)
- alt-text: authored, kept, decorative, and **kept but auto-generated-looking** (if the user did not pass `--replace-autogen-descr`)
- decks refused (exit 4 or 7) or in error, by name
- output paths

### Step 8 — Per-slide corrections (`fix_captions.py`)
A reviewer writes notes by slide number; each note becomes one `--slide N` group. The deck is
edited in place and backed up to `<deck>.pptx.bak.pptx` first.

```bash
python3 "${CLAUDE_SKILL_DIR}/scripts/fix_captions.py" <work-dir>/captioned_decks/<deck>_captioned.pptx \
  --slide 5  --shrink-box \
  --slide 12 --move below \
  --slide 3  --text "Photo: solar farm at dusk" \
  --verify
```

| Fix | Flags |
|---|---|
| Resize | `--shrink-box` · `--height EMU` / `--height-in IN` · `--width EMU` / `--width-in IN` |
| Reposition | `--move {below\|above\|left\|right\|bottom}` · `--nudge-x EMU` / `--nudge-y EMU` (+y = down). `bottom` makes it a band caption inside the picture. |
| Restyle | `--font-size PT` · `--font-color HEX` · `--italic {true\|false}` · `--font-name NAME` · `--bg-color HEX` · `--border-color HEX` (`""` = none) |
| Retext | `--text "new wording"`. Also corrects the picture's alt-text when it was written from the old caption; a person's own alt-text is kept, and the output says which. |
| Target | `--which N` (Nth caption, top to bottom) · `--hash HEX` (default: every caption on the slide) |
| Run | `--dry-run` (preview) · `--force` (apply a refused fix) · `--no-backup` · `--verify` |

Any change the gate reads (position, size, band/ordinary, text, font size) is re-checked; a fix
that would create a defect is refused unless `--force`. **Exit codes:** `0` clean · `4` a fix was
refused, or `--verify` found a defect · `2` no matching caption, slide out of range, or usage error.

`--verify` checks placement only. To also confirm every picture still has its caption, run
`verify.py` on the work folder. Do not re-run `apply_captions.py` afterwards to "refresh": it would
rebuild from the source, so it refuses (exit 7) and keeps the corrected copy.

| Reviewer says | Fix |
|---|---|
| "slide 5's caption box is too big" | `--slide 5 --shrink-box` |
| "slide 12's caption sits on a number in the photo" (text inside an image is invisible to the gate) | `--slide 12 --move below` (or `right` / `above`) |
| "slide 8's caption is on the title" | `--slide 8 --move below`, or `--nudge-y 200000` |
| "slide 3's caption is wrong" | `--slide 3 --text "Photo: <correct subject>"` |
| "the white box looks bad here" | `--slide N --bg-color "" --border-color ""` |
| "two captions overlap" | `--slide N --which 2 --move right` |

A picture with no clean slot has no caption to fix; it needs a layout change first.

## `apply_captions.py` flags
The one flag table (also `apply_captions.py --help`).

| Flag | Default | Effect |
|---|---|---|
| `--dry-run` | off | Write `audit/<deck>_audit_dryrun.csv`; change no `.pptx` |
| `--write-descr` | off | Also write alt-text: the caption minus its category prefix; `[decorative]` pictures get PowerPoint's decorative mark |
| `--descr-only` | off | Alt-text only: implies `--write-descr`, adds no visible captions |
| `--replace-autogen-descr` | off | Replace existing alt-text that is a file name or Office auto text (see Step 1b) |
| `--update-existing` | off | Accept a source deck that already holds captioner captions; replace them |
| `--overwrite-output` | off | Rebuild an output that changed since captioner wrote it (a copy is kept first) |
| `--force-overwrite-edits` | off | Replace alt-text captioner wrote earlier that someone has since changed |
| `--font-name` / `--font-size` / `--font-color` / `--italic` | Calibri / 10 / 333333 / true | Caption text |
| `--bg-color` / `--border-color` | FFFFFF / CCCCCC | Caption card fill and border (`""` = none) |
| `--gap-emu` / `--height-emu` | 50000 / 400000 | Gap below the picture; nominal box height |
| `--no-smartart` | off | Do not caption icons inside SmartArt |
| `--bg-repeat-threshold` | 4 | A picture on this many slides or more is a template background: no visible caption, not an obstacle. Its alt-text still follows its caption. `0` disables. |
| `--spellcheck` | off | Flag suspected misspellings to `qc/<deck>_spellcheck.csv` (needs `pyspellchecker`; exit 3 if missing). Flags only, edits nothing. |
| `--dateqc` | off | Flag dates, doubled words and leftover template text to `qc/<deck>_qc.csv` |
| `--quiet` | off | No per-deck lines |

`extract_images.py`: `--context "<subject>"`, `--no-context-prompt`. `verify.py`: `--descr`.

With `--spellcheck`, a flagged term marked `verify_name=true` looks like a proper noun. Check its
spelling at a real source before suggesting a fix; never "correct" a name from memory.

## Audit actions
`audit/<deck>_audit.csv` columns: `slide, pic_id, image_hash, caption, char_len, in_group_depth, action`.

| Action | Meaning |
|---|---|
| `added` | caption placed below the picture |
| `inside-bottom` | caption placed as a small band in the picture's own bottom strip (shape `captioner_capband_<hash>`) |
| `fallback-above` · `side-right` · `side-left` | caption placed above or beside the picture |
| `added-smartart-icon` | caption under an icon inside a SmartArt diagram (name from the icon's SVG metadata) |
| `flagged-no-slot` | **no visible caption**: no position clears text, pictures and the footer |
| `flagged-self-check-<pattern>` | **no visible caption**: the final position failed the gate (`off-slide`, `footer`, `text-overlap`, `caption-overlap`, `overflow`, `inside-picture`, `covers-small-picture`) |
| `skipped-decorative` | caption was `[decorative]` |
| `skipped-decorative-background` | the picture is on `--bg-repeat-threshold` slides or more |
| `skipped-smartart-text-only` | a SmartArt diagram with no icons; its text is already readable |
| `skipped-descr-only` | `--descr-only` run: alt-text only, no visible caption by request |
| `skipped-no-caption` · `skipped-image-extract-failed` · `skipped-linked-no-embed` | no entry in `captions.json`; image bytes unreadable; a linked (not embedded) picture |
| `dry-run-would-<action>` | what a real run would do |

`audit/<deck>_descr_audit.csv` records each picture's alt-text action: `descr-authored`,
`descr-updated`, `descr-unchanged`, `descr-replaced-autogen`, `descr-decorative-marked`,
`descr-decorative-unchanged`, `descr-preserved-pre-existing` (kept, real text),
`descr-preserved-autogen` (kept, but a file name or auto text), `descr-preserved-hand-edit`,
`descr-skipped-no-caption`, `descr-skipped-resolve-failed`.

## Placement, in brief
Every text frame on the slide, every other picture and every placed caption is a 2D obstacle; a
caption never covers text. For each picture the placer tries, in order: below it; a small band
inside its own bottom strip (6 pt, skipped for small or structural pictures it would bury); above
it; right of it; left of it. If none is clear, the picture is flagged, not covered. Caption height
is estimated from the text so a two-line caption does not spill onto a neighbour. Before writing,
each caption passes the same gate `verify.py` runs.

## Known limits
- **Wording is not verified.** Spot-check it (Step 6.5).
- **Alt-text is one attribute on pictures.** Charts, embedded objects and other shapes are not touched.
- **Text drawn inside an image** is invisible to the placer; a caption can land on it. Use `fix_captions.py --move`.
- **Pictures with no clean slot** get no visible caption (they still get alt-text). They are listed, never hidden.
- **Group-nested pictures** use the picture's own position; deep group transforms are approximate.
- **`.ppt`** (the old format) is not supported.
- **A video** gets its poster frame captioned like a picture; the audit row does not say it is a video.

## Edge cases
| Case | Behavior |
|---|---|
| Corrupt or password-protected deck | recorded in the manifest with `error`; skipped; named in the summary |
| Hidden picture (`hidden="1"`) | skipped |
| Picture fills the slide | no clean slot: flagged, no visible caption |
| Same picture on 4+ slides | no visible caption (template clutter); alt-text still written |
| Picture already marked decorative in PowerPoint | kept decorative; no alt-text written |
| Caption on a dark slide | sits on a white card with a light border |

Version history: `CHANGELOG.md`.
