# Captioner

[![tests](https://github.com/jbenhart44/captioner/actions/workflows/tests.yml/badge.svg)](https://github.com/jbenhart44/captioner/actions/workflows/tests.yml)

*A visible caption under every picture in a PowerPoint deck, plus optional WCAG alt-text (the OOXML `descr` field) for images that lack one — with an auditable trail.*

Captioner inserts a short (5–15 word) italic caption directly below every picture in a `.pptx` deck. The caption identifies *what the picture is* — so sighted readers know at a glance, and so a reviewer has a written record of every visual on every slide.

With `--write-descr` (opt-in), captioner also authors the OOXML `descr` attribute — the alt-text a screen reader announces — for pictures that have none, while *preserving* any alt-text a deck already carries and marking decorative images as decorative. Writing that attribute fills a required field; it does **not** by itself certify WCAG 2.1 conformance, and the authored wording is **not** independently verified — review it before you rely on it.

Each run is non-destructive (the source `.pptx` is never changed) and produces a per-deck audit CSV recording the exact action taken on every picture. A run never captions a deck twice, and never overwrites a captioned deck you have edited since (it keeps your copy and stops).

## Two ways to use it

- **With Claude, nothing to install.** Download [`captioner-plan-for-claude.md`](captioner-plan-for-claude.md) (the
  "Download raw file" button), attach it and your `.pptx` to a chat at [claude.ai](https://claude.ai), and send: *Follow the
  plan in this file for my slide deck.* Claude asks for your field, the class name, and whether you want alt-text,
  captions on the slides, or both, then gives you a new copy. The plan carries its own small script, simpler than the skill described below.
- **With Claude Code.** [Install](#install) the skill and type `/captioner`. The rest of this page describes the skill.

## Works across every discipline

Captioner was first built for engineering course decks, but it has no built-in field taxonomy — it
adapts to whatever subject you supply through a one-line `--context` prompt at the start of a run,
so the captions and alt-text it writes use the right vocabulary for **any** academic discipline
(e.g. `--context "Biology 101 — cell mitosis"`, `--context "Art History — Baroque painting"`,
`--context "Constitutional Law — the commerce clause"`). Those examples illustrate the *kind* of
context you can pass; they are not validated test cases or a claim the tool has been run across
those specific fields.

## What captioner reads and writes

Captioner **reads** the `.pptx` file(s) you point it at and the images embedded inside them (via
Claude Code's built-in vision: captioner calls no API of its own and needs no API key, but Claude Code sends
each image to Anthropic's API, or to the provider you run Claude Code through, so the model can read it). Your **original `.pptx` is never
modified**. Each run **writes** into a working directory you choose:

- a new captioned copy at `<work_dir>/captioned_decks/<deck>_captioned.pptx`
- a per-deck audit trail at `<work_dir>/audit/<deck>_audit.csv` (plus `<deck>_descr_audit.csv` when you pass `--write-descr`)
- with the optional `--spellcheck` / `--dateqc` checks, flag-only files at `<work_dir>/qc/<deck>_spellcheck.csv` and `<work_dir>/qc/<deck>_qc.csv`

The installer itself touches exactly one path on your system, `~/.claude/skills/captioner` (or
`$CLAUDE_SKILLS_DIR/captioner`), and announces what it is about to do there before it acts (see
[Install](#install)).

## Requirements

Captioner is a **Claude Code skill**. The caption-generation step uses Claude Code's built-in image reading (vision) — there is no separate vision API to configure, and captioner is **not** a standalone Python package. You need:

- [Claude Code](https://www.anthropic.com/claude-code) (provides the vision capability the workflow depends on)
- Python 3.9+
- `python-pptx`, `lxml` and `Pillow`, listed in `requirements.txt` (the installer checks each one and prints the install command if any is missing). `pyspellchecker` is optional, only for `--spellcheck`.

## Install

Open Terminal (macOS or Linux) and run these three lines. They download the v0.6.2 release,
install captioner into Claude Code, and check its Python packages:

```bash
curl -L https://github.com/jbenhart44/captioner/releases/download/v0.6.2/captioner-0.6.2.zip -o captioner.zip
unzip -o captioner.zip
bash captioner-0.6.2/install.sh
```

**Where it lands:** the installer copies captioner to `~/.claude/skills/captioner` (or
`$CLAUDE_SKILLS_DIR/captioner`). That one path is all it touches, and it prints what it will do
before it acts. Once it finishes you can delete `captioner.zip` and the `captioner-0.6.2/` folder.

**If it reports a missing package,** run the command it prints, which is:

```bash
python3 -m pip install -r captioner-0.6.2/requirements.txt
```

If pip refuses with `externally-managed-environment` (Homebrew Python, some Linux systems), add
`--user --break-system-packages` to that command, or install the packages into a virtual
environment and tell Claude which `python3` to use.

**Windows:** not tested. Claude Code on Windows runs commands in Git Bash, where the three lines
above should work. Without Git Bash, unzip the release, copy the `captioner-0.6.2` folder to
`%USERPROFILE%\.claude\skills\captioner`, and run `py -m pip install -r requirements.txt` in it.

**Then restart Claude Code and use it:**

```
/captioner <path-to-your-deck.pptx-or-a-folder-of-decks>
```

Captioner asks whether you want screen-reader alt-text, visible captions, or both, then writes a
**new** captioned copy plus an audit CSV into a working folder. **Your original file is never changed.**

> **Installing with Claude Code itself?** Tell Claude: *"install captioner from
> https://github.com/jbenhart44/captioner using the Install steps in the README."*

> **Prefer git?** `git clone https://github.com/jbenhart44/captioner.git && cd captioner && git checkout v0.6.2 && bash install.sh`.
> From a git checkout the installer links to the checkout instead of copying it, so keep the
> folder: deleting it removes the skill.

### Updating to a new version

Run the Install steps again with the new version number; the installer replaces the old copy.
From a git checkout: `git fetch --tags && git checkout <new-tag> && bash install.sh`. Then restart
Claude Code. Stay on a tagged release, not `main`.

## Quick start

```bash
python3 tests/test_smoke.py          # extract -> apply --dry-run on the bundled synthetic deck
python3 tests/test_descr_writer.py   # alt-text: keep-by-default, file-name alt-text, decorative marking, coverage gate
python3 tests/test_placement.py      # placement: 2D clearance, the shared gate, coverage counts
python3 tests/test_rerun.py          # re-runs: never duplicate captions, never overwrite an edited output
python3 tests/test_gate.py           # apply, verify.py and fix_captions.py --verify agree
python3 tests/mutation_check.py      # proves each suite catches the defect it guards
```

None of these needs Claude Code or a network connection. CI runs all six on Linux and macOS, Python 3.9 and 3.12, on every push to `main` and every pull request.

In Claude Code, point the skill at a deck or a folder of decks:

```
/captioner ~/lectures/module5.pptx
/captioner ~/lectures/            # every .pptx in the folder
```

You get back: `<deck>_captioned.pptx` files, a per-deck `<deck>_audit.csv`, and a `coverage_report.csv`.

### Correcting captions after review
When a reviewer flags a specific slide — *"slide 5's box is too big"*, *"slide 12's caption overlaps the photo"*, *"slide 3's caption is wrong"* — fix it in place by slide number, without re-captioning the deck:

```bash
python3 scripts/fix_captions.py mydeck_captioned.pptx \
  --slide 5  --shrink-box \
  --slide 12 --move below \
  --slide 3  --text "Photo: solar farm at dusk" \
  --verify
```

A `--text` correction also updates the picture's alt-text when that alt-text was written from the old caption. Run with `--dry-run` first to preview. Each change is re-checked with the same gate `verify.py` uses and refused if it would create a defect (override with `--force`). The deck is backed up to `<deck>.pptx.bak.pptx` before the first write. A later captioner run will not overwrite a corrected deck: it keeps your copy and stops. See [`SKILL.md`](SKILL.md) for the review-note → fix table.

## Usage

The full workflow (extract → read → caption → dry run → apply → verify → correct) and the one flag
table are in [`SKILL.md`](SKILL.md); every script also prints its flags with `--help`. Run a dry run
first to review the audit CSV before any deck is written.

## Capabilities

1. **Subject-identifying photo captions** — brief, category-prefixed (`Photo: …`), no descriptive prose, no "image of…" filler.
2. **Category-aware prefixes** — distinguishes `Photo:`, `Illustration:`, `Diagram:`, `Chart:`, `Screenshot:`, `Logo:`, `Map:`, `Icon:` from visual context.
3. **Vision reads in-image text** — reproduces typography rendered as part of an image (a warning sign, a code screenshot).
4. **White-card background fill** — captions stay legible on any slide background, including dark section dividers.
5. **Text-aware 2D placement — captions never cover text.** Every text frame (title, body, plain text boxes) is a 2D obstacle the caption routes around: below the picture → a small band in the picture's own bottom strip → above it → beside it → otherwise the picture gets no visible caption and is flagged. Two captions never touch, a caption never lands inside a *different* picture, nothing intrudes the footer, and box height is sized to the rendered text so a label never spills onto its neighbor. The chosen placement is logged.
6. **SmartArt per-icon captioning** — each embedded PowerPoint Icon gets its own caption from its SVG `id` metadata (no vision call).
7. **Decorative-image triage** — bullet markers and dividers are marked `[decorative]`: no visible caption, and PowerPoint's decorative mark in the alt-text layer. A picture repeated on four or more slides gets no visible caption but still gets alt-text.
8. **Text-only SmartArt skip** — diagrams whose only content is text labels are intentionally not captioned.
9. **Deck-level context** — a free-text context string biases caption vocabulary toward the subject.
10. **Audit CSV trail** — every action (`added`, `inside-bottom`, `fallback-above`, `side-right`, `flagged-no-slot`, `skipped-decorative`, `added-smartart-icon`, `skipped-descr-only`, …) is logged; [`SKILL.md`](SKILL.md) lists them all.
11. **Safe re-runs** — captioner shapes carry a content-hash name. A run on an already-captioned deck is refused (exit 4) unless `--update-existing`, which replaces the old captions. A run that would rebuild over a captioned deck you edited is refused (exit 7) and keeps your copy.
12. **Per-slide correction loop** — `fix_captions.py` turns a reviewer's plain-language notes into in-place fixes (resize, reposition, restyle, retext) by slide number, each re-checked with the same gate as `verify.py`, with `--dry-run` preview and `--verify` re-scan.

## What captioner does NOT do

- Write alt-text unless asked (`--write-descr` or `--descr-only`), or overwrite alt-text a deck already has. The one exception is alt-text that is only a file name or Office's automatic text, replaced when you pass `--replace-autogen-descr`.
- Certify WCAG conformance, or verify that the alt-text it authors is *correct* — it populates the field for images that lacked one; a human should review the wording. Pair it with a full alt-text review for WCAG 2.1 AA conformance.
- Read off chart values — captions identify *what the picture is*, not what its data says.
- Modify embedded charts, the slide master, or any non-Picture shape.
- Process `.ppt` legacy format (python-pptx supports `.pptx` only).

## Reliability

What backs each run is the verification gate, not a track record. One gate, shared by the placer, `verify.py` and `fix_captions.py`, checks every caption for seven defect classes in 2D coordinates: text overlap, footer intrusion, caption inside a picture, caption on caption, text overflow at the real font size, a band caption burying a small picture, and off-slide. With `--descr` (automatic after `--descr-only`), an alt-text gate confirms every picture has usable alt-text or a decorative mark; a file name does not count. `verify.py` exits non-zero on any defect. Source decks are never changed, and every run writes a per-deck audit CSV.

The tests are held to the same standard. `tests/mutation_check.py` injects 17 defects the suites exist to prevent (among them: a caption allowed to overlap text, an edited output rebuilt over, a file name counted as alt-text, a corrected re-run bringing a file name back, an alt-text-only run failing its own gate, the placer and verifier disagreeing) and requires the matching suite to go red and name the check that caught it.

## License

MIT — see [`LICENSE`](LICENSE). Copyright (c) 2026 Jake Benhart.

## Citation

```bibtex
@software{benhart_captioner_2026,
  author  = {Benhart, Jake},
  title   = {Captioner: pedagogical-clarity captions for PowerPoint decks},
  year    = {2026},
  version = {0.6.2},
  url     = {https://github.com/jbenhart44/captioner}
}
```
