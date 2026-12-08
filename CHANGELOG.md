# Changelog

All notable changes to captioner are documented here. Format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/); this project
adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.6.2] - 2026-12-08

### Changed

- **`fix_captions.py --text` now corrects the alt-text too.** Before, it changed the caption on
  the slide and left the picture's alt-text saying the old caption, so the two layers disagreed. The
  alt-text is updated only when it was written from the old caption (the old caption minus its
  category prefix). A person's own alt-text, a decorative mark, or no alt-text at all is left alone,
  and the output says which. `--dry-run` reports what would change. Two new checks in
  `tests/test_gate.py` (16 now) and two new mutants (17 of 17 caught).

## [0.6.1] - 2026-12-07

### Fixed

- **Fixing a description by editing `captions.json` and running again kept the file name.** A
  re-run in the same work folder starts from the source deck, which still carries its original
  alt-text (often a file name). That original was compared with what captioner wrote last time,
  read as a person's edit, and kept, so verify then failed (exit 6). Alt-text that still equals what
  the source had at the last run is now treated as the unchanged source, so it is replaced as on the
  first run; a person's own alt-text is still kept. Present since alt-text writing was added in
  v0.3.0; found while building a demo. New test `test_rerun_same_folder_after_caption_edit` (fails on
  v0.6.0, passes now) and a 15th mutant.

## [0.6.0] - 2026-12-07

Fixes from an independent review of the whole tool. Exit codes and two defaults change, so this is
a minor release.

### Fixed

- **The alt-text-only path failed its own gate.** `apply_captions.py --descr-only` then
  `verify.py --descr` exited 5 and reported every picture as a missing caption. An alt-text-only run
  now writes a `skipped-descr-only` audit row per picture; `verify.py` treats those as intended and
  checks alt-text for that deck automatically, even without `--descr`.
- **File-name alt-text counted as covered.** Alt-text such as `red.png` (python-pptx and many tools
  write the file name) or Office's "Description automatically generated" was kept and passed the
  gate, so a run on such a deck authored nothing. It is now kept as `descr-preserved-autogen`,
  reported on its own line with a pointer to `--replace-autogen-descr`, and `verify.py --descr` does
  not count it as covered (exit 6). SKILL.md Step 1b now recommends the flag.
- **SKILL.md ran its scripts from a path an installed user does not have**
  (`$CLAUDE_PROJECT_DIR/.claude/skills/captioner`). Every command now uses `${CLAUDE_SKILL_DIR}`.
- **Deleting the download removed the skill.** The README said the unzipped folder could be deleted,
  but `install.sh` symlinked to it. The installer now copies a release download and links only a git
  checkout, and says which it did.
- **A re-run silently lost hand edits and `fix_captions.py` corrections**, although the docs
  promised they were kept. A re-run rebuilds the output from the source deck. If the output changed
  after captioner wrote it, apply now keeps a dated copy (`<deck>_captioned.edited-<time>.pptx`),
  writes nothing, and exits 7; `--overwrite-output` rebuilds anyway. The visible-caption "edit-aware"
  code that no documented flow reached is removed, and the docs no longer promise it.
- **`verify.py` and `fix_captions.py --verify` disagreed.** Each script had its own copy of the defect
  rules. There is now one gate, `_geometry.caption_gate_defects`, used by both and by apply just
  before it writes a caption (at the font size it writes, so a large `--font-size` can no longer
  produce a caption verify fails). Caption presence is checked by the image hash in the shape name,
  so a `--text` correction counts as edited, not missing. `--move bottom` renames the caption to a
  band caption (and moving out renames it back). "No matching caption" now exits 2, as documented.
  The gate adds an off-slide pattern, S.
- **The printed counts and `coverage_report.csv` undercounted placed captions.** `inside-bottom`,
  `side-right` and `side-left` were not counted, `flagged-self-check-overflow` was missing from the
  gaps, and a dry-run no-slot row was counted as placed. One function (`tally_actions`) now feeds
  every count.
- **A picture repeated on four or more slides was marked decorative for screen readers.**
  Repetition still suppresses the visible caption, but no longer the alt-text.
- **Docs contradicted the code** (action names never emitted, placement order, test counts, update
  steps, the `_captioned` warning naming the wrong file). README and SKILL.md were checked against
  the code and `--help`.
- **Install assumed bare `pip`.** The README now separates download, install and packages, uses
  `python3 -m pip`, covers `externally-managed-environment`, and says Windows is untested.
- CSV and JSON files are written and read as UTF-8 on every platform.

### Changed

- **Spell-check and date/template QC are off by default.** Pass `--spellcheck` or `--dateqc`.
  `pyspellchecker` is now optional. `--quick`, `--no-spellcheck` and `--no-dateqc` are still
  accepted and do nothing. The course-specific known-misspelling list is now empty.
- SKILL.md is about half its former size; version history lives here only. README defers to the one
  flag table in SKILL.md.
- About 370 lines of unreachable code removed from `apply_captions.py`, `_geometry.py` and
  `fix_captions.py` (functions with no caller anywhere in the repository).

### Added

- `tests/test_gate.py` (13 checks): apply, verify.py and `fix_captions.py --verify` agree, on the
  bundled deck.
- New checks in `test_descr_writer.py`, `test_placement.py` and `test_rerun.py` for each fix above;
  `mutation_check.py` now injects 14 defects (8 new; the retired hand-edit mutant removed) and all
  are caught. CI runs `test_gate.py` too.

## [0.5.0] - 2026-10-19

### Changed

- **A re-run never duplicates captions.** `apply_captions.py` now refuses a deck that already holds
  captioner shapes unless `--update-existing` is passed: it prints the shape count and the flag,
  writes no deck and no audit CSV for that deck, and exits 4.
  Before, the same run silently added a second set of captions.

### Fixed

- **`--update-existing` left in-picture band captions behind.** Shapes named `captioner_capband_`
  were not stripped, so each update added another copy. They are now stripped like ordinary captions,
  and kept when a person has edited them.
- **The mutation check could report a mutant caught on the exit code alone.** A check counted as
  "named" if its name appeared anywhere in the output, and check names also appear on PASS lines. A
  name now counts only on a FAIL line or a traceback line. Proven with a control mutant whose
  expected check stays green: the new harness reports it MISSED, the old one reported it caught.
- **SKILL.md described video wrongly** ("skipped silently"). Measured: a video's poster frame is
  captioned like a picture. The edge-case table now says so.

### Added

- **`tests/test_rerun.py`** (10 checks): a real extract → apply run on the bundled deck, a second run
  on its own output (refused, nothing written), the same run with `--update-existing` (same caption
  count, no duplicates), and band-caption counting, removal, and keeping a band caption a person edited.
  Three new mutants (7/7 caught). CI
  runs it on Linux and macOS, Python 3.9 and 3.12.

## [0.4.0] - 2026-10-19

Minor release: proof, not features. No behaviour change in any script.

### Added

- **`tests/test_placement.py`** — 15 regression checks for the placement and safety logic that had
  only been tested locally: 2D obstacle clearance, full-rect body obstacles, every text frame as an
  obstacle (captioner's own shapes excluded), caption height growth, the pre-write invariant
  predicates (text overlap, in-picture, off-slide), and edit-aware removal on re-run.
- **`tests/mutation_check.py`** — injects four real defects into `scripts/` (overlap treated as
  clear; a hand-edited caption deleted on re-run; hand-edited alt-text overwritten; pre-existing
  alt-text overwritten) and requires the matching suite to fail and name the check that caught it.
  Each script is restored and re-hashed after its mutant runs.
- **Continuous integration** (`.github/workflows/tests.yml`) — all four test files on
  `ubuntu-latest` and `macos-latest`, Python 3.9 and 3.12, on every push to `main` and every pull
  request. None needs Claude Code or a network connection.

### Changed

- README: tests badge, a "run the tests" block in Quick start, the mutation check under
  Reliability, and install commands pinned to v0.4.0.

## [0.3.0] - 2026-07-19

Minor release. Captioner can now write WCAG alt-text (the OOXML `descr`
attribute consumed by screen readers) in addition to the visible on-slide
captions, and asks for the deck's subject context up front so both are
domain-accurate. Alt-text authoring is opt-in and preserves any alt-text a
deck already has.

### Added

- **WCAG alt-text engine (`--write-descr`).** For every enumerated picture,
  captioner writes the OOXML `descr` attribute when the image has none,
  **preserves** any pre-existing alt-text untouched (never overwrites — the
  default is preserve-by-default), and marks decorative images with
  PowerPoint's native `adec:decorative` extension so screen readers skip them.
  A per-picture `descr` audit CSV records the prior value, new value, and the
  action taken (`descr-authored` / `descr-preserved-pre-existing` /
  `descr-decorative-marked`) for every image. Written by the new shared
  `scripts/_descr_writer.py`, which re-resolves the live slide element on
  every write so values persist to the saved `.pptx`.
- **`--descr-only`** mode writes alt-text and adds no visible caption boxes;
  **`--replace-autogen-descr`** opts in to replacing only narrowly-matched
  tool-autogenerated placeholder alt-text (e.g. a bare image filename or a
  "Description automatically generated" string), still never touching
  human-authored alt-text.
- **`verify.py --descr` coverage gate.** A third independent gate asserting
  every picture is covered — either carrying a non-empty `descr` or marked
  decorative — reporting captioner-authored vs. preserved-pre-existing
  distinctly, and exiting non-zero (code 6) on any uncovered picture.
- **Domain-context prompt.** `extract_images.py` now asks for a one-line
  subject context (course/topic) at the start of an interactive run when
  `--context` is not supplied, so authored captions and alt-text are
  domain-accurate; scripted/non-interactive runs are unaffected
  (`--no-context-prompt` suppresses it).

### Changed

- `apply_captions.py` handles alt-text ahead of the decorative/no-caption
  placement skips, so full-bleed and no-slot pictures still receive `descr`.
- `install.sh` now announces the exact path it will symlink and any pre-existing
  target it will remove **before** acting, skips the removal entirely when the
  target already links to this checkout (routine updates print "nothing to do"),
  and checks all four dependencies (python-pptx, lxml, Pillow, pyspellchecker)
  individually instead of only python-pptx.
- Documentation now states plainly what files captioner reads and writes, adds
  an "updating to a new version" flow, and makes explicit that the tool works
  across every academic discipline via the `--context` prompt (no field taxonomy).
- Documentation and examples generalized; no functional change to the scripts.

### Notes

- Alt-text authoring does not, on its own, certify WCAG 2.1 SC 1.1.1
  compliance; it authors one attribute for the images that lack it and
  respects decorative marking. The correctness of authored alt-text text is
  not independently verified — review before relying on it.

## [0.2.5] - 2026-06-24

Minor release. A per-slide correction tool closes the review loop: after a deck is captioned, a reviewer's plain-language notes ("slide 5's box is too big", "slide 12's caption overlaps the photo", "slide 3's caption is wrong") become surgical, in-place edits.

### Added

- **`fix_captions.py` — per-slide, in-place corrections.** Edits ONLY the named caption
  shapes on the named slides — no re-extract, no re-reading images, no re-captioning the
  rest of the deck. Backs the deck up to `<deck>.pptx.bak.pptx` before the first write.
  Four families of fix: **resize** (`--shrink-box`, `--height`/`--width`), **reposition**
  (`--move below|above|left|right|bottom`, `--nudge-x/-y`), **restyle** (`--font-size`,
  `--font-color`, `--italic`, `--font-name`, `--bg-color`, `--border-color`), and **retext**
  (`--text`). Multiple `--slide N` groups run in one command; target a specific caption with
  `--which N` or `--hash`.
- **Defect-checked corrections.** Every geometry change is re-checked against the same 2D
  obstacle model the placer and `verify.py` use; a change that would create a defect is
  refused and reported (override with `--force`). `--dry-run` previews; `--verify` re-scans
  the saved deck and exits 4 if any placement defect remains.
- **100% transparent caption card** via `--bg-color ""` / `--border-color ""` — both the
  fill and the border become a true `noFill` (not white), for slides where the card clashes
  with the background.
- **Documented iteration loop** in `SKILL.md`: a "review note → fix" table and the
  preview → apply → re-verify cycle, including the limits that need a manual slide edit
  (image-baked text, caption correctness, pictures with no clean slot).

## [0.2.4] - 2026-05-30

Minor release. Smarter, smaller, less intrusive placement — captions stay with their picture and never dwarf or drift over content.

### Added

- **Repeated-background suppression** (`--bg-repeat-threshold`, default 4): an identical
  image appearing on N+ slides (a full-slide template texture) is detected, left
  uncaptioned, AND excluded from the placement-obstacle set — so a full-bleed background
  no longer blocks the real pictures on those slides.
- **Icon-proportional SmartArt captions**: the icon-caption font scales with the icon
  (5pt for tiny icons up to 8pt) and the box hugs the text, so a caption never dwarfs a
  small icon. Icon captions skip + flag rather than overlap a neighbour on dense strips.
- **Small in-picture band captions** (`BAND_FONT_PT`): the bottom-of-picture band renders
  small (a thin strip), overlapping as little image as possible and fitting tight spots.

### Changed

- **Placement order** is now below → small in-picture band → above/beside → skip. The band
  is preferred over above/beside so the caption stays *with* its picture instead of drifting
  up into title/body text.

### Fixed

- **Text-obstacle sizing is font- and line-break-aware.** The visible-text region of a
  title/text box now counts explicit line breaks and scales by font size, so a multi-line
  or large-font title is covered correctly instead of being under-measured as one line
  (which previously let a caption land on a title's lower lines). `verify.py` uses the same
  sizing, so the gate enforces it.

## [0.2.3] - 2026-05-29

Minor release. Text-aware placement: captions are guaranteed never to cover text.

### Added

- **`TEXT-OVERLAP` is now a first-class placement check** in both the auditor and
  `verify.py` (which gains a five-pattern gate: text-overlap, footer, in-picture,
  caption-caption, missing-caption, with distinct non-zero exit codes).
- **Bottom-of-picture band fallback** (`inside-bottom`): when no slot outside the
  picture clears the surrounding text, the caption is placed in the picture's own
  bottom strip (constrained to the picture width) rather than over text or skipped.

### Fixed

- **Captions no longer cover text in plain text boxes / auto-shapes.** The obstacle
  model previously saw only placeholder text (title/body); it now treats *every*
  text frame as a 2D obstacle. Obstacles are narrowed to each shape's estimated
  visible-text region (anchor-aware) so a caption below a tall title's text is not
  falsely blocked by the title's empty box.
- **Auto-sized caption height is accounted for**, so a multi-line caption no longer
  grows onto a neighbouring caption or label.
- **The own picture is identified by geometry, not `pic_id`.** `iter_slide_pics`
  can assign the same `pic_id` to multiple pictures on a slide, which previously let
  a caption land inside a *different* picture stacked nearby.

### Verification

- Across a 49-deck production corpus: 0 text-overlap, 0 caption-in-picture, 0
  caption-caption, 0 off-slide, 0 footer defects. Confirmed by an independent
  adversarial cross-check using separate overlap math.

## [0.2.2] - 2026-05-19

Patch release. One placement improvement on top of v0.2.1.

### Fixed

- **Caption for picture-N no longer lands inside picture-M on multi-picture
  slides.** Every other picture's vertical band on the slide is now part of
  the caption placement obstacle list (the caption's own picture is filtered
  out by `pic_id` so it can still anchor adjacent). On a 49-deck production
  corpus, `FULLBLEED-OVERLAY` audit rows dropped 31 → 19 with this change.

### Behaviour notes

- The caption count placed per deck may drop slightly compared to v0.2.1 when
  a slide has two large pictures whose vertical bands cover most of the slide
  — captions that previously landed inside the neighbouring picture are now
  correctly skipped, surfaced as `overlay-fullbleed` or `flagged-no-slot`
  audit rows for human review.

## [0.2.1] - 2026-05-19

Placement-quality release. Five real-deck failure patterns surfaced by user review of v0.2.0 output are now prevented in placement and surfaced explicitly in the audit. SmartArt-icon caption placement inherits the same guarantees as the main caption path.

### Fixed

- **Body / subtitle overlap (Pattern A)** — caption placement now considers BODY, SUBTITLE, CONTENT, OBJECT placeholders with visible text as obstacles, not just TITLE/CENTER_TITLE. The Fix-A obstacle filter is unified with the title check via `_clear_all_obstacles(c_top, c_h, obstacles)` so future obstacle classes plug in cleanly.
- **Footer abutment (Pattern B)** — new `FOOTER_CLEARANCE_EMU` constant (default 91 440 EMU ≈ 0.10 in) reserves a visible gap between the caption bottom and the master/layout footer band. (This entry once named a `--footer-clearance-emu` CLI flag; no such flag shipped. The value is the constant in `_geometry.py`.) The constant is applied to all four uses of `footer_limit` in the placement block (the v0.2.0 patch missed one site, which caused caption-top regression on full-bleed pictures).
- **Full-bleed picture overlay (Pattern C)** — replaces the area-ratio heuristic with deterministic no-clean-slot detection: if the picture leaves no room above OR in the clean-below band, the caption is **skipped** and a `overlay-fullbleed` audit row is emitted with the picture's slide-clamped visible-coverage for human review. No magic threshold; no silent overlay on the picture body.
- **Caption text overflow on narrow pictures (Pattern D)** — caption box now widens (up to slide width) to fit the caption text in ≤2 lines. Never truncates the caption (truncation would diverge the displayed text from the accessibility metadata). Widening events surface as informational audit rows.
- **Caption–caption overlap on multi-picture slides (Pattern E)** — placement tracks previously placed captions on the same slide and rejects candidate positions that would collide. When no clean slot exists, the second caption is **skipped** with an explicit `flagged-no-slot` audit row (never a silent fallback). Includes a horizontal-nudge attempt when only a single nearby caption is in the way.
- **SmartArt-icon caption parity** — the per-icon placement path now inherits Fix-B footer clearance + Fix-D widening + caption-caption obstacle registration, so SmartArt icon captions no longer abut the footer or overflow narrow boxes.

### Added

- `scripts/_geometry.py` — shared geometry helpers (`slide_footer_top`, `slide_title_rect`, `slide_body_obstacle_bands`, `_clear_all_obstacles`, `visible_coverage`, `FOOTER_CLEARANCE_EMU`, `MIN_CAPTION_HEIGHT`, `MIN_CAPTION_WIDTH_EMU`, `EMU_PER_CHAR_DEFAULT`) so apply / verify (and an external auditor, if you have one) agree on band thresholds and clearance constants.
- `verify.py` extended with Pattern B (footer-abutment) and Pattern C (caption-inside-picture) coordinate checks. Audit rows with `action='overlay-fullbleed'` or `flagged-no-slot` are treated as known-skipped (intentionally no caption placed), not text-mismatch failures.

### Changed

- The audit-row CSV writer now unions the field names across all rows (not just the first), so issue-specific columns (e.g. `visible_coverage` on `overlay-fullbleed` rows) round-trip cleanly.
- `--height-emu` is now an *advisory* initial height; Fix-D may widen the box and `MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT` grows it vertically as needed.

### Known limits

- The `EMU_PER_CHAR_DEFAULT = 114 000` heuristic for caption-text overflow detection is conservative for 10 pt italic Calibri but unvalidated across other fonts. (This entry once named a `--chars-per-emu` override; no such flag shipped. The value is the constant in `_geometry.py`.) Long unbreakable tokens (URLs, compound proper nouns) can still overflow even with widening.
- Vertical-only obstacle checking is the v0.2.1 contract — a narrow centered subtitle plus a right-side caption may trigger false-positive avoidance. 2D box-intersection is on the roadmap for a future release.

## [0.2.0] - 2026-05-19

Correctness + QC release. Caption output for decks **without** placeholder-
hosted or group-nested pictures is unchanged; decks that use picture
content-placeholders now get captions they previously missed.

### Fixed
- **Picture enumeration** moved off python-pptx `shape_type == PICTURE` to a
  raw-OOXML `<p:pic>` walk (`scripts/_oxml_pics.py`). python-pptx types a
  picture content-placeholder (`<p:pic>` with `<p:ph type="pic"/>`) as
  `PLACEHOLDER`, not `PICTURE`, so the old walk silently skipped every
  placeholder-hosted picture (observed on a real deck where only ~8% of
  pictures were seen). The new walk also captures group-nested pictures, and
  extract/apply/verify now enumerate an identical population. `<mc:Choice>`
  branches are de-duplicated; linked images without `r:embed` are skipped and
  logged. The SHA-256 image hash and `captions.json` key format are
  byte-unchanged — existing reuse indexes still match.
- **Caption placement**: placeholder-inherited geometry is now resolved (was
  landing off-slide at a degenerate position); captions are clamped fully
  on-slide and kept clear of footer and title placeholders wherever a valid
  slot exists.

### Added
- **Default-on QC**: a whitelist-aware spell-check plus a date / doubled-word
  / leftover-template scan now run on every apply (flag-only — never edits a
  `.pptx`). New `qc/<deck>_spellcheck.csv` and `qc/<deck>_qc.csv`.
- `--quick` (captioning only, skip all QC), `--no-spellcheck`, `--no-dateqc`.
- Suspected proper-noun misspellings are tagged `verify_name` so the spelling
  can be web-verified before being presented as a correction.
- Plural-of-acronym suppression (e.g. `NPVs`, `KPIs`) + expanded whitelist.

### Changed
- QC artifacts live in their own `qc/` directory; dry-run writes
  `audit/<deck>_audit_dryrun.csv` so it can never overwrite a real audit.
- Missing `pyspellchecker` is now a loud failure (banner, marker file, exit
  code 3) instead of a silent skip, because QC is default-on. `pyspellchecker`
  added to `requirements.txt`.
- `--spellcheck` is retained as an accepted no-op (QC is default-on).

## [0.1.1] - 2026-05-15

Documentation-only release. No code or behavior changes; captioning output
is byte-identical to 0.1.0.

### Changed
- README and project landing page now describe only shipped capabilities.
  The speculative "Roadmap" / "Extending captioner" sections (forward-looking
  feature ideas, including a prospective `--descr` mode and PyPI packaging)
  were removed so every documentation surface conveys one consistent message.

## [0.1.0] - 2026-05-14

First public release. Built and hardened across a production run of 1,132
captions over 32 PowerPoint decks.

### Added
- Core workflow: extract pictures + SmartArt icons from `.pptx`, generate
  brief subject-identifying captions, apply as visible italic text boxes,
  verify placement, emit a per-deck audit CSV.
- Recursive group-shape traversal — pictures nested inside group shapes are
  captioned.
- `--dry-run` mode — emits the audit CSV without modifying any `.pptx`.
- Idempotent re-runs — captioner shapes carry a `captioner_caption_<hash>`
  name prefix; `--update-existing` strips prior captions before re-applying.
- Configurable styling flags — font name/size/color, white-card background
  fill + border, gap and box-height in EMU.
- Deck-level context flag (`--context`) to bias caption vocabulary.
- White-card background fill (default-on) so captions stay legible on dark
  slide backgrounds, including section dividers.
- SmartArt per-icon captioning — each embedded PowerPoint Icon gets its own
  short caption derived deterministically from the icon's SVG `id` metadata
  (no vision pass). Text-only SmartArts are intentionally skipped.
- Positioning fallbacks — caption goes below the picture by default; falls
  back to above, then to slide-bottom, with the chosen fallback recorded in
  the audit CSV.
- Error handling for corrupt / password-protected decks (logged in the
  manifest, not crashed on).
- Context-hygiene workflow guidance for large multi-deck batches.

### Known limitations
- Does not write the OOXML `descr` alt-text field (the WCAG-canonical,
  screen-reader-consumed attribute). Captioner produces a visible
  pedagogical-clarity layer; pair it with a full alt-text remediation
  workflow for WCAG 2.1 AA conformance.
- `.ppt` legacy format is not supported (python-pptx handles `.pptx` only).

[0.6.2]: https://github.com/jbenhart44/captioner/releases/tag/v0.6.2
[0.6.1]: https://github.com/jbenhart44/captioner/releases/tag/v0.6.1
[0.6.0]: https://github.com/jbenhart44/captioner/releases/tag/v0.6.0
[0.5.0]: https://github.com/jbenhart44/captioner/releases/tag/v0.5.0
[0.4.0]: https://github.com/jbenhart44/captioner/releases/tag/v0.4.0
[0.3.0]: https://github.com/jbenhart44/captioner/releases/tag/v0.3.0
[0.2.5]: https://github.com/jbenhart44/captioner/releases/tag/v0.2.5
[0.2.4]: https://github.com/jbenhart44/captioner/releases/tag/v0.2.4
[0.2.3]: https://github.com/jbenhart44/captioner/releases/tag/v0.2.3
[0.2.2]: https://github.com/jbenhart44/captioner/releases/tag/v0.2.2
[0.2.1]: https://github.com/jbenhart44/captioner/releases/tag/v0.2.1
[0.2.0]: https://github.com/jbenhart44/captioner/releases/tag/v0.2.0
[0.1.1]: https://github.com/jbenhart44/captioner/releases/tag/v0.1.1
[0.1.0]: https://github.com/jbenhart44/captioner/releases/tag/v0.1.0
