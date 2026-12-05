---
name: diagram-office
description: Put diagrams into PowerPoint and Word files. Recommends the most relevant diagram type for the content (architecture, flowchart, process, swimlane, sequence, org chart, timeline, steps, quadrant, charts and the rest of diagram-design's 54 types) and asks the user to confirm. Asks whether to use the target .pptx/.potx/.docx/.dotx file's own theme (colors, fonts, background) or another style, and can remember that choice. Sizes the diagram so labels stay readable on the slide or page, then inserts it as a picture on a new or existing slide or at a spot in the document. Use when the user wants a diagram, schema, chart or visual in a deck, slides, presentation, Word document or report, or wants to add diagrams to an existing .pptx/.docx.
license: MIT
metadata:
  version: "0.1"
  depends-on: diagram-design (sibling skill in this plugin)
---

# Diagram Office

Builds a diagram with **diagram-design** (the sibling skill at [`../diagram-design/`](../diagram-design/SKILL.md)) and places it in a `.pptx` or `.docx`. This skill owns the parts diagram-design doesn't cover:

1. the **style decision** for an Office target (ask first),
2. the **type recommendation** (propose, then ask),
3. **sizing** to the slide placeholder or page,
4. **insertion** and **QA** in the Office file.

Diagrams go in as high-resolution pictures (PNG at 3×). They are not meant to be edited as shapes inside Office; to change one, regenerate it.

Scripts are in `scripts/` relative to this file. They need Python 3.10+ with `python-pptx python-docx defusedxml Pillow playwright` and `python -m playwright install chromium`. If an import fails, tell the user the install command and stop.

---

## Step 1: Identify the target

Establish:

- **File**: an existing `.pptx`/`.potx`/`.docx`/`.dotx`, or a new deck/document.
- **Spot**: in a deck, a new slide (position, layout, title) or an existing slide number. In a document, after a given paragraph, replacing a placeholder paragraph such as `{{diagram}}`, or at the end.
- **Output path**: never overwrite the user's file. Write `<name>-diagram.<ext>` next to it unless the user names another path or explicitly asks to replace the original.

Then run:

```bash
python3 scripts/office_theme.py inspect <file>
```

It reports the theme colors and fonts, whether those fonts are installed here, the background (and so the **light** or **dark** skin), and for each slide layout, or the Word text area, the **diagram box** and the **recommended viewBox and type ramp**. Keep this output; Steps 3–5 use it. For a new file there is nothing to inspect: use a 13.333×7.5in slide (viewBox `0 0 1180 488` under a title, presentation ramp) or a 6.5in Word text width (viewBox `0 0 600 372`, standard ramp).

## Step 2: Decide the style. Ask first, never assume

**Do not adopt the target file's theme on your own.** Check the stored preference:

```bash
python3 scripts/office_prefs.py get
```

- `theme: ask` (the default when nothing is stored): ask the user, as below.
- `extract`, `default` or `profile:<slug>`: use it without asking, and say in one line which style you used and that `office_prefs.py set ask` restores the question. If the stored value is `extract` but the target is a new file with no theme, or `profile:<slug>` points at a missing profile, ask instead.

**The question.** Use AskUserQuestion with two questions:

1. *"Which style should the diagram use?"* Options:
   - **Theme of `<file>`**: its colors, fonts and background, so the diagram matches the deck or document. Offer this only when there is a target file. Add the theme's accent color and fonts from `inspect` to the description.
   - **diagram-design default**: the skill's own editorial style, which doesn't match the file.
   - **Saved profile `<slug>`**: one option per profile in `~/.diagram-design/profiles/`, at most two; mention any others in the description.
   - The automatic "Other" covers a website URL, pasted colors, or a folder; route those to diagram-design's `references/onboarding.md`.
2. *"Remember this choice?"* Options: **Ask every time** · **Always in this project** · **Always, all projects**.

**Apply the answer:**

| Choice | Do |
|---|---|
| Theme of the file | `python3 scripts/office_theme.py profile <file> --force` writes `~/.diagram-design/profiles/office-<name>.md` (overwriting the profile from an earlier run on the same file name; pass `--slug` to keep both). Show the user the summary it prints: accent, fonts, skin, and any color that was darkened to pass contrast. That file is the **effective style guide** for this diagram. |
| diagram-design default | The effective guide is `../diagram-design/references/style-guide.md`. This explicit choice satisfies diagram-design's first-time setup gate (its SKILL.md §0); don't ask that question again. |
| Saved profile | The effective guide is `~/.diagram-design/profiles/<slug>.md`. Run the structural check in diagram-design's `references/profiles.md`. |

Read the effective guide directly for this generation. **Never** copy it over diagram-design's installed `style-guide.md`, and never write a `.diagram-design` marker from this skill.

To remember the choice: `office_prefs.py set extract|default|profile:<slug>`, with `--global` for "all projects". "Always in this project" writes `<project>/.diagram-office`. Remember **extract** rather than the generated profile, so that each target file brings its own theme.

## Step 3: Recommend the diagram type and ask

Follow [`references/advisor.md`](references/advisor.md): read the context, check that a diagram is the right form at all, shortlist 2–3 types that fit both the content and the Step 1 box, and ask with sketches. Skip the question only when the user already named the type.

## Step 4: Draw it with diagram-design

Load [`../diagram-design/SKILL.md`](../diagram-design/SKILL.md) and the chosen type's `references/type-*.md`, then follow them, including the philosophy, the complexity budget and the taste gate. Differences for Office output:

- **Canvas:** use the viewBox and type ramp from `inspect` for the chosen layout or page, not the `doc-inline` default. Its `rendered_pt` shows how large the labels will print; never go below the ramp. If the content does not fit the viewBox at that ramp, cut nodes or split the diagram; don't shrink the text. Keep the **width** and treat the height as a maximum: when you are done, trim the viewBox height to the content plus a 40-unit margin (diagram-design's `fit` rule), so no empty band sits between the slide title or paragraph and the diagram. Set the template's `svg { min-width }` to the viewBox width. A deck and a document need separate drawings: never reuse a slide-sized diagram in Word, where its text would print too small.
- **Skin and colors:** use the `recommended_skin` from `inspect`. Make the diagram's `paper` the target background so the picture blends into the slide or page. Keep to 1–2 accent nodes, as diagram-design requires.
- **Fonts:** for a theme profile, use the Office font stacks noted under *Brand palette source* in the profile, with font source `system`, so there are no Google Fonts. If `inspect` said a theme font isn't installed, tell the user that the picture uses the metric-compatible fallback named in the stack.
- **No title inside the diagram:** the slide title or the document caption carries the takeaway, and the PNG export keeps only the diagram SVG. Put the one-sentence takeaway from Step 3 in the slide title, or in `--caption` for Word.
- Save the HTML as `<output-dir>/diagrams/<slug>.html`; it is the source to regenerate from later. Run diagram-design's `scripts/self_check.py --offline <file>` and fix what it reports.

Export the picture with diagram-design's exporter:

```bash
python3 ../diagram-design/scripts/export_png.py <output-dir>/diagrams/<slug>.html <output-dir>/diagrams/<slug>.png 3
```

Look at the PNG before inserting it.

## Step 5: Insert

**PowerPoint:**

```bash
# new slide (default layout "Title Only"); the picture fills the content area, fitted and centred
python3 scripts/office_insert.py pptx --into deck.pptx --out deck-diagram.pptx --image d.png \
    --new-slide --layout "Title Only" --title "Orders reach payment through three services" \
    --position 4 --alt "<one-sentence description of the diagram>"

# existing slide: fills its empty content placeholder, or pass --box X,Y,W,H (inches)
python3 scripts/office_insert.py pptx --into deck.pptx --out deck-diagram.pptx --image d.png --slide 3 --alt "…"
```

Draw the diagram for the box of the layout you insert into; the viewBox in Step 4 comes from that layout's row in `inspect`. A `.potx` works as `--into`; the output is a `.pptx`. Without `--into`, a new 16:9 deck is created.

**Word:**

```bash
python3 scripts/office_insert.py docx --into report.docx --out report-diagram.docx --image d.png \
    --replace-text "{{diagram}}" --caption "Figure 2. Orders reach payment through three services" --alt "…"
```

Use `--after-text "<unique phrase>"` to insert after a paragraph, or `--at-end`. The default width is the full text width; use `--width` to make it narrower. A `.dotx` works as `--into`.

Always pass `--alt`: one sentence saying what the diagram shows, not "diagram".

## Step 6: QA

1. **Picture**: open the PNG. Check that labels are legible at the printed size (`rendered_pt`), nothing is clipped, and the accent is on the focal node.
2. **File**: if the Anthropic `pptx`/`docx` skill is installed, run its `scripts/office/validate.py <out>`.
3. **Rendered page**: with LibreOffice, use `soffice --headless --convert-to pdf <out>`, then `pdftoppm -jpeg -r 110`. Without it, on macOS, `qlmanage -t -s 1600 -o <dir> <out>` renders the first slide or page; to check another slide, insert into a copy that has that slide first. Check that the diagram does not collide with the title or footer, is centred in its area, and that its background matches the slide.
4. Fix and re-export. Report the output path, which style was used, and how to change the stored style preference.

---

## Quick reference

| Task | Command |
|---|---|
| Inspect a target | `office_theme.py inspect <file> [--json]` |
| Theme → profile (after the user chose it) | `office_theme.py profile <file> [--slug s] [--force] [--print]` |
| Style preference | `office_prefs.py get` · `set ask\|extract\|default\|profile:<slug> [--global]` · `clear [--global]` |
| Insert into a deck | `office_insert.py pptx --image … --out … [--into …] (--new-slide … \| --slide N) [--box …]` |
| Insert into a document | `office_insert.py docx --image … --out … [--into …] [--after-text … \| --replace-text … \| --at-end] [--caption …]` |
