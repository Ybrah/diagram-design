# diagram-office

A companion skill to [diagram-design](../diagram-design/SKILL.md) that puts diagrams into PowerPoint and Word files.

- **Asks before theming.** For each diagram it asks whether to use the target file's theme, diagram-design's default style, or a saved profile, and whether to remember the answer. Nothing is extracted silently.
- **Recommends the diagram type.** It reads the slide or section, shortlists 2–3 of the 54 types that fit the content and the space, and asks you to choose, with a sketch of each ([references/advisor.md](references/advisor.md)).
- **Sizes for readability.** It picks a canvas for the slide placeholder or the Word text width so that labels print at 12pt or more on slides and 9pt or more in documents.
- **Inserts as a picture.** A 3× PNG goes on a new or existing slide, or after a paragraph, replacing a `{{diagram}}` marker, or at the end of a document. It is fitted without cropping and carries alt text. It works with `.pptx`, `.potx`, `.docx` and `.dotx`.

## Scripts

| Script | Purpose |
|---|---|
| `scripts/office_theme.py inspect <file>` | Theme colors and fonts, background (light or dark skin), placement boxes, recommended viewBox |
| `scripts/office_theme.py profile <file>` | Turns the theme into a diagram-design profile in `~/.diagram-design/profiles/`, contrast-checked |
| `scripts/office_prefs.py get\|set\|clear` | The stored style choice: `ask` (default), `extract`, `default`, `profile:<slug>` |
| `scripts/office_insert.py pptx\|docx` | Places the PNG |
| `scripts/test_office.py` | Smoke test |

Requirements: Python 3.10+, `pip install python-pptx python-docx defusedxml Pillow playwright`, then `python -m playwright install chromium`.

## Fork notes

This skill lives in a fork of `cathrynlavery/diagram-design`. It only adds files under `skills/diagram-office/`, so upstream changes merge cleanly: `git fetch upstream && git merge upstream/main`. The Claude Desktop ZIP build (`scripts/build-claude-skill-zip.py`) packages only `diagram-design`; to use this skill in Claude Desktop, zip both skill folders side by side.
