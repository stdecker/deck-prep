# deck-prep

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25161242.svg)](https://doi.org/10.5281/zenodo.25161242)

A Claude skill that builds slide decks for research talks from your own material (manuscript, abstract, results, figures, analysis code) on whatever template you have to use. It stops at a storyboard for your approval, then makes figures, writes speaker notes and ends with a review sheet that shows every slide with its notes, sources, open placeholders and layout problems.

## How it's organized

A deck is four separate inputs, so any one can change without redoing the others:

- **Template**, the look. Profile an existing .pptx/.potx (lab, institution, conference) or design a new one from a short brief. Works with layout-based templates and with "slide-library" templates whose design lives in example slides (cloned and filled, formatting kept). Profiles include a matplotlib style and CSS tokens so figures match the theme.
- **Arc**, the storyboard shape. Built in: conference talk, lightning talk, seminar/job talk, lab meeting, committee meeting, journal club, lecture. You can derive new ones from an example deck you like.
- **Venue**, a meeting's rules: time, aspect ratio, required disclosure slide, mandated template.
- **Content**, your material. Nothing is invented. Gaps become highlighted `[placeholders]`.

The deck itself is a YAML spec. The .pptx and PDF are rendered from it, so switching templates (new job, a conference's mandated template) means rebuilding, not re-typing.

## Contents

- `SKILL.md`, the workflow
- `scripts/template_profile.py`: profile a template (layouts, role map, theme colors and fonts, safe area, contrast); writes `palette.mplstyle` and `tokens.css`
- `scripts/design_template.py`: new template from a YAML brief (colors, fonts, logo, footer, aspect)
- `scripts/build_deck.py`: deck spec → .pptx on any profiled template; `--sampler` previews a template
- `scripts/library.py`: pattern analysis and clone-and-fill for slide-library templates
- `scripts/render.py`: PDF via LibreOffice, thumbnails, checks, `review.html`
- `scripts/check_deck.py`: text overflow and collisions (measured with installed fonts where possible), off-slide and safe-area violations, dense slides, open placeholders, missing notes, timing
- `scripts/arc_from_deck.py`: draft arc from an example deck
- `references/deck-spec.md`: spec format
- `references/arcs/`: built-in arcs and the arc format
- `references/profiles.md`: template, venue and arc profile formats and folder layout
- `references/slide-craft.md`: defaults for headlines, text, figures, notes and accessibility

## Your library

Templates, venues and custom arcs live outside the skill in `~/.claude/deck-templates/` (or `$DECK_TEMPLATES_DIR`), so you can update the skill without losing them and share the folder with a lab.

## Requirements

- Python 3 with `python-pptx`, `PyYAML`, `Pillow` (`pip install python-pptx pyyaml pillow`)
- LibreOffice for PDF and thumbnails; `pdftoppm` (Poppler) or PyMuPDF for thumbnails
- Optional companion skills: `lgtm`, `beep-boop-not` (prose and speaker notes), `cite-check`, `dataviz`, `pub-figure` (mechanism figures), `conference-abstract`, `docx`/`pdf` for reading source material. Everything degrades gracefully without them.

## Install

```bash
git clone <this repo> ~/.claude/skills/deck-prep
```

## Status

Tested on a designed 16:9 layout template, a .potx copy of it, and a third-party slide-library template (13 example slides, no layouts) with a 13-slide deck covering every pattern. Output decks open without repair in PowerPoint 365 and render the same there as in LibreOffice. Google Slides and HTML output aren't built yet.

## License

Copyright (C) 2026 Stephen Decker

Licensed under the GNU General Public License v3.0. See [LICENSE](LICENSE).

You may use, modify and redistribute this, including commercially. Derivative
works must carry the same license and keep this notice, so the credit and the
freedoms travel together.
