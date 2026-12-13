---
name: deck-prep
description: Build a slide deck for a research talk from the user's material (manuscript, abstract, results, figures, analysis code) on any slide template, with generated figures and speaker notes, stopping at a storyboard for approval and ending with a review sheet for a human to check. Profiles existing templates (.pptx/.potx), designs new ones from a short brief, records conference speaker requirements, and offers storyboard shapes (arcs) for conference talks, lightning talks, seminars, lab meetings, committee meetings, journal clubs and lectures, or derives a new arc from an example deck. Outputs .pptx and PDF. Use whenever the user wants slides, a deck, a talk, a presentation or a PowerPoint, wants to turn a paper or abstract into a talk, has a template or a conference slide requirement, or wants a slide template designed, even if they only say "I need slides for lab meeting" or "make a talk from this abstract".
---

# deck-prep

Turn the user's material into a deck on their template, with figures and notes generated for review. The deck spec (`deck.yaml`) is the source of truth; the .pptx and PDF are rendered from it.

Follow `lgtm` throughout: build what was asked, keep the user's claims and framing as stated, don't restyle their template, and raise problems as flags rather than silent fixes. Prose on slides and in notes follows `beep-boop-not` (see step 7 for which register).

## Inputs

A deck combines four independent inputs. Any template works with any arc.

- **Template** is the look. Profiled once, stored in the deck-templates folder.
- **Arc** is the storyboard shape. Built-in arcs are in `references/arcs/`; user arcs go in the deck-templates folder.
- **Venue** is a meeting's rules (time, aspect, required slides, mandated template). Optional.
- **Content** is the user's material.

The deck-templates folder is `~/.claude/deck-templates/` unless `DECK_TEMPLATES_DIR` is set. Folder layout and the profile formats are in `references/profiles.md`. Create the folder with its README on first use.

## Ground rules

- **No invented content.** Every number, n, p value, species, reagent and citation on a slide or in the notes comes from the user's material or a verified source. Anything missing becomes a bracketed placeholder (`[n per group]`, `[PMID]`, `[FIGURE: assay schematic]`). The builder highlights these, and the review sheet lists them.
- **Citations from real sources.** Prefer the user's Zotero library. New citations come from PubMed/Scite searches and go through `cite-check` before hand-off. Preprint-derived values are tagged `(preprint, not peer-reviewed)`.
- **Confidentiality.** Talk material is often unpublished. Don't paste results into outside search tools; search with keywords.
- **Templates are the owner's.** A mandated conference or institutional template is used as is. If it has a real problem (failing contrast, a layout that can't hold a figure), flag it; don't edit it.
- **Others' figures.** Figures reproduced from papers (journal club, background slides) carry their citation in `sources`, and the user decides whether the deck is shared beyond the room.

## Setup check

Run once per machine: `python -c "import pptx, yaml, PIL"` and look for LibreOffice (`soffice`) and `pdftoppm`. If python-pptx is missing, install it with `pip install python-pptx`. Without LibreOffice the .pptx still builds but the PDF and thumbnails don't, so say so and let the user export the PDF from PowerPoint.

## Workflow

### 1. Brief and inventory

Establish talk type, time limit, audience, venue, template, and the material available. Read manuscripts and abstracts with the `docx`/`pdf` skills. Then report in a few lines what's there and what's missing (e.g., "no stats for the 3C comparison", "no presenter affiliation", "no template given").

If the talk comes from an accepted abstract, its wording is the starting point for the headlines (see `conference-abstract`, "Talk").

### 2. Template

Pick one route:

- **Existing template** (.pptx/.potx from the user, a lab, an institution, or a previous deck): check the deck-templates folder for a profile. If there isn't one, run
  `python scripts/template_profile.py <file> --name "<name>"`
  then check the guessed layout roles with the user if any look wrong, and fill in `## To fill in` in `profile.md` from what the user says.
- **Venue-mandated template**: download it from the meeting's speaker page (ask before downloading; give name, source and size), then profile it as above with `kind: conference`.
- **Design a new template**: agree a brief with the user (format in `scripts/design_template.py`'s docstring: name, aspect, colors, fonts, logo, footer, title rule, dark title slides). Ask for institutional colors and logo rather than guessing them. Then run
  `python scripts/design_template.py brief.yaml --out <slug>.pptx`
  and profile the result. Save `brief.yaml` in the template's folder. Render a sampler deck so the user can see the template before any content goes on it. That's a review gate:
  `python scripts/build_deck.py --sampler --template <template dir> --out sampler.pptx` then `render.py` on it.

The sampler works for profiled existing templates too. Use it when a template's layouts are unfamiliar.

The profiler decides how the template gets built:
- **Layout templates** (design in slide layouts and placeholders) fill the layouts.
- **Slide-library templates** (one blank layout plus example slides made of free text boxes, common for templates exported from design tools) clone the example slides and fill their text boxes. Each example slide becomes a pattern with named slots and repeated items; `profile.md` lists them with the template's own usage notes. When the theme colors are stock Office ones the design doesn't use, the palette files take the colors actually used on the slides.

Read the profile's pattern or layout table before storyboarding, because the storyboard picks patterns by what they hold (a 4-step timeline, 3 stat callouts, a chart plus takeaway card).

Report the profile's contrast lines that fail and any layout gaps (e.g., no two-content layout), as a flag.

### 3. Venue (if any)

Fetch the meeting's speaker instructions and fill `venues/<slug>.md` (format in `references/profiles.md`). Don't work from memory or last year's page. If a profile exists and `checked:` is more than a few months old, or is from a previous year's meeting, re-check it. Venue requirements (disclosure slide, slide limits, aspect, embargo) override the arc.

### 4. Arc

Pick an arc from `references/arcs/` or the user's `arcs/` folder, matching the talk type. If the user has an example deck whose structure they like, run
`python scripts/arc_from_deck.py <example.pptx> --minutes <n>`
then generalize the draft with them (merge repeated results slides into one repeating slot, drop content specific to the example) and save it to `arcs/`. Scale slot minutes to the time limit. When the time is short, cut repeats before shrinking slots.

### 5. Storyboard (review gate)

Write `deck.yaml` (format in `references/deck-spec.md`) with every slide's id, role (or pattern), headline, planned content (figure, table, body, items), evidence (where each number comes from), sources and minutes. No speaker notes yet. Present it as a compact table: #, headline, evidence, minutes. Also give total minutes against the limit and the list of figures that need making.

Stop for approval. The order of the results is the talk's argument, and changing it after figures and notes exist means redoing them.

Headline defaults (claims for results, two lines max) are in `references/slide-craft.md`. The user's own wording for findings wins over these defaults.

### 6. Figures

For each figure in the storyboard, pick the route:

- **Existing figure**: re-export at slide size (2× slide width in px, transparent background). If it's a multi-panel paper figure, propose splitting it across slides.
- **Data plot**: from the user's data or analysis code only, following the `dataviz` skill, with `plt.style.use("<template>/palette.mplstyle")`. Slide-size fonts per `references/slide-craft.md`. Keep the plotting script next to the figure so it can be re-run.
- **Mechanism or schematic**: use `pub-figure` when it is installed (its Presentation target exports SVG/PNG, and its mechanism states map onto build-up slides), with `tokens.css` colors. Without it, draw a clean SVG/matplotlib schematic, or leave a `[FIGURE: ...]` placeholder with a one-line description and say which.

Every number on a figure follows the ground rules. Save figures in `figs/` next to `deck.yaml`.

### 7. Write

Fill in body text, notes and sources in `deck.yaml`:

- **Slide text**: short, per `references/slide-craft.md`.
- **Speaker notes** are written as the presenter would say them. Use `beep-boop-not`. If its `references/voice.md` has a spoken or presentation register, use that. If not, use the baseline plus `slide-craft.md`'s notes guidance, and mention once that a spoken register could be added to the voice profile. Notes are about 130 words per spoken minute.
- **Sources**: short form on the slide (Author Year, Journal), full references in a backup slide if the venue or user wants them. Run `cite-check` on the list.

### 8. Build, render, check

```bash
python scripts/build_deck.py deck.yaml --out build/<name>.pptx
python scripts/render.py build/<name>.pptx --spec deck.yaml --profile <template dir>
```

`render.py` writes the PDF, thumbnails, `check.json` and `review.html`. Look at the thumbnails yourself before handing off. Fix objective problems that don't change content (an overflowing body that should use the two-content layout, a low-resolution figure you made, a wrong layout) and rebuild. Anything that changes what a slide says (cutting text to fit, dropping a slide to meet time) is proposed to the user, not done.

The checker measures text with the installed fonts when it can (falling back to an average glyph width), so its overflow and "runs into" findings are close but still estimates. Confirm on the thumbnails. Template text boxes are often sized for one line, so a two-line title colliding with the line below is the most common finding. Report it as a headline to shorten; don't move the template's boxes.

### 9. Hand-off

Give the user the .pptx, the PDF and `review.html` (send them with the file-sending tool if available). In a few lines, say:
- the number of slides and planned time against the limit
- open placeholders, by slide
- anything flagged that you didn't fix, and why
- figures that are placeholders or still need the user's data

Revisions go into `deck.yaml` and get rebuilt; don't hand-edit the .pptx unless the user is doing it themselves. If the user edits the .pptx directly and then wants more changes, ask whether to carry their edits back into the spec or keep working on their .pptx.

## Other entry points

- **Template only** ("design us a lab template", "profile this conference template"): step 2, plus the sampler render.
- **Arc only** ("make a storyboard shape from this deck"): step 4.
- **Storyboard only** ("outline a talk from this abstract"): steps 1, 4 and 5.

Refreshing an existing deck with new data and porting an old deck onto a new template aren't built yet. Say so if asked, and offer to rebuild from a new spec instead.

## Scripts

| Script | Does |
|---|---|
| `template_profile.py` | Profiles a .pptx/.potx: layouts, role map, theme colors and fonts, safe area, contrast; writes `palette.mplstyle` and `tokens.css` |
| `design_template.py` | Builds a new template from a YAML brief |
| `build_deck.py` | Renders `deck.yaml` onto a template into .pptx; `--sampler` previews a template |
| `library.py` | Pattern analysis and clone-and-fill for slide-library templates (used by `template_profile.py` and `build_deck.py`) |
| `render.py` | PDF via LibreOffice, thumbnails, checks, `review.html` |
| `check_deck.py` | Overflow and text-collision estimates, off-slide/safe-area shapes, dense slides, placeholders, missing notes, timing |
| `arc_from_deck.py` | Draft arc from an example deck |
