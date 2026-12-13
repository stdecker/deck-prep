# Deck spec format

The deck spec (`deck.yaml`) is the source of truth for a deck. The storyboard gets approved as a spec, `build_deck.py` renders it against any template, and edits go back into the spec rather than into the .pptx. Changing the template, venue or output means rebuilding from the same spec.

Paths are relative to the spec file.

```yaml
deck:
  title: Compound A and tumor cell migration
  template: my-lab              # slug in the deck-templates folder, a profile dir, or a .pptx/.potx
  arc: conference-talk          # which arc the storyboard came from (for the record)
  venue: example-meeting-2027   # venue profile slug, if any
  minutes: 12                   # time limit; check_deck compares planned minutes against it
  slide_numbers: true           # only if the template has a slide-number placeholder on its master
  audience: cell biologists, mixed cancer and imaging

slides:
  - id: title                   # short unique id; the review sheet and later edits refer to it
    role: title                 # picks the layout via the template's role map (see below)
    title: Compound A slows tumor cell migration
    subtitle: ["[Presenter name], [Lab]", "Example Meeting 2027"]
    notes: |
      Speaker notes, in the presenter's spoken voice.

  - id: r1
    role: figure
    title: Compound A cut migration speed by **40%** in MDA-MB-231 cells   # the claim, as a sentence
    body: ["n = 8 per group", "Unpaired t-test, p = 0.01"]                     # optional; short
    figure: {path: figs/fig2a.png, caption: "Mean ± SD"}                      # or just figs/fig2a.png
    sources: ["[Lab], unpublished"]                                           # bottom-of-slide line
    evidence: "Fig 2A of manuscript draft v3; stats from analysis/fig2.R"     # review sheet only
    notes: |
      ...
    minutes: 1.5
    review: "Check whether to show individual points"                         # review sheet only
```

## Slide fields

| Field | Meaning |
|---|---|
| `id` | Short unique id. |
| `role` | Slot type: `title`, `section`, `content`, `figure`, `data`, `two-content`, `comparison`, `title-only`, `blank`, `disclosure`, `agenda`, `question`, `acknowledgments`, `closing`, `backup`; slide-library templates add `table`, `quote`, `cards`, `stats`, `process`, `next-steps`. Mapped to a layout or pattern through the template profile's `roles`, with fallbacks. |
| `layout` | Exact layout name. Overrides `role`. Use when the template has a purpose-built layout (e.g., "Data slide – full bleed"). |
| `title` | Headline. For results slides, a full-sentence claim. |
| `subtitle` | String or list of lines. Used on title, section and closing slides. |
| `body` | String or list. A nested list indents one level. `**bold**` works. |
| `figure` / `figures` | Path, `{path, caption}`, or a list of them. Fitted inside the content area without cropping. |
| `table` | `{header: [...], rows: [[...], ...], font_size: 14}` |
| `columns` | List of two (or more) blocks, each with its own `heading`/`body`/`figure`/`table`. Fills a two-content or comparison layout left to right; `heading` goes in the comparison layout's heading slot, or above the column otherwise. |
| `text_fraction` | When text and figure share one content area, the share of width for text (default 0.4). |
| `sources` | String or list. One small line above the footer. |
| `notes` | Speaker notes. |
| `minutes` | Planned time. Summed against `deck.minutes`. |
| `hidden` | `true` for backup slides. They stay in the .pptx but are skipped in the slideshow and the PDF. |
| `evidence`, `review` | Shown on the review sheet only. `evidence` says where each number came from. |

## Slide-library templates

Some templates keep their design in example slides instead of layouts: one blank layout plus a set of sample slides built from free text boxes, cards and charts. `template_profile.py` detects these (`mode: library` in the profile) and records each example slide as a **pattern** with named slots. `profile.md` lists every pattern with its slots, item structure and the template's own usage notes.

A slide in library mode clones its pattern and fills the slots, keeping the template's fonts, colors and spacing. Sample text that isn't filled is removed. Extra fields:

| Field | Meaning |
|---|---|
| `pattern` | Pattern key (or index) from the profile. Overrides `role`. |
| `kicker` | Small label above the title (e.g., "01 · RESULTS"). |
| `subtitle` | Goes in the pattern's `lede` slot (the line under the title). |
| `number` | Section number on divider patterns. Auto-numbered 01, 02… when omitted. |
| `items` | Repeated groups (cards, agenda rows, timeline steps, stat callouts, next-step rows). Each item is a list in slot order, or a dict by slot name (`heading`, `tag`, `body`, `value`, `detail`, `date`, `badge`). Fewer items than the pattern holds removes the unused positions (and warns, since the spacing was designed for the full count). |
| `aside` | The single framed card some patterns have (key takeaway, goal, "what this shows"): a dict or list, like an item. Omit it to remove the card. |
| `figure` | Replaces the pattern's chart or picture area. On patterns without one, takes the body area (split with the body text when both are given). |
| `table` | Fills the pattern's table in place, keeping its style; rows are added or removed to fit. Needs the same number of columns. |
| `slots` | Any slot by name, for slots the fields above don't cover (e.g. `text1`). |
| `deck.footer` | Running footer text on every slide that has one. Page numbers fill automatically. |

`columns` from layout-based specs map onto `items` (`heading`, `body`).

## Placeholders

Write anything unknown as a bracketed placeholder: `[n per group]`, `[PMID]`, `[Presenter name]`, `[FIGURE: assay schematic]`. The builder highlights them yellow in the deck, and the checker and review sheet count them. A missing figure file renders as a labeled placeholder box rather than failing the build.

## What the builder will and won't do

It uses the template's layouts and placeholders and inherits all fonts, colors and sizes from them. The only things it adds are pictures, tables, figure captions (12 pt), the sources line (10 pt) and optional slide numbers, all in theme colors. It doesn't add bullets, shapes, animations or transitions. If a slide needs something the template can't express, say so in the review rather than hand-styling it.
