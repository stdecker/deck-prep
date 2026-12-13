# Template, venue and arc profiles

All three live outside the skill, in the deck-templates folder: `~/.claude/deck-templates/` by default, or wherever `DECK_TEMPLATES_DIR` points. That keeps the skill shareable. Each person builds their own library, and it survives reinstalling or updating the skill.

```
deck-templates/
  README.md                  copy of the "Folder README" section below
  <template-slug>/           one folder per template
    template.pptx|.potx      the file itself
    profile.json             written by template_profile.py; used by the scripts
    profile.md               human notes: who requires it, rules, quirks
    palette.mplstyle         matplotlib style in the template's colors and font
    tokens.css               CSS variables for HTML/SVG figures
    brief.yaml               only for designed templates: the brief it was built from
  venues/<venue-slug>.md     one file per meeting (format below)
  arcs/<arc-slug>.md         user arcs (format in arcs/_FORMAT.md)
```

Create the folder and its README the first time the skill runs.

## Template profiles

Made by `scripts/template_profile.py`. The script measures; the person fills in `## To fill in` in `profile.md` (who owns the template, required elements, what it forbids). Check the guessed `roles` map in `profile.json` against the layout table and fix wrong guesses by editing `roles`. The builder picks layouts through it.

Re-profile when the template file changes. A conference template from last year's meeting gets re-fetched, not reused.

Contrast lines in the profile use WCAG ratios: 4.5:1 for body text, 3:1 for large text and figure marks. Theme accents that fail 3:1 against the background are fine for fills with outlines but not for thin lines or text.

## Venue profiles

`venues/<slug>.md`, filled from the meeting's speaker instructions (fetch the page; don't fill from memory). Every rule gets its URL. Anything not stated is "not stated".

```markdown
---
venue: [Meeting name and year]
checked: [YYYY-MM-DD]
speaker_info_url: [URL]
template: [template slug if the meeting mandates one, else "none required"]
---

# [Meeting]

## Format
- Talk length and Q&A:
- Session type (oral, flash, symposium):
- Aspect ratio and file format (pptx / pdf / both):
- Slide count limits:
- Upload deadline and method (speaker ready room, portal):
- Presenting on own laptop allowed?:
- Video/animation support:

## Required slides
- Disclosure / COI slide (position, wording):
- Title slide requirements:
- Required logos, acknowledgments or disclaimers:

## Restrictions
- Embargo or unpublished-data rules:
- Photography / recording policy and any "no photo" icon requirement:
- Off-label or commercial-bias rules (CME meetings):

## Notes
```

When the venue mandates a template, profile that template too and point `template:` at its slug.

## Folder README

Put this in `deck-templates/README.md` when creating the folder:

> Slide templates, venue rules and storyboard arcs used by the `deck-prep` skill. One folder per template (made by `template_profile.py`), `venues/` for meeting requirements, `arcs/` for custom storyboard shapes. Safe to copy to a new machine or share with a lab; `profile.json` stores an absolute path to the template file, so re-run `template_profile.py` after moving it.
