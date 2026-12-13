# Slide craft for research talks

Defaults for writing and laying out slides. The user's own style, a template's rules or a venue's rules override any of these.

## Headlines
- Default to assertion-evidence for results: the headline is a full-sentence claim ("Compound A cut migration speed by 40%"), and the body is the evidence, usually one figure. Read in order, the results headlines should tell the whole story.
- Topic headlines ("Results", "Figure 2") are fine for title, section, disclosure and acknowledgment slides.
- Two lines at most at the template's title size. The checker flags longer ones.
- Same claim, same words: a finding's wording on its results slide, the summary slide and the abstract should match.

## Body text
- 40 words or fewer of body text on a slide (the checker's default). Anything longer goes in the notes.
- No full sentences in bullets unless the slide is a quote or a definition.
- Stats belong on the slide when the slide shows a comparison: n, test, p or CI. Units on every number.

## Figures for slides
- Redraw paper figures for slides rather than pasting them: bigger fonts (axis labels at least 14 pt on the slide, ticks 12 pt), fewer panels, one comparison per slide, direct labels instead of legends where possible.
- Use the template's `palette.mplstyle` for matplotlib/seaborn and `tokens.css` for HTML/SVG/Anima figures so colors match the theme.
- Export at 2× slide size: a full-width figure on a 13.33 in slide is about 2600 px wide. SVG/EMF are better when the figure is vector.
- Transparent backgrounds, so figures work on light and dark layouts.
- Build complex figures across several slides (reveal one group, then the comparison) by exporting each state as its own image. This is how `pub-figure` animation states map onto slides.
- Schematics: "Schematic, not to scale" when sizes are not to scale.

## Speaker notes
- Write notes as the presenter would say them, in their spoken register: short sentences, contractions, signposting ("So the question was..."). Not the paper's prose.
- About 130 spoken words per minute. A 1.5-minute slide is about 200 words of notes.
- Put the answer to the obvious question in the notes ("If asked about sex differences: all male, see backup 3").

## Accessibility
- Contrast at least 4.5:1 for body text and 3:1 for large text (the template profile reports these).
- Don't encode meaning in red/green alone. Okabe-Ito is the default accent set for designed templates.
- Fonts at 18 pt or larger for body text in rooms; 24 pt or larger is better.
