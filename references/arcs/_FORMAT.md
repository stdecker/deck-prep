# Arc format

An arc is a storyboard shape: the ordered slots a type of talk needs, how long each takes, and what each slot has to contain. It says nothing about how slides look (that's the template) or what the rules are at a particular meeting (that's the venue).

Built-in arcs live here. User arcs live in `<deck-templates>/arcs/` and take precedence when names collide. Make a new arc by copying one of these, or by running `scripts/arc_from_deck.py` on a deck whose structure you liked and generalizing the draft.

```markdown
---
name: conference-talk
minutes: 10-15
slides: 10-14
audience: specialists in the session's field, varying sub-specialty
---

# Conference talk

## When to use
One or two sentences.

## Slots

| # | Slot | Role | Minutes | Repeat | Needs |
|---|---|---|---|---|---|
| 1 | Title | title | 0.5 | | title, presenter, affiliation, meeting |
| 2 | Disclosures | disclosure | 0.25 | venue | venue's required wording |
| 3 | Result | figure | 1.5 | 2-4 | one claim headline, one figure |

## Notes on this arc
What makes this shape work, common mistakes, what to cut first when over time.
```

- **Role** is the layout role (`title`, `section`, `content`, `figure`, `two-content`, `comparison`, `title-only`, `disclosure`, `closing`, `backup`).
- **Repeat** is a range for slots that repeat (results), `venue` for slots that exist only when the venue requires them, or `optional`.
- **Minutes** are defaults. Scale them to the actual time limit, and cut repeats before shrinking every slot.
