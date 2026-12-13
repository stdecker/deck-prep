"""Pull the structure out of an example deck as a draft arc.

Usage:
    python arc_from_deck.py <example.pptx> [--minutes 15] [--out draft-arc.md]

Lists each slide's layout, headline, word count, pictures/charts/tables and whether it
has notes, guesses a slot type for each, and writes a draft arc in the format of
references/arcs/_FORMAT.md. The draft is raw: Claude (with the user) generalizes it
into reusable slots, merges repeated results slides into one repeatable slot, and
removes anything specific to the example's content before saving it.
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _pptx_util import open_pres, placeholder_kind  # noqa: E402

TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}


def guess_slot(i, n, title, words, pics, tables, charts, layout):
    t = (title or "").lower()
    lname = layout.lower()
    if i == 1:
        return "title"
    for key, slot in (
        ("disclos", "disclosure"), ("conflict", "disclosure"), ("outline", "agenda"), ("agenda", "agenda"),
        ("acknowledg", "acknowledgments"), ("thank", "closing"), ("question", "closing"), ("summary", "summary"),
        ("conclusion", "summary"), ("take-home", "summary"), ("method", "approach"), ("approach", "approach"),
        ("hypothes", "question"), ("aim", "question"), ("background", "background"), ("introduc", "background"),
        ("future", "next-steps"), ("next step", "next-steps"), ("limitation", "limitations"),
    ):
        if key in t:
            return slot
    if "section" in lname or "header" in lname:
        return "section"
    if pics or charts or tables:
        return "result" if i > n * 0.3 else "background"
    return "content"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--minutes", type=float)
    ap.add_argument("--out")
    args = ap.parse_args()

    prs = open_pres(args.pptx)
    n = len(prs.slides)
    rows = []
    for i, slide in enumerate(prs.slides, start=1):
        title = ""
        words = pics = tables = charts = 0
        for sh in slide.shapes:
            if sh.is_placeholder and placeholder_kind(sh) in TITLE_TYPES and sh.has_text_frame:
                title = sh.text_frame.text.strip().replace("\n", " ")
            elif sh.has_text_frame:
                words += len(sh.text_frame.text.split())
            if sh.shape_type == 13 or (sh.is_placeholder and placeholder_kind(sh) == "PICTURE"):
                pics += 1
            if getattr(sh, "has_table", False) and sh.has_table:
                tables += 1
            if getattr(sh, "has_chart", False) and sh.has_chart:
                charts += 1
        notes = slide.has_notes_slide and bool(slide.notes_slide.notes_text_frame.text.strip())
        hidden = slide._element.get("show") == "0"
        rows.append({
            "n": i, "layout": slide.slide_layout.name, "title": title, "words": words, "pics": pics,
            "tables": tables, "charts": charts, "notes": notes, "hidden": hidden,
            "slot": guess_slot(i, n, title, words, pics, tables, charts, slide.slide_layout.name),
        })

    name = os.path.splitext(os.path.basename(args.pptx))[0]
    visible = [r for r in rows if not r["hidden"]]
    per = (args.minutes / len(visible)) if args.minutes and visible else None
    lines = [
        "---",
        f"name: [arc name, e.g. {name}-style talk]",
        f"derived_from: {os.path.basename(args.pptx)}",
        f"minutes: {args.minutes or '[total minutes]'}",
        f"slides: {len(visible)} visible, {len(rows) - len(visible)} backup",
        "---",
        "",
        "# [Arc name]",
        "",
        "## When to use",
        "",
        "[Talk type, audience, typical length.]",
        "",
        "## Slots",
        "",
        "| # | Slot | Layout role | Minutes | Needs | Notes |",
        "|---|---|---|---|---|---|",
    ]
    for r in rows:
        need = []
        if r["pics"] or r["charts"]:
            need.append("figure")
        if r["tables"]:
            need.append("table")
        if r["words"] > 30:
            need.append(f"text ({r['words']} words in example)")
        mins = f"{per:.1f}" if per and not r["hidden"] else ("backup" if r["hidden"] else "")
        lines.append(f"| {r['n']} | {r['slot']} | {r['layout']} | {mins} | {', '.join(need) or 'headline only'} | example headline: \"{r['title'][:80]}\" |")
    lines += [
        "",
        "## Raw observations (delete after generalizing)",
        "",
        f"- {sum(1 for r in rows if r['notes'])} of {len(rows)} slides have speaker notes",
        f"- Mean body words per slide: {sum(r['words'] for r in rows) / max(len(rows), 1):.0f}",
        f"- Slides with a figure, chart or table: {sum(1 for r in rows if r['pics'] or r['charts'] or r['tables'])}",
        "",
    ]
    text = "\n".join(lines)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"Draft arc written to {args.out}")
    else:
        print(text)


if __name__ == "__main__":
    main()
