"""Read a slide template (.pptx/.potx) and write a template profile.

Usage:
    python template_profile.py <template.pptx|.potx> --name "Lab template" [--out-dir DIR]

Writes into DIR (default: <deck-templates>/<slug>/):
    template.<ext>      copy of the source file
    profile.json        machine-readable profile used by build_deck.py and check_deck.py
    profile.md          human profile draft; fill in the "To fill in" fields
    palette.mplstyle    matplotlib style matching the theme colors and body font
    tokens.css          CSS custom properties for HTML/SVG figures (Anima, D3, etc.)
"""
import argparse
import datetime
import json
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _pptx_util import (  # noqa: E402
    contrast,
    default_templates_dir,
    inches,
    open_pres,
    placeholder_kind,
    read_theme,
    slugify,
)

FOOTERISH = {"DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"}
TITLEISH = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
CONTENTISH = {"BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT", "PICTURE", "CHART", "TABLE", "MEDIA_CLIP", "BITMAP"}


def box(shape):
    return {
        "left": inches(shape.left),
        "top": inches(shape.top),
        "width": inches(shape.width),
        "height": inches(shape.height),
    }


def guess_role(name, phs):
    kinds = [p["type"] for p in phs]
    lname = (name or "").lower()
    has_title = any(k in TITLEISH for k in kinds)
    content = [p for p in phs if p["type"] in CONTENTISH or p["type"] == "SUBTITLE"]
    if "CENTER_TITLE" in kinds and ("SUBTITLE" in kinds or not content):
        return "title"
    if any(w in lname for w in ("section", "header", "divider", "chapter")):
        return "section"
    if any(p["type"] == "PICTURE" for p in phs):
        return "picture"
    if "caption" in lname:
        return "caption"
    if not has_title and not content:
        return "blank"
    if has_title and not content:
        return "title-only"
    if len(content) == 1:
        return "content"
    if len(content) == 2:
        return "two-content"
    if len(content) >= 4 and "compar" in lname:
        return "comparison"
    return f"multi-{len(content)}"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("template")
    ap.add_argument("--name", required=True, help="human name for the template")
    ap.add_argument("--out-dir")
    ap.add_argument("--margin", type=float, default=0.3, help="safe-area margin in inches (default 0.3)")
    ap.add_argument("--mode", choices=["layouts", "library"],
                    help="force layout-based or slide-library building (default: detect)")
    args = ap.parse_args()

    slug = slugify(args.name)
    out = args.out_dir or os.path.join(default_templates_dir(), slug)
    os.makedirs(out, exist_ok=True)

    prs = open_pres(args.template)
    sw, sh = inches(prs.slide_width), inches(prs.slide_height)
    theme = read_theme(prs)

    master = prs.slide_master
    master_shapes = []
    footer_top = sh
    for s in master.shapes:
        entry = {"name": s.name, **box(s)}
        if s.is_placeholder:
            entry["placeholder"] = placeholder_kind(s)
            if entry["placeholder"] in FOOTERISH and s.top is not None:
                footer_top = min(footer_top, inches(s.top))
        else:
            entry["kind"] = "picture" if s.shape_type == 13 else str(s.shape_type)
        master_shapes.append(entry)

    layouts = []
    roles = {}
    for i, layout in enumerate(prs.slide_layouts):
        phs = []
        for ph in layout.placeholders:
            k = placeholder_kind(ph)
            if k in FOOTERISH:
                continue
            phs.append({"idx": ph.placeholder_format.idx, "type": k, "name": ph.name, **box(ph)})
        role = guess_role(layout.name, phs)
        decor = [s.name for s in layout.shapes if not s.is_placeholder]
        layouts.append({"index": i, "name": layout.name, "role": role, "placeholders": phs, "decorations": decor})
        roles.setdefault(role, layout.name)

    content_layouts = [L for L in layouts if any(p["type"] in CONTENTISH for p in L["placeholders"])]
    mode = args.mode or ("library" if not content_layouts and len(prs.slides) else "layouts")
    patterns, observed = None, None
    if mode == "library":
        from library import analyze, observed_colors

        patterns, roles = analyze(prs)
        observed = observed_colors(prs)
        for p, sl in zip(patterns, prs.slides):
            if "footer" in p["slots"]:
                footer_top = min(footer_top, inches(list(sl.shapes)[p["slots"]["footer"]].top))

    c = theme["colors"]
    stock = c.get("accent1") == "#4472C4" and c.get("accent2") == "#ED7D31"
    checks = []
    for fg, bg in (("dk1", "lt1"), ("dk2", "lt2"), ("lt1", "dk1"), ("lt1", "accent1"), ("dk1", "accent2")):
        if c.get(fg) and c.get(bg):
            ratio = contrast(c[fg], c[bg])
            checks.append({"text": fg, "on": bg, "ratio": ratio, "aa_body": ratio >= 4.5, "aa_large": ratio >= 3.0})

    ext = os.path.splitext(args.template)[1].lower()
    tpl_copy = os.path.join(out, "template" + ext)
    if os.path.abspath(args.template) != os.path.abspath(tpl_copy):
        shutil.copy2(args.template, tpl_copy)

    profile = {
        "name": args.name,
        "slug": slug,
        "source": os.path.abspath(args.template),
        "template_file": tpl_copy,
        "checked": datetime.date.today().isoformat(),
        "slide": {"width_in": sw, "height_in": sh, "aspect": f"{sw / sh:.3f}"},
        "safe_area": {
            "left": args.margin,
            "top": args.margin,
            "right": round(sw - args.margin, 3),
            "bottom": round(min(sh - args.margin, footer_top), 3),
        },
        "theme": theme,
        "contrast": checks,
        "master_shapes": master_shapes,
        "layouts": layouts,
        "roles": roles,
        "existing_slides": len(prs.slides),
        "mode": mode,
        "stock_theme": stock,
    }
    if patterns is not None:
        profile["patterns"] = patterns
        profile["observed_colors"] = observed
    with open(os.path.join(out, "profile.json"), "w", encoding="utf-8") as f:
        json.dump(profile, f, indent=2)

    accents = [c.get(f"accent{i}") for i in range(1, 7) if c.get(f"accent{i}")]
    text = c.get("dk1") or "#000000"
    bg = c.get("lt1") or "#FFFFFF"
    if observed and (stock or mode == "library") and observed["accents"]:
        # the slides' own colors describe the design better than a stock or unused theme
        accents, text = observed["accents"], observed["text"]
    font = theme["fonts"].get("minor") or "Arial"
    with open(os.path.join(out, "palette.mplstyle"), "w", encoding="utf-8") as f:
        f.write(f"# matplotlib style for template '{args.name}'\n")
        f.write(f"font.family: sans-serif\nfont.sans-serif: {font}, Arial, Helvetica, DejaVu Sans\n")
        f.write("font.size: 14\naxes.titlesize: 16\naxes.labelsize: 14\nxtick.labelsize: 12\nytick.labelsize: 12\n")
        t = text.lstrip("#")  # mplstyle treats '#' as a comment
        f.write(f"text.color: {t}\naxes.labelcolor: {t}\naxes.edgecolor: {t}\n")
        f.write(f"xtick.color: {t}\nytick.color: {t}\n")
        f.write("axes.spines.top: False\naxes.spines.right: False\nlines.linewidth: 2\n")
        f.write("figure.facecolor: none\naxes.facecolor: none\nsavefig.transparent: True\nsavefig.dpi: 300\n")
        cyc = ", ".join(f"'{a.lstrip('#')}'" for a in accents) or "'1f77b4'"
        f.write(f"axes.prop_cycle: cycler('color', [{cyc}])\n")
    with open(os.path.join(out, "tokens.css"), "w", encoding="utf-8") as f:
        f.write(f"/* theme tokens for template '{args.name}' */\n:root {{\n")
        for k, v in c.items():
            if v:
                f.write(f"  --tpl-{k}: {v};\n")
        for k, v in enumerate(accents, start=1):
            f.write(f"  --tpl-accent-{k}: {v};\n")
        f.write(f"  --tpl-text: {text};\n  --tpl-bg: {bg};\n")
        f.write(f"  --tpl-font-heading: '{theme['fonts'].get('major') or font}', sans-serif;\n")
        f.write(f"  --tpl-font-body: '{font}', sans-serif;\n}}\n")

    md = os.path.join(out, "profile.md")
    if not os.path.exists(md):
        with open(md, "w", encoding="utf-8") as f:
            f.write(f"---\nname: {args.name}\nslug: {slug}\nchecked: {profile['checked']}\n")
            f.write(f"source: {profile['source']}\nkind: [institutional | lab | conference | personal | designed]\n---\n\n")
            f.write(f"# {args.name}\n\n## Measured\n\n")
            f.write(f"- Slide: {sw} x {sh} in (aspect {sw / sh:.3f})\n")
            f.write(f"- Fonts: headings {theme['fonts'].get('major')}, body {theme['fonts'].get('minor')}\n")
            f.write("- Colors: " + ", ".join(f"{k} {v}" for k, v in c.items() if v) + "\n")
            sa = profile["safe_area"]
            f.write(f"- Safe area: x {sa['left']}-{sa['right']} in, y {sa['top']}-{sa['bottom']} in\n")
            for chk in checks:
                flag = "" if chk["aa_body"] else ("  (large text only)" if chk["aa_large"] else "  (FAILS contrast)")
                f.write(f"- Contrast {chk['text']} on {chk['on']}: {chk['ratio']}:1{flag}\n")
            f.write(f"- Build mode: {mode}\n")
            f.write("\n## Layouts\n\n| # | Layout | Guessed role | Content placeholders |\n|---|---|---|---|\n")
            for L in layouts:
                phs = ", ".join(p["type"] for p in L["placeholders"]) or "none"
                f.write(f"| {L['index']} | {L['name']} | {L['role']} | {phs} |\n")
            f.write("\nRole map used by build_deck.py (edit `roles` in profile.json if a guess is wrong):\n\n")
            for r, n in roles.items():
                f.write(f"- {r}: {n}\n")
            if patterns is not None:
                f.write("\n## Slide patterns (slide-library template)\n\n")
                f.write("This template keeps its design in example slides, not layouts. build_deck.py clones a pattern "
                        "and fills its slots; unfilled sample text is removed. Fill items/asides by slot name or in order.\n\n")
                if stock:
                    f.write("The theme colors are Office defaults and aren't used by the design; palette.mplstyle and "
                            "tokens.css use the colors observed on the slides: " + ", ".join(observed["accents"]) + "\n\n")
                f.write("| # | Pattern | Role | Slots | Items | Aside | Visual |\n|---|---|---|---|---|---|---|\n")
                for p in patterns:
                    items = (f"{len(p['items'])} x [{', '.join(p['items'][0]['names'])}]" if p["items"] else "")
                    aside = "; ".join("[" + ", ".join(a["names"]) + "]" for a in p["asides"])
                    vis = p["visual"]["kind"] if p["visual"] else ""
                    f.write(f"| {p['index'] + 1} | {p['key']} | {p['role']} | {', '.join(p['slots'])} | {items} | {aside} | {vis} |\n")
                f.write("\nPattern notes (from the template's own speaker notes):\n\n")
                for p in patterns:
                    if p["description"]:
                        f.write(f"- **{p['key']}**: {p['description']}\n")
            f.write("\n## To fill in\n\n- Who requires or owns this template, and where it came from:\n")
            f.write("- Required elements (logo, disclaimer, footer text, title slide wording):\n")
            f.write("- Things the template forbids or the owner dislikes:\n- Notes:\n")

    print(json.dumps({"out_dir": out, "mode": mode, "layouts": len(layouts), "roles": roles,
                      "patterns": len(patterns or []), "contrast": checks}, indent=2))


if __name__ == "__main__":
    main()
