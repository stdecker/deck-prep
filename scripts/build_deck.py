"""Build a .pptx from a deck spec and a template profile.

Usage:
    python build_deck.py <deck.yaml> --out <deck.pptx> [--template <slug|profile dir|file.pptx>]

The deck spec format is described in references/deck-spec.md. Paths inside the spec are
relative to the spec file. The template comes from --template, else the spec's
deck.template. A slug is looked up in the deck-templates folder.

Only the template's own layouts and placeholders are used; the builder adds no styling
of its own beyond pictures, tables, figure captions, a sources line and slide numbers.
Bracketed placeholders such as "[n per group]" are highlighted yellow so they are seen
in review. Writes <deck>.build.json next to the output with the layout used per slide
and any warnings.
"""
import argparse
import json
import os
import sys

import yaml
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Inches

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _pptx_util import NS, default_templates_dir, open_pres, placeholder_kind  # noqa: E402
from template_profile import CONTENTISH, FOOTERISH, TITLEISH, guess_role  # noqa: E402
from _render_util import (  # noqa: E402
    add_runs, box_of, delete_shape, fill_text, pin, place_figure, place_table, set_notes, small_text,
)

A = "{%s}" % NS["a"]
TEXT_PREF = ["BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT"]
VISUAL_PREF = ["PICTURE", "OBJECT", "CHART", "TABLE", "BITMAP", "MEDIA_CLIP", "BODY"]
ROLE_FALLBACK = {
    "figure": ["figure", "content", "picture", "title-only"],
    "data": ["figure", "content", "title-only"],
    "closing": ["closing", "section", "content", "title"],
    "disclosure": ["content"],
    "acknowledgments": ["content"],
    "question": ["closing", "section", "title-only", "content"],
    "agenda": ["agenda", "content"],
    "table": ["table", "content"],
    "quote": ["quote", "section", "content"],
    "cards": ["cards", "two-content", "content"],
    "stats": ["stats", "cards", "content"],
    "process": ["process", "cards", "content"],
    "next-steps": ["next-steps", "content"],
    "backup": ["content"],
    "two-content": ["two-content", "comparison", "content"],
    "comparison": ["comparison", "two-content", "content"],
    "section": ["section", "title-only", "title"],
    "title": ["title", "section"],
    "content": ["content", "two-content"],
    "title-only": ["title-only", "content"],
    "blank": ["blank", "title-only"],
}


def resolve_template(arg, spec_dir):
    """Return (template_file, profile dict or None)."""
    cands = [arg, os.path.join(spec_dir, arg), os.path.join(default_templates_dir(), arg)]
    for c in cands:
        if os.path.isdir(c) and os.path.exists(os.path.join(c, "profile.json")):
            with open(os.path.join(c, "profile.json"), encoding="utf-8") as f:
                prof = json.load(f)
            tf = prof.get("template_file")
            if not tf or not os.path.exists(tf):
                tf = next(
                    os.path.join(c, n) for n in os.listdir(c) if n.startswith("template.")
                )
            return tf, prof
        if os.path.isfile(c):
            return c, None
    sys.exit(f"Template not found: {arg}")


def roles_from_prs(prs):
    roles = {}
    for layout in prs.slide_layouts:
        phs = [
            {"type": placeholder_kind(p)}
            for p in layout.placeholders
            if placeholder_kind(p) not in FOOTERISH
        ]
        roles.setdefault(guess_role(layout.name, phs), layout.name)
    return roles


def remove_all_slides(prs):
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        prs.part.drop_rel(sldId.rId)
        sldIdLst.remove(sldId)


def content_items(spec):
    """Ordered content blocks for a slide: each is ('text'|'figure'|'table', payload)."""
    if spec.get("columns"):
        out = []
        for col in spec["columns"]:
            sub = content_items(col)
            out.append(("column", sub, col.get("heading")))
        return out
    items = []
    if spec.get("body"):
        items.append(("text", spec["body"]))
    figs = spec.get("figure") or spec.get("figures")
    if figs:
        for f in figs if isinstance(figs, list) else [figs]:
            items.append(("figure", f))
    if spec.get("table"):
        items.append(("table", spec["table"]))
    return items


def is_library(prs, prof):
    if prof and prof.get("mode"):
        return prof["mode"] == "library"
    has_content = any(
        placeholder_kind(p) in CONTENTISH for layout in prs.slide_layouts for p in layout.placeholders
    )
    return not has_content and len(prs.slides) > 0


def build_library_deck(prs, prof, spec, spec_dir, deck):
    """Slide-library templates: clone and fill example slides (see library.py)."""
    from library import analyze, build_slide

    if not prof or "patterns" not in prof:
        pats, roles = analyze(prs)
        prof = dict(prof or {}, patterns=pats, roles=roles)
    originals = list(prs.slides)
    orig_ids = list(prs.slides._sldIdLst)
    state = {"originals": originals, "section": 0}
    log = []
    for n, s in enumerate(spec.get("slides", []), start=1):
        slide, key, warnings = build_slide(prs, prof, s, n, spec_dir, deck, state, ROLE_FALLBACK)
        if s.get("notes"):
            set_notes(slide, s["notes"])
        if s.get("hidden"):
            slide._element.set("show", "0")
        log.append({"slide": n, "id": s.get("id"), "role": s.get("role"), "layout": key, "warnings": warnings})
    for sldId in orig_ids:
        prs.part.drop_rel(sldId.rId)
        prs.slides._sldIdLst.remove(sldId)
    return log


def finish(prs, log, out, tpl_file):
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    log_path = os.path.splitext(out)[0] + ".build.json"
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump({"template": tpl_file, "slides": log}, f, indent=2)
    nwarn = sum(len(x["warnings"]) for x in log)
    print(f"Built {out}: {len(log)} slides, {nwarn} warnings (see {os.path.basename(log_path)})")
    for x in log:
        for w in x["warnings"]:
            print(f"  slide {x['slide']}: {w}")


def sampler_spec(template, spec_dir):
    """A preview deck: one slide per layout role (or per pattern) in the template, with dummy content."""
    tf, prof = resolve_template(template, spec_dir)
    prs = open_pres(tf)
    if is_library(prs, prof):
        if not prof or "patterns" not in prof:
            from library import analyze

            pats, _ = analyze(prs)
        else:
            pats = prof["patterns"]
        slides = [{"id": p["key"], "pattern": p["key"], "_sampler": True, "notes": p.get("description", "")} for p in pats]
        return {"deck": {"title": f"Sampler: {(prof or {}).get('name', os.path.basename(tf))}", "template": template}, "slides": slides}
    roles = (prof or {}).get("roles") or roles_from_prs(open_pres(tf))
    body = ["First-level point with **bold** text", ["Second-level point"], "[Placeholder shown highlighted]"]
    slides = []
    for role, lname in roles.items():
        s = {"id": role, "role": role, "layout": lname, "title": f"{role}: {lname}", "notes": f"Layout '{lname}' (role {role})"}
        if role in ("title", "section"):
            s["subtitle"] = ["Subtitle line", "Second subtitle line"]
        elif role in ("two-content", "comparison"):
            s["columns"] = [{"heading": "Left heading", "body": body}, {"heading": "Right heading", "body": ["Right column point", "Another point"]}]
        elif role not in ("title-only", "blank"):
            s["body"] = body
            s["sources"] = ["Author et al., Journal 2026"]
        slides.append(s)
    return {"deck": {"title": f"Sampler: {(prof or {}).get('name', os.path.basename(tf))}", "template": template}, "slides": slides}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec", nargs="?", help="deck.yaml (omit with --sampler)")
    ap.add_argument("--out", required=True)
    ap.add_argument("--template")
    ap.add_argument("--sampler", action="store_true", help="one slide per layout role, to preview a template")
    args = ap.parse_args()

    if args.sampler:
        if not args.template:
            sys.exit("--sampler needs --template")
        spec_dir = os.getcwd()
        spec = sampler_spec(args.template, spec_dir)
    else:
        if not args.spec:
            sys.exit("Give a deck spec, or --sampler with --template")
        spec_dir = os.path.dirname(os.path.abspath(args.spec))
        with open(args.spec, encoding="utf-8") as f:
            spec = yaml.safe_load(f)
    deck = spec.get("deck", {})
    tpl_arg = args.template or deck.get("template")
    if not tpl_arg:
        sys.exit("No template: pass --template or set deck.template in the spec")
    tpl_file, prof = resolve_template(tpl_arg, spec_dir)
    prs = open_pres(tpl_file)
    if is_library(prs, prof):
        finish(prs, build_library_deck(prs, prof, spec, spec_dir, deck), args.out, tpl_file)
        return
    remove_all_slides(prs)
    roles = (prof or {}).get("roles") or roles_from_prs(prs)
    layouts = {l.name: l for l in prs.slide_layouts}
    sw, sh = prs.slide_width, prs.slide_height
    safe = (prof or {}).get("safe_area") or {}
    safe_bottom = Inches(safe["bottom"]) if safe.get("bottom") else sh - Inches(0.5)

    num_box = None
    for s in prs.slide_master.placeholders:
        if placeholder_kind(s) == "SLIDE_NUMBER":
            num_box = box_of(s)

    def rp(p):
        return p if os.path.isabs(p) else os.path.join(spec_dir, p)

    log = []
    for n, s in enumerate(spec.get("slides", []), start=1):
        warnings = []
        items = content_items(s)
        role = s.get("role")
        if not role and s.get("layout"):
            role = next((r for r, ln in roles.items() if ln == s["layout"]), None)
        if not role:
            if n == 1:
                role = "title"
            elif s.get("columns"):
                role = "two-content"
            elif items:
                role = "content"
            else:
                role = "title-only"
        lname = s.get("layout")
        if lname and lname not in layouts:
            warnings.append(f"layout '{lname}' not in template; falling back by role '{role}'")
            lname = None
        if not lname:
            for r in ROLE_FALLBACK.get(role, [role, "content"]):
                if r in roles and roles[r] in layouts:
                    lname = roles[r]
                    break
        if not lname:
            lname = prs.slide_layouts[min(1, len(prs.slide_layouts) - 1)].name
            warnings.append(f"no layout for role '{role}'; used '{lname}'")
        slide = prs.slides.add_slide(layouts[lname])

        phs = [p for p in slide.placeholders]
        title_ph = next((p for p in phs if placeholder_kind(p) in TITLEISH), None)
        if s.get("title") is not None:
            if title_ph is not None:
                title_ph.text_frame.text = ""
                add_runs(title_ph.text_frame.paragraphs[0], s["title"])
            else:
                warnings.append("layout has no title placeholder; title dropped")
        sub_ph = next((p for p in phs if placeholder_kind(p) == "SUBTITLE"), None)
        slots = [p for p in phs if placeholder_kind(p) in CONTENTISH and p is not title_ph]
        slots.sort(key=lambda p: (p.left // Inches(1), p.top))
        if sub_ph is None and role in ("title", "section", "closing", "question") and s.get("subtitle") and slots:
            sub_ph = slots.pop(0)
        if s.get("subtitle") is not None:
            if sub_ph is not None:
                sub_ph.text_frame.text = ""
                fill_text(sub_ph.text_frame, s["subtitle"], first=[True])
            else:
                warnings.append("layout has no subtitle placeholder; subtitle dropped")

        reserve = Inches(0.4) if s.get("sources") else 0

        def slot_box(ph):
            x, y, w, h = box_of(ph)
            bottom = min(y + h, safe_bottom - reserve)
            return [x, y, w, max(bottom - y, Inches(0.5))]

        def put(item, ph=None, box=None):
            kind, payload = item
            if kind == "text":
                if ph is not None and ph.has_text_frame:
                    ph.text_frame.text = ""
                    if reserve:
                        b = slot_box(ph)
                        pin(ph, height=b[3])
                    fill_text(ph.text_frame, payload, first=[True])
                    return True
                tb = slide.shapes.add_textbox(*box)
                tb.text_frame.word_wrap = True
                fill_text(tb.text_frame, payload, first=[True])
                return False
            b = box or slot_box(ph)
            if kind == "figure":
                path = rp(payload["path"] if isinstance(payload, dict) else payload)
                cap = payload.get("caption") if isinstance(payload, dict) else s.get("figure_caption")
                if not os.path.exists(path):
                    warnings.append(f"figure missing: {path}")
                    small_text(slide, b, f"[FIGURE: {os.path.basename(path)}]", 20, italic=True, name="Missing figure")
                else:
                    place_figure(slide, path, b, cap, warnings)
            elif kind == "table":
                place_table(slide, payload, b)
            if ph is not None:
                delete_shape(ph)
            return True

        flat = list(items)
        groups = []
        if any(it[0] == "column" for it in flat):
            for ph in sorted(slots, key=lambda p: p.left):
                if groups and abs(ph.left - groups[-1][0].left) < Inches(0.5):
                    groups[-1].append(ph)
                else:
                    groups.append([ph])
            if len(groups) < len(flat):
                warnings.append(f"{len(flat)} columns but the layout has {len(groups)}; columns stacked")
                flat = [si for it in flat for si in ([("text", f"**{it[2]}**")] if it[2] else []) + it[1]]
                groups = []
        assign = None
        if not groups and flat:
            assign, used = [], set()
            for it in flat:
                pref = TEXT_PREF if it[0] == "text" else VISUAL_PREF
                cand = None
                for t in pref:
                    cand = next((p for p in slots if id(p) not in used and placeholder_kind(p) == t), None)
                    if cand is not None:
                        break
                if cand is None:
                    assign = None
                    break
                used.add(id(cand))
                assign.append((it, cand))
        if items and groups:
            for it, grp in zip(flat, groups):
                _, sub, heading = it
                main_ph = max(grp, key=lambda p: p.width * p.height)
                others = sorted((p for p in grp if p is not main_ph), key=lambda p: p.top)
                if heading and others:
                    others[0].text_frame.text = ""
                    add_runs(others[0].text_frame.paragraphs[0], heading)
                    others = others[1:]
                elif heading:
                    # no heading slot: put a bold heading line above the column and shift it down
                    hb = slot_box(main_ph)
                    small_text(slide, [hb[0], hb[1], hb[2], Inches(0.45)], f"**{heading}**", 20,
                               color_theme=MSO_THEME_COLOR.TEXT_1, name="Column heading")
                    pin(main_ph, top=hb[1] + Inches(0.5), height=max(hb[3] - Inches(0.5), Inches(0.5)))
                for extra in others:
                    delete_shape(extra)
                if len(sub) == 1:
                    put(sub[0], ph=main_ph)
                    continue
                b = slot_box(main_ph)
                delete_shape(main_ph)
                step = b[3] // max(len(sub), 1)
                for k, si in enumerate(sub):
                    put(si, box=[b[0], b[1] + k * step, b[2], step])
            for grp in groups[len(flat):]:
                for ph in grp:
                    delete_shape(ph)
        elif items:
            if assign is not None:
                for it, ph in assign:
                    put(it, ph=ph)
                taken = {id(ph) for _, ph in assign}
                for ph in slots:
                    if id(ph) not in taken:
                        delete_shape(ph)
            elif slots:
                # more blocks than slots: split the first slot left-to-right
                ph = slots[0]
                b = slot_box(ph)
                text = [it for it in flat if it[0] == "text"]
                other = [it for it in flat if it[0] != "text"]
                if text:
                    tw = int(b[2] * s.get("text_fraction", 0.4))
                    pin(ph, width=tw)
                    merged = []
                    for _, t in text:
                        merged += t if isinstance(t, list) else [t]
                    put(("text", merged), ph=ph)
                    x0, w0 = b[0] + tw + Inches(0.2), b[2] - tw - Inches(0.2)
                else:
                    delete_shape(ph)
                    x0, w0 = b[0], b[2]
                step = w0 // max(len(other), 1)
                for k, it in enumerate(other):
                    put(it, box=[x0 + k * step, b[1], step, b[3]])
                for extra in slots[1:]:
                    delete_shape(extra)
                warnings.append(f"{len(flat)} content blocks on a {len(slots)}-slot layout; split the slot")
            else:
                warnings.append("layout has no content placeholder; content placed in free area")
                top = (title_ph.top + title_ph.height + Inches(0.2)) if title_ph is not None else Inches(0.8)
                b = [Inches(0.6), top, sw - Inches(1.2), safe_bottom - reserve - top]
                blocks = [si for it in flat for si in (it[1] if it[0] == "column" else [it])]
                step = b[3] // max(len(blocks), 1)
                for k, it in enumerate(blocks):
                    put(it, box=[b[0], b[1] + k * step, b[2], step])
        else:
            for ph in slots:
                delete_shape(ph)

        if s.get("sources"):
            src = s["sources"] if isinstance(s["sources"], list) else [s["sources"]]
            left = title_ph.left if title_ph is not None else Inches(0.5)
            small_text(slide, [left, safe_bottom - reserve, sw - left - Inches(1.6), reserve], "; ".join(map(str, src)), 10, name="Sources")

        if deck.get("slide_numbers") and num_box and not s.get("hidden"):
            from pptx.enum.text import PP_ALIGN

            small_text(slide, num_box, str(n), 12, align=PP_ALIGN.RIGHT, name="Slide number")

        if s.get("notes"):
            set_notes(slide, s["notes"])
        if s.get("hidden"):
            slide._element.set("show", "0")

        log.append({"slide": n, "id": s.get("id"), "role": role, "layout": lname, "warnings": warnings})

    finish(prs, log, args.out, tpl_file)


if __name__ == "__main__":
    main()
