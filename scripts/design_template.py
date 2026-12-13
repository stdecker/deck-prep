"""Design a new slide template from a short brief.

Usage:
    python design_template.py <brief.yaml> --out <template.pptx>

Brief (YAML; everything but name is optional):

    name: Example Lab
    aspect: "16:9"            # "16:9" (13.333 x 7.5 in) or "4:3" (10 x 7.5 in)
    colors:
      dark: "#1B2A3A"         # main text (theme dk1)
      light: "#FFFFFF"        # main background (theme lt1)
      dark2: "#44546A"        # secondary text (dk2)
      light2: "#EEF1F4"       # secondary background (lt2)
      accents: ["#0072B2", "#E69F00", "#009E73", "#CC79A7", "#56B4E9", "#D55E00"]
    fonts:
      heading: "Calibri"
      body: "Calibri"
    logo:
      path: logo.png
      position: bottom-right   # bottom-right | bottom-left | top-right | top-left
      height_in: 0.45
    footer: "Department of Biology | Example University"
    title_rule: true           # thin accent line under titles on content layouts
    dark_title_slides: true    # title and section layouts use dark background, light text

Starts from python-pptx's built-in layouts (title, content, two-content, comparison,
title-only, blank, caption layouts), resizes them to the aspect ratio, applies the
theme colors and fonts, and adds the logo, footer and rule. Vertical-text layouts are
dropped. Prints a contrast report. Run template_profile.py on the result afterwards.
PowerPoint users can open the .pptx and Save As .potx if they want a true template file.
"""
import argparse
import json
import os
import sys

import yaml
from lxml import etree
from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Inches, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _pptx_util import NS, contrast, theme_element  # noqa: E402

OKABE_ITO = ["#0072B2", "#E69F00", "#009E73", "#CC79A7", "#56B4E9", "#D55E00"]
A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]


def hexval(c):
    return c.lstrip("#").upper()


def set_theme(prs, name, colors, fonts):
    part, root = theme_element(prs)
    root.set("name", name)
    scheme = root.find(".//a:clrScheme", NS)
    scheme.set("name", name)
    acc = (colors.get("accents") or OKABE_ITO) + OKABE_ITO
    want = {
        "dk1": colors.get("dark", "#1B1B1B"),
        "lt1": colors.get("light", "#FFFFFF"),
        "dk2": colors.get("dark2", colors.get("dark", "#44546A")),
        "lt2": colors.get("light2", "#E7E6E6"),
        **{f"accent{i + 1}": acc[i] for i in range(6)},
        "hlink": colors.get("hlink", acc[0]),
        "folHlink": colors.get("folHlink", colors.get("dark2", "#7F7F7F")),
    }
    for slot in scheme:
        key = slot.tag.split("}")[1]
        if key in want:
            for ch in list(slot):
                slot.remove(ch)
            etree.SubElement(slot, A + "srgbClr", val=hexval(want[key]))
    fs = root.find(".//a:fontScheme", NS)
    fs.set("name", name)
    for kind, key in (("major", "heading"), ("minor", "body")):
        if fonts.get(key):
            fs.find(f"a:{kind}Font/a:latin", NS).set("typeface", fonts[key])
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return want


def scale_shapes(shapes, fx, fy):
    for s in shapes:
        sp = s._element
        spPr = sp.find(P + "spPr")
        if spPr is None or spPr.find(A + "xfrm") is None:
            continue
        s.left, s.top = int(s.left * fx), int(s.top * fy)
        s.width, s.height = int(s.width * fx), int(s.height * fy)


def _next_id(shapes):
    ids = [int(i) for i in shapes._spTree.xpath("//p:cNvPr/@id")]
    return max(ids + [0]) + 1


def _proxy(shapes, shape_id):
    return next(s for s in shapes if s.shape_id == shape_id)


def add_picture(owner, path, height):
    """Add a picture to a master or layout (python-pptx only supports this on slides)."""
    from PIL import Image
    from pptx.oxml.shapes.picture import CT_Picture

    with Image.open(path) as im:
        w, h = im.size
    _, rId = owner.part.get_or_add_image_part(path)
    sid = _next_id(owner.shapes)
    el = CT_Picture.new_pic(sid, "Logo", os.path.basename(path), rId, 0, 0, int(height * w / h), int(height))
    owner.shapes._spTree.insert_element_before(el, "p:extLst")
    return _proxy(owner.shapes, sid)


def add_textbox(owner, name, x, y, cx, cy):
    from pptx.oxml.shapes.autoshape import CT_Shape

    sid = _next_id(owner.shapes)
    owner.shapes._spTree.insert_element_before(CT_Shape.new_textbox_sp(sid, name, x, y, cx, cy), "p:extLst")
    return _proxy(owner.shapes, sid)


def add_rect(owner, name, x, y, cx, cy):
    from pptx.oxml.shapes.autoshape import CT_Shape

    sid = _next_id(owner.shapes)
    owner.shapes._spTree.insert_element_before(CT_Shape.new_autoshape_sp(sid, name, "rect", x, y, cx, cy), "p:extLst")
    return _proxy(owner.shapes, sid)


def dark_layout(layout):
    """Dark background with light text, via a color-map override."""
    layout.background.fill.solid()
    layout.background.fill.fore_color.theme_color = MSO_THEME_COLOR.DARK_1
    el = layout._element
    old = el.find(P + "clrMapOvr")
    if old is not None:
        el.remove(old)
    ovr = etree.SubElement(el, P + "clrMapOvr")
    etree.SubElement(
        ovr,
        A + "overrideClrMapping",
        bg1="dk1", tx1="lt1", bg2="dk2", tx2="lt2",
        accent1="accent1", accent2="accent2", accent3="accent3",
        accent4="accent4", accent5="accent5", accent6="accent6",
        hlink="hlink", folHlink="folHlink",
    )
    # clrMapOvr must follow cSld and come before transition/timing/extLst
    csld = el.find(P + "cSld")
    el.remove(ovr)
    csld.addnext(ovr)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("brief")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    with open(args.brief, encoding="utf-8") as f:
        brief = yaml.safe_load(f) or {}
    base = os.path.dirname(os.path.abspath(args.brief))
    name = brief.get("name", "Designed template")

    prs = Presentation()
    old_w, old_h = prs.slide_width, prs.slide_height
    if str(brief.get("aspect", "16:9")) == "16:9":
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    fx, fy = prs.slide_width / old_w, prs.slide_height / old_h
    master = prs.slide_master
    scale_shapes(master.shapes, fx, fy)
    for layout in prs.slide_layouts:
        scale_shapes(layout.shapes, fx, fy)

    for layout in list(prs.slide_layouts):
        if "vertical" in layout.name.lower():
            prs.slide_layouts.remove(layout)

    want = set_theme(prs, name, brief.get("colors") or {}, brief.get("fonts") or {})
    sw, sh = prs.slide_width, prs.slide_height

    logo = brief.get("logo") or {}
    if logo.get("path"):
        path = logo["path"] if os.path.isabs(logo["path"]) else os.path.join(base, logo["path"])
        h = Inches(float(logo.get("height_in", 0.45)))
        pic = add_picture(master, path, h)
        m = Inches(0.25)
        pos = logo.get("position", "bottom-right")
        pic.left = sw - pic.width - m if "right" in pos else m
        pic.top = sh - pic.height - m if "bottom" in pos else m
        # keep the slide-number placeholder clear of the logo
        for ph in master.placeholders:
            if ph.placeholder_format.type == 13 and ph.top + ph.height > pic.top and ph.top < pic.top + pic.height:
                if "right" in pos and ph.left + ph.width > pic.left:
                    ph.left = max(0, pic.left - ph.width - Inches(0.1))
                elif "left" in pos and ph.left < pic.left + pic.width:
                    ph.left = pic.left + pic.width + Inches(0.1)

    if brief.get("footer"):
        tb = add_textbox(master, "Footer text", Inches(0.4), sh - Inches(0.5), int(sw * 0.6), Inches(0.35))
        tf = tb.text_frame
        tf.text = brief["footer"]
        r = tf.paragraphs[0].runs[0]
        r.font.size = Pt(10)
        r.font.color.theme_color = MSO_THEME_COLOR.TEXT_2

    for layout in prs.slide_layouts:
        lname = layout.name.lower()
        is_title_like = lname in ("title slide", "section header")
        if brief.get("dark_title_slides") and is_title_like:
            dark_layout(layout)
        if brief.get("title_rule", True) and not is_title_like and lname != "blank":
            title = next((p for p in layout.placeholders if p.placeholder_format.type in (1, 3)), None)
            if title is not None:
                rule = add_rect(layout, "Title rule", title.left, title.top + title.height, Inches(1.2), Inches(0.06))
                rule.fill.solid()
                rule.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
                rule.line.fill.background()

    prs.save(args.out)

    report = []
    for fg, bg in (("dk1", "lt1"), ("dk2", "lt1"), ("lt1", "dk1"), ("dk1", "lt2")):
        report.append({"text": fg, "on": bg, "ratio": contrast(want[fg], want[bg])})
    for i in range(1, 7):
        report.append({"accent": f"accent{i}", "on": "lt1", "ratio": contrast(want[f"accent{i}"], want["lt1"])})
    for r in report:
        r["ok"] = r["ratio"] >= (3.0 if "accent" in r else 4.5)
    print(json.dumps({"out": args.out, "layouts": [l.name for l in prs.slide_layouts], "contrast": report}, indent=2))


if __name__ == "__main__":
    main()
