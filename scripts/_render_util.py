"""Shared drawing helpers for build_deck.py and library.py."""
import os
import re

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Emu, Inches, Pt

from _pptx_util import NS

A = "{%s}" % NS["a"]
PLACEHOLDER_RE = re.compile(r"(\[(?=[^\]]*[A-Za-z])[^\[\]]{2,}\]|\*\*[^*]+\*\*)")


def add_runs(paragraph, text, highlight=True):
    """Write text into a paragraph; **bold** becomes bold, [placeholders] get highlighted."""
    for part in PLACEHOLDER_RE.split(str(text)):
        if not part:
            continue
        run = paragraph.add_run()
        if part.startswith("**") and part.endswith("**"):
            run.text = part[2:-2]
            run.font.bold = True
        else:
            run.text = part
            if highlight and part.startswith("[") and part.endswith("]"):
                rPr = run._r.get_or_add_rPr()
                fill = etree.SubElement(rPr, A + "solidFill")  # black text so it reads on any slide
                etree.SubElement(fill, A + "srgbClr", val="000000")
                hl = etree.SubElement(rPr, A + "highlight")
                etree.SubElement(hl, A + "srgbClr", val="FFFF00")


def fill_text(tf, items, level=0, first=None):
    """items: str or list (nested lists indent one level)."""
    if first is None:
        first = [True]
    if isinstance(items, str):
        items = [items]
    for it in items:
        if isinstance(it, list):
            fill_text(tf, it, level + 1, first)
            continue
        p = tf.paragraphs[0] if first[0] else tf.add_paragraph()
        first[0] = False
        p.level = level
        add_runs(p, it)


def box_of(shape):
    return [shape.left, shape.top, shape.width, shape.height]


def fit(img_w, img_h, box):
    x, y, w, h = box
    scale = min(w / img_w, h / img_h)
    fw, fh = int(img_w * scale), int(img_h * scale)
    return x + (w - fw) // 2, y + (h - fh) // 2, fw, fh


def pin(ph, left=None, top=None, width=None, height=None):
    """Set a placeholder's geometry, writing all four values so inherited ones aren't lost."""
    l, t, w, h = ph.left, ph.top, ph.width, ph.height
    ph.left = l if left is None else left
    ph.top = t if top is None else top
    ph.width = w if width is None else width
    ph.height = h if height is None else height


def delete_shape(shape):
    el = shape._element
    el.getparent().remove(el)


def small_text(slide, box, text, size, color_theme=MSO_THEME_COLOR.TEXT_2, italic=False, align=None, name=None,
               color_hex=None):
    x, y, w, h = box
    tb = slide.shapes.add_textbox(x, y, w, h)
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(text if isinstance(text, list) else [text]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        add_runs(p, line)
        if align is not None:
            p.alignment = align
        for r in p.runs:
            r.font.size = Pt(size)
            r.font.italic = italic
            if color_hex:
                r.font.color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
            else:
                r.font.color.theme_color = color_theme
    return tb


def place_figure(slide, path, box, caption=None, warnings=None, caption_color=None):
    from PIL import Image

    x, y, w, h = box
    if caption:
        h -= Inches(0.4)
    with Image.open(path) as im:
        iw, ih = im.size
    fx, fy, fw, fh = fit(iw, ih, [x, y, w, h])
    pic = slide.shapes.add_picture(path, fx, fy, fw, fh)
    pic.name = "Figure " + os.path.basename(path)
    eff_dpi = iw / Emu(fw).inches
    if warnings is not None and eff_dpi < 150 and not path.lower().endswith((".svg", ".emf", ".wmf")):
        warnings.append(f"{os.path.basename(path)} shows at {eff_dpi:.0f} dpi; re-export at >=150 dpi (2x slide width is safe)")
    if caption:
        from pptx.enum.text import PP_ALIGN

        small_text(slide, [fx, fy + fh + Inches(0.05), fw, Inches(0.35)], caption, 12, align=PP_ALIGN.CENTER, name="Caption",
                   color_hex=caption_color)


def place_table(slide, table, box):
    rows = ([table["header"]] if table.get("header") else []) + table.get("rows", [])
    nrows, ncols = len(rows), max(len(r) for r in rows)
    x, y, w, h = box
    row_h = min(Inches(0.45), int(h / max(nrows, 1)))
    shape = slide.shapes.add_table(nrows, ncols, x, y, w, row_h * nrows)
    size = Pt(table.get("font_size", 14))
    for r, row in enumerate(rows):
        for c in range(ncols):
            cell = shape.table.cell(r, c)
            cell.text = ""
            add_runs(cell.text_frame.paragraphs[0], row[c] if c < len(row) else "")
            for run in cell.text_frame.paragraphs[0].runs:
                run.font.size = size
                if r == 0 and table.get("header"):
                    run.font.bold = True


def set_notes(slide, text):
    """Write speaker notes, adding a notes body placeholder if the template's notes master lacks one."""
    ns = slide.notes_slide
    tf = ns.notes_text_frame
    if tf is None:
        P = "{%s}" % NS["p"]
        from pptx.oxml import parse_xml

        sp = parse_xml(
            '<p:sp xmlns:p="%s" xmlns:a="%s"><p:nvSpPr><p:cNvPr id="90" name="Notes Placeholder"/>'
            '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr>'
            '</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>' % (NS["p"], NS["a"])
        )
        tree = ns.shapes._spTree
        ext = tree.find(P + "extLst")
        if ext is not None:
            ext.addprevious(sp)
        else:
            tree.append(sp)
        tf = ns.notes_text_frame
    tf.text = str(text).strip()
