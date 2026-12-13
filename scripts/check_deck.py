"""Check a built deck for problems a reviewer would otherwise catch by eye.

Usage:
    python check_deck.py <deck.pptx> [--spec deck.yaml] [--profile <profile dir>] [--json out.json]

Per slide: estimated text overflow (from font sizes resolved through slide, layout,
master), shapes off the slide or outside the template's safe area, dense slides
(body words over --max-words), unresolved [placeholders], missing speaker notes.
Deck level: slide count, planned minutes against the deck/venue limit.

Overflow is an estimate from average character widths; treat it as "look at this
slide", and confirm on the rendered PDF.
"""
import argparse
import json
import math
import os
import re
import sys

import yaml
from pptx.util import Emu

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _pptx_util import NS, open_pres, placeholder_kind  # noqa: E402

PH_RE = re.compile(r"\[(?=[^\]]*[A-Za-z])[^\[\]]{2,}\]")
TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
CHAR_W = 0.47  # average glyph width as a fraction of the font size (sans-serif)
# shapes the builder names, which aren't body text
NOT_BODY = {"Title", "Kicker", "Lede", "Footer", "Page", "Number", "Badge", "Sources", "Caption",
            "Slide number", "Column heading", "Missing figure"}


def lvl_size(lst, level):
    if lst is None:
        return None
    el = lst.find(f"a:lvl{level + 1}pPr/a:defRPr", NS)
    if el is not None and el.get("sz"):
        return int(el.get("sz")) / 100
    return None


def resolve_size(shape, para, run, slide):
    if run is not None and run.font.size:
        return run.font.size.pt
    level = para.level
    pPr = para._p.find("a:pPr/a:defRPr", NS)
    if pPr is not None and pPr.get("sz"):
        return int(pPr.get("sz")) / 100
    txBody = shape._element.find(".//p:txBody", NS)
    sz = lvl_size(txBody.find("a:lstStyle", NS) if txBody is not None else None, level)
    if sz:
        return sz
    master = slide.slide_layout.slide_master
    if shape.is_placeholder:
        idx = shape.placeholder_format.idx
        kind = placeholder_kind(shape)
        lph = next((p for p in slide.slide_layout.placeholders if p.placeholder_format.idx == idx), None)
        for holder in (lph,):
            if holder is not None:
                tb = holder._element.find(".//p:txBody", NS)
                sz = lvl_size(tb.find("a:lstStyle", NS) if tb is not None else None, level)
                if sz:
                    return sz
        mkind = "TITLE" if kind in TITLE_TYPES else "BODY"
        mph = next((p for p in master.placeholders if placeholder_kind(p) == mkind), None)
        if mph is not None:
            tb = mph._element.find(".//p:txBody", NS)
            sz = lvl_size(tb.find("a:lstStyle", NS) if tb is not None else None, level)
            if sz:
                return sz
        style = "a:titleStyle" if kind in TITLE_TYPES else "a:bodyStyle"
    else:
        style = "a:otherStyle"
    tx = master._element.find(f"p:txStyles/{style.replace('a:', 'p:')}", NS)
    sz = lvl_size(tx, level)
    return sz or 18.0


_FONTS = None


def _font_index():
    """family name (lower) -> {style: path}, from the system font folders."""
    global _FONTS
    if _FONTS is not None:
        return _FONTS
    _FONTS = {}
    try:
        from PIL import ImageFont
    except ImportError:
        return _FONTS
    dirs = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts"),
            "/Library/Fonts", "/System/Library/Fonts", os.path.expanduser("~/Library/Fonts"),
            "/usr/share/fonts", os.path.expanduser("~/.fonts")]
    for d in dirs:
        if not d or not os.path.isdir(d):
            continue
        for root, _, files in os.walk(d):
            for fn in files:
                if fn.lower().endswith((".ttf", ".otf")):
                    try:
                        fam, style = ImageFont.truetype(os.path.join(root, fn), 10).getname()
                    except Exception:
                        continue
                    _FONTS.setdefault(fam.lower(), {}).setdefault(style.lower(), os.path.join(root, fn))
    return _FONTS


def _measurer(typeface, size, bold):
    """Return a function text -> width in points, or None if the font isn't installed."""
    if not typeface:
        return None
    styles = _font_index().get(typeface.lower())
    if not styles:
        return None
    path = styles.get("bold" if bold else "regular") or next(iter(styles.values()))
    from PIL import ImageFont

    font = ImageFont.truetype(path, 100)
    return lambda t: font.getlength(t) * size / 100


def _lines(text, avail, size, measure):
    if not text:
        return 1
    if measure is None:
        return max(1, math.ceil(len(text) * CHAR_W * size / avail))
    n, line = 1, ""
    for word in text.split(" "):
        trial = (line + " " + word) if line else word
        if measure(trial) <= avail or not line:
            line = trial
        else:
            n += 1
            line = word
    return n


def _typeface(run, shape, slide):
    name = run.font.name if run is not None else None
    if name and not name.startswith("+"):
        return name
    from _pptx_util import read_theme

    fonts = read_theme(slide.part.package.presentation_part.presentation, slide.slide_layout.slide_master)["fonts"]
    is_title = shape.is_placeholder and placeholder_kind(shape) in TITLE_TYPES
    return fonts.get("major" if (is_title or (name or "").startswith("+mj")) else "minor")


def estimate_overflow(shape, slide):
    tf = shape.text_frame
    bodyPr = tf._txBody.find("a:bodyPr", NS)

    def inset(attr, default):
        v = bodyPr.get(attr) if bodyPr is not None else None
        return Emu(int(v)).pt if v is not None else default

    w_pt = Emu(shape.width).pt - inset("lIns", 7.2) - inset("rIns", 7.2)
    h_pt = Emu(shape.height).pt - inset("tIns", 3.6) - inset("bIns", 3.6)
    if w_pt <= 0 or h_pt <= 0:
        return None
    needed = 0.0
    is_body = shape.is_placeholder and placeholder_kind(shape) not in TITLE_TYPES | {"SUBTITLE"}
    paras = tf.paragraphs
    for k, para in enumerate(paras):
        text = "".join(r.text for r in para.runs)
        size = resolve_size(shape, para, para.runs[0] if para.runs else None, slide)
        pPr = para._p.find("a:pPr", NS)
        marL = pPr.get("marL") if pPr is not None else None
        if marL is not None:
            indent = Emu(int(marL)).pt
        else:
            indent = (27 * (para.level + 1)) if is_body else 0
        avail = max(w_pt - indent, 20)
        run = para.runs[0] if para.runs else None
        bold = bool(run is not None and run.font.bold)
        lines = _lines(text, avail, size, _measurer(_typeface(run, shape, slide), size, bold))
        spacing = 1.2
        pct = para._p.find("a:pPr/a:lnSpc/a:spcPct", NS)
        if pct is not None:
            spacing = 1.2 * int(pct.get("val")) / 100000
        needed += lines * size * spacing
        if k < len(paras) - 1:
            aft = para._p.find("a:pPr/a:spcAft/a:spcPts", NS)
            bef = para._p.find("a:pPr/a:spcBef/a:spcPts", NS)
            needed += sum(int(e.get("val")) / 100 for e in (aft, bef) if e is not None)
    autofit = bodyPr is not None and bodyPr.find("a:normAutofit", NS) is not None
    return {"needed_pt": round(needed), "box_pt": round(h_pt), "ratio": round(needed / h_pt, 2), "autofit": autofit,
            "over": needed > h_pt * 1.05, "top_inset_pt": inset("tIns", 3.6)}


def check(pptx_path, spec=None, profile=None, max_words=40):
    prs = open_pres(pptx_path)
    sw, sh = prs.slide_width, prs.slide_height
    safe = (profile or {}).get("safe_area")
    spec_slides = (spec or {}).get("slides", [])
    deck = (spec or {}).get("deck", {})
    out = {"slides": [], "deck": {}}
    for n, slide in enumerate(prs.slides, start=1):
        issues = []
        words = 0
        placeholders = []
        placed = []
        for shape in slide.shapes:
            name = shape.name
            has_text = shape.has_text_frame and shape.text_frame.text.strip()
            decor = not has_text and not getattr(shape, "has_table", False) and not name.startswith("Figure")
            if shape.left is not None and shape.width is not None and not decor:
                l, t = Emu(shape.left).inches, Emu(shape.top).inches
                r, b = l + Emu(shape.width).inches, t + Emu(shape.height).inches
                if l < -0.01 or t < -0.01 or r > Emu(sw).inches + 0.01 or b > Emu(sh).inches + 0.01:
                    issues.append(f"'{name}' runs off the slide")
                elif safe and name not in ("Slide number", "Footer", "Page") and not (l >= safe["left"] - 0.01 and r <= safe["right"] + 0.01 and b <= safe["bottom"] + 0.01 and t >= safe["top"] - 0.01):
                    issues.append(f"'{name}' crosses the template's safe area")
            if shape.has_text_frame:
                text = shape.text_frame.text
                placeholders += PH_RE.findall(text)
                is_title = (shape.is_placeholder and placeholder_kind(shape) in TITLE_TYPES) or name == "Title"
                if not is_title and name not in NOT_BODY:
                    words += len(text.split())
                if is_title and len(text.split()) > 15:
                    issues.append(f"headline is {len(text.split())} words; aim for two lines or less")
                ov = estimate_overflow(shape, slide) if has_text else None
                if ov:
                    est_bottom = Emu(shape.top).inches + (ov["needed_pt"] + ov["top_inset_pt"]) / 72
                    placed.append((name, Emu(shape.left).inches, Emu(shape.left + shape.width).inches,
                                   Emu(shape.top).inches, est_bottom))
                if ov and ov["over"]:
                    how = "will be shrunk by autofit" if ov["autofit"] else "likely overflows"
                    issues.append(f"'{name}' {how} (~{int(ov['ratio'] * 100)}% of box height)")
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        placeholders += PH_RE.findall(cell.text)
        for a in placed:
            for b in placed:
                if a is b or b[3] <= a[3] + 0.05:
                    continue
                overlap = min(a[2], b[2]) - max(a[1], b[1])
                if overlap > 0.3 and b[3] < a[4] - 0.05:
                    issues.append(f"'{a[0]}' text likely runs into '{b[0]}' (needs ~{a[4] - a[3]:.1f} in, "
                                  f"next text starts {b[3] - a[3]:.1f} in below); shorten it")
                    break
        if words > max_words:
            issues.append(f"{words} words of body text (limit {max_words}); move detail to notes")
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        placeholders += PH_RE.findall(notes)
        hidden = slide._element.get("show") == "0"
        if not notes and not hidden:
            issues.append("no speaker notes")
        sp = spec_slides[n - 1] if n - 1 < len(spec_slides) else {}
        out["slides"].append({
            "slide": n,
            "id": sp.get("id"),
            "hidden": hidden,
            "words": words,
            "placeholders": placeholders,
            "issues": issues,
            "minutes": sp.get("minutes"),
        })
    planned = sum(float(s.get("minutes") or 0) for s in spec_slides if not s.get("hidden"))
    limit = deck.get("minutes")
    d = {"slides": len(prs.slides), "hidden": sum(s["hidden"] for s in out["slides"]), "planned_minutes": planned or None, "limit_minutes": limit}
    if limit and planned and planned > float(limit):
        d["issue"] = f"planned {planned:g} min exceeds the {limit} min limit"
    if limit and not planned:
        visible = d["slides"] - d["hidden"]
        if visible > float(limit) * 1.25:
            d["issue"] = f"{visible} visible slides for {limit} min; roughly one per minute is the usual pace"
    d["placeholders"] = sum(len(s["placeholders"]) for s in out["slides"])
    out["deck"] = d
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--spec")
    ap.add_argument("--profile", help="profile dir or profile.json")
    ap.add_argument("--max-words", type=int, default=40)
    ap.add_argument("--json")
    args = ap.parse_args()
    spec = yaml.safe_load(open(args.spec, encoding="utf-8")) if args.spec else None
    prof = None
    if args.profile:
        p = args.profile if args.profile.endswith(".json") else os.path.join(args.profile, "profile.json")
        prof = json.load(open(p, encoding="utf-8"))
    res = check(args.pptx, spec, prof, args.max_words)
    if args.json:
        json.dump(res, open(args.json, "w", encoding="utf-8"), indent=2)
    d = res["deck"]
    print(f"{d['slides']} slides ({d['hidden']} hidden), {d['placeholders']} open placeholders"
          + (f", planned {d['planned_minutes']:g} of {d['limit_minutes']} min" if d.get("planned_minutes") and d.get("limit_minutes") else ""))
    if d.get("issue"):
        print("DECK:", d["issue"])
    for s in res["slides"]:
        for i in s["issues"]:
            print(f"  slide {s['slide']}: {i}")
        if s["placeholders"]:
            print(f"  slide {s['slide']}: placeholders {', '.join(s['placeholders'])}")


if __name__ == "__main__":
    main()
