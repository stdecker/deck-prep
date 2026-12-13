"""Render a deck to PDF and thumbnails, run the checks, and write a review sheet.

Usage:
    python render.py <deck.pptx> [--spec deck.yaml] [--profile <profile dir>] [--outdir DIR] [--dpi 60]

Produces in DIR (default: next to the deck):
    <deck>.pdf            via LibreOffice (headless, isolated profile)
    thumbs/slide-NN.png   via pdftoppm (or PyMuPDF if installed)
    review.html           one card per slide: thumbnail, notes, sources, placeholders,
                          build warnings and check results; this is what the human reviews
    check.json            raw check results

Hidden (backup) slides are left out of the PDF by LibreOffice; the review sheet lists them
without a thumbnail.
"""
import argparse
import glob
import html
import json
import os
import shutil
import subprocess
import sys
import tempfile

import yaml

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _pptx_util import find_soffice, open_pres  # noqa: E402
from check_deck import check  # noqa: E402


def to_pdf(pptx, outdir):
    soffice = find_soffice()
    if not soffice:
        sys.exit("LibreOffice (soffice) not found; install it or export the PDF from PowerPoint")
    profile = tempfile.mkdtemp(prefix="lo_profile_")
    uri = "file:///" + profile.replace("\\", "/").lstrip("/")
    cmd = [soffice, f"-env:UserInstallation={uri}", "--headless", "--convert-to", "pdf", "--outdir", outdir, pptx]
    subprocess.run(cmd, check=True, capture_output=True, timeout=300)
    shutil.rmtree(profile, ignore_errors=True)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    if not os.path.exists(pdf):
        sys.exit("LibreOffice did not produce a PDF")
    return pdf


def to_pngs(pdf, outdir, dpi):
    tdir = os.path.join(outdir, "thumbs")
    os.makedirs(tdir, exist_ok=True)
    for old in glob.glob(os.path.join(tdir, "slide-*.png")):
        os.remove(old)
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), pdf, os.path.join(tdir, "slide")], check=True)
    else:
        try:
            import fitz
        except ImportError:
            print("No pdftoppm or PyMuPDF; skipping thumbnails")
            return []
        doc = fitz.open(pdf)
        for i, page in enumerate(doc, start=1):
            page.get_pixmap(dpi=dpi).save(os.path.join(tdir, f"slide-{i:02d}.png"))
    return sorted(glob.glob(os.path.join(tdir, "slide-*.png")), key=lambda p: int(p.rsplit("-", 1)[1].split(".")[0]))


CSS = """
body{font-family:system-ui,Segoe UI,Arial,sans-serif;margin:24px;background:#f5f5f4;color:#1c1c1c}
h1{font-size:20px;margin:0 0 4px} .meta{color:#555;margin-bottom:18px}
.deckissue{background:#fde8e8;padding:8px 12px;border-radius:6px;margin-bottom:12px}
.card{display:grid;grid-template-columns:minmax(320px,46%) 1fr;gap:18px;background:#fff;border-radius:8px;
padding:14px;margin-bottom:14px;box-shadow:0 1px 2px rgba(0,0,0,.08)}
.card img{width:100%;border:1px solid #ddd}
.num{font-weight:600;color:#666;font-size:13px} .title{font-weight:600;margin:2px 0 8px}
.notes{white-space:pre-wrap;font-size:14px;line-height:1.45;background:#fafaf9;padding:8px;border-radius:4px}
.issue{color:#9a3412;font-size:13px} .ph{background:#fef08a;padding:0 3px;border-radius:2px;font-size:13px}
.src{font-size:12px;color:#555} .hidden{color:#777;font-style:italic} .ok{color:#15803d;font-size:13px}
"""


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--spec")
    ap.add_argument("--profile")
    ap.add_argument("--outdir")
    ap.add_argument("--dpi", type=int, default=60)
    ap.add_argument("--max-words", type=int, default=40)
    args = ap.parse_args()

    pptx = os.path.abspath(args.pptx)
    outdir = os.path.abspath(args.outdir or os.path.dirname(pptx))
    os.makedirs(outdir, exist_ok=True)
    spec = yaml.safe_load(open(args.spec, encoding="utf-8")) if args.spec else None
    prof = None
    if args.profile:
        p = args.profile if args.profile.endswith(".json") else os.path.join(args.profile, "profile.json")
        prof = json.load(open(p, encoding="utf-8"))

    pdf = to_pdf(pptx, outdir)
    pngs = to_pngs(pdf, outdir, args.dpi)
    res = check(pptx, spec, prof, args.max_words)
    json.dump(res, open(os.path.join(outdir, "check.json"), "w", encoding="utf-8"), indent=2)

    build_log = {}
    bl = os.path.splitext(pptx)[0] + ".build.json"
    if os.path.exists(bl):
        for s in json.load(open(bl, encoding="utf-8"))["slides"]:
            build_log[s["slide"]] = s

    prs = open_pres(pptx)
    spec_slides = (spec or {}).get("slides", [])
    deck = (spec or {}).get("deck", {})
    d = res["deck"]
    parts = [f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>Review: {html.escape(deck.get('title', os.path.basename(pptx)))}</title><style>{CSS}</style></head><body>"]
    parts.append(f"<h1>{html.escape(deck.get('title', os.path.basename(pptx)))}</h1>")
    meta = [f"{d['slides']} slides", f"{d['hidden']} hidden", f"{d['placeholders']} open placeholders"]
    if d.get("planned_minutes"):
        meta.append(f"planned {d['planned_minutes']:g} min" + (f" of {d['limit_minutes']}" if d.get("limit_minutes") else ""))
    for k in ("venue", "arc", "template"):
        if deck.get(k):
            meta.append(f"{k}: {html.escape(str(deck[k]))}")
    parts.append(f"<div class='meta'>{' · '.join(meta)} · PDF: {html.escape(os.path.basename(pdf))}</div>")
    if d.get("issue"):
        parts.append(f"<div class='deckissue'>{html.escape(d['issue'])}</div>")

    page = 0
    for i, slide in enumerate(prs.slides, start=1):
        r = res["slides"][i - 1]
        sp = spec_slides[i - 1] if i - 1 < len(spec_slides) else {}
        title = sp.get("title") or (slide.shapes.title.text if slide.shapes.title is not None else "")
        if r["hidden"]:
            img = "<div class='hidden'>Hidden slide (not in PDF)</div>"
        else:
            page += 1
            img = f"<img src='thumbs/{os.path.basename(pngs[page - 1])}'>" if page - 1 < len(pngs) else ""
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        right = [f"<div class='num'>Slide {i}" + (f" · {html.escape(str(sp['id']))}" if sp.get("id") else "")
                 + (f" · {sp['minutes']} min" if sp.get("minutes") else "")
                 + (f" · {html.escape(build_log[i]['layout'])}" if i in build_log else "") + "</div>"]
        right.append(f"<div class='title'>{html.escape(str(title))}</div>")
        if notes:
            right.append(f"<div class='notes'>{html.escape(notes)}</div>")
        if sp.get("sources"):
            src = sp["sources"] if isinstance(sp["sources"], list) else [sp["sources"]]
            right.append("<div class='src'>Sources: " + "; ".join(html.escape(str(x)) for x in src) + "</div>")
        if sp.get("evidence"):
            right.append("<div class='src'>Evidence: " + html.escape(str(sp["evidence"])) + "</div>")
        if r["placeholders"]:
            right.append("<div>" + " ".join(f"<span class='ph'>{html.escape(p)}</span>" for p in r["placeholders"]) + "</div>")
        issues = list(r["issues"]) + (build_log.get(i, {}).get("warnings") or [])
        if sp.get("review"):
            issues.append("Reviewer note: " + str(sp["review"]))
        if issues:
            right += [f"<div class='issue'>• {html.escape(x)}</div>" for x in issues]
        elif not r["placeholders"]:
            right.append("<div class='ok'>No issues found</div>")
        parts.append(f"<div class='card'><div>{img}</div><div>{''.join(right)}</div></div>")
    parts.append("</body></html>")
    review = os.path.join(outdir, "review.html")
    with open(review, "w", encoding="utf-8") as f:
        f.write("\n".join(parts))
    print(f"PDF: {pdf}\nThumbnails: {len(pngs)}\nReview sheet: {review}")
    print(f"{d['slides']} slides, {d['placeholders']} placeholders, "
          f"{sum(len(s['issues']) for s in res['slides'])} check issues" + (f"; DECK: {d['issue']}" if d.get("issue") else ""))


if __name__ == "__main__":
    main()
