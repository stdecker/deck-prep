"""Shared helpers for the deck-prep scripts.

Opens .pptx and .potx files, reads theme colors and fonts, and converts units.
"""
import os
import re
import shutil
import tempfile
import zipfile

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Emu

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

EMU_PER_IN = 914400
TEMPLATE_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PRES_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def default_templates_dir():
    """Where template, venue and user-arc profiles live."""
    return os.environ.get("DECK_TEMPLATES_DIR") or os.path.join(
        os.path.expanduser("~"), ".claude", "deck-templates"
    )


def open_pres(path):
    """Open a .pptx, or a .potx/.potm by rewriting its content type in a temp copy."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".potx", ".potm"):
        tmp = tempfile.NamedTemporaryFile(suffix=".pptx", delete=False)
        tmp.close()
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp.name, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    data = data.replace(TEMPLATE_CT.encode(), PRES_CT.encode())
                    data = data.replace(
                        b"application/vnd.ms-powerpoint.template.macroEnabled.main+xml", PRES_CT.encode()
                    )
                zout.writestr(item, data)
        return Presentation(tmp.name)
    return Presentation(path)


def inches(emu):
    return round(Emu(emu).inches, 3) if emu is not None else None


def theme_element(prs, master=None):
    master = master or prs.slide_master
    theme_part = master.part.part_related_by(RT.THEME)
    from lxml import etree

    return theme_part, etree.fromstring(theme_part.blob)


def _color_of(el):
    for child in el:
        tag = child.tag.split("}")[1]
        if tag == "srgbClr":
            return "#" + child.get("val").upper()
        if tag == "sysClr":
            return "#" + (child.get("lastClr") or "000000").upper()
    return None


def read_theme(prs, master=None):
    """Return {'name', 'colors': {slot: hex}, 'fonts': {'major','minor'}}."""
    _, root = theme_element(prs, master)
    out = {"name": root.get("name"), "colors": {}, "fonts": {}}
    scheme = root.find(".//a:clrScheme", NS)
    if scheme is not None:
        out["color_scheme_name"] = scheme.get("name")
        for slot in scheme:
            out["colors"][slot.tag.split("}")[1]] = _color_of(slot)
    fs = root.find(".//a:fontScheme", NS)
    if fs is not None:
        for kind in ("major", "minor"):
            latin = fs.find(f"a:{kind}Font/a:latin", NS)
            out["fonts"][kind] = latin.get("typeface") if latin is not None else None
    return out


def rel_luminance(hexcolor):
    h = hexcolor.lstrip("#")
    rgb = [int(h[i : i + 2], 16) / 255 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def contrast(c1, c2):
    l1, l2 = sorted([rel_luminance(c1), rel_luminance(c2)], reverse=True)
    return round((l1 + 0.05) / (l2 + 0.05), 2)


def slugify(text):
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-") or "template"


def placeholder_kind(ph):
    """Short name for a placeholder's type, e.g. TITLE, BODY, PICTURE, OBJECT."""
    try:
        return str(ph.placeholder_format.type).split(".")[-1].split(" ")[0]
    except Exception:
        return "UNKNOWN"


def find_soffice():
    for name in ("soffice", "soffice.exe", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
    ):
        if os.path.exists(p):
            return p
    return None
