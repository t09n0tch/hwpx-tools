"""Edits on the source DOCX before conversion (so the HWPX build stays reproducible).

apply_fixes   TSV of text fixes / caption deletions
split_captions  picture + caption in one paragraph -> two paragraphs (the picture gets the "pic" role)
swap_image    replace a figure's image (and set its width)
table_to_image  replace a picture table (photos laid out in a table) before a caption with one image
"""
from __future__ import annotations

import copy
import re
import zipfile
from pathlib import Path

from lxml import etree

from .core import HwpxError

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
PR = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
IMG_TYPES = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif",
             ".bmp": "image/bmp"}


def _xml(el):
    return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)


def ptext(e):
    return "".join(t.text or "" for t in e.iter(W + "t"))


def norm(s):
    return re.sub(r"\s", "", s)


class Docx:
    def __init__(self, path):
        z = zipfile.ZipFile(path)
        self.infos = z.infolist()
        self.parts = {i.filename: z.read(i.filename) for i in self.infos}
        self.doc = etree.fromstring(self.parts["word/document.xml"])
        self.rels = etree.fromstring(self.parts["word/_rels/document.xml.rels"])
        self.ct = etree.fromstring(self.parts["[Content_Types].xml"])
        self.body = self.doc.find(W + "body")
        self.new_parts = {}

    def save(self, path):
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for i in self.infos:
                data = {"word/document.xml": _xml(self.doc), "word/_rels/document.xml.rels": _xml(self.rels),
                        "[Content_Types].xml": _xml(self.ct)}.get(i.filename, self.parts[i.filename])
                z.writestr(i, data)
            for name, data in self.new_parts.items():
                z.writestr(name, data)

    def caption_index(self, label):
        els = list(self.body)
        key = norm(label)
        for i, e in enumerate(els):
            if norm(ptext(e)).startswith(key):
                return els, i
        raise HwpxError(f"DOCX: no paragraph starts with {label!r}")

    def add_image(self, img_path) -> str:
        """Add an image part and relationship; returns the relationship id."""
        ext = Path(img_path).suffix.lower()
        if ext not in IMG_TYPES:
            raise HwpxError(f"unsupported image type {ext}")
        names = set(self.parts) | set(self.new_parts)
        n = 1
        while f"word/media/hwpxtools_img{n}{ext}" in names:
            n += 1
        part = f"media/hwpxtools_img{n}{ext}"
        self.new_parts["word/" + part] = Path(img_path).read_bytes()
        rid = max((int(m.group(1)) for r in self.rels if (m := re.match(r"rId(\d+)$", r.get("Id") or ""))),
                  default=0) + 1
        rel = etree.SubElement(self.rels, PR + "Relationship")
        rel.set("Id", f"rId{rid}")
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        rel.set("Target", part)
        if not any(d.get("Extension", "").lower() == ext[1:] for d in self.ct.findall(CT + "Default")):
            d = etree.SubElement(self.ct, CT + "Default")
            d.set("Extension", ext[1:]); d.set("ContentType", IMG_TYPES[ext])
        return f"rId{rid}"


def _set_drawing_image(dx: Docx, drawing, img_path, width_mm):
    from PIL import Image
    blip = drawing.find(f".//{A}blip")
    blip.set(R + "embed", dx.add_image(img_path))
    iw, ih = Image.open(img_path).size
    cx = round(width_mm * 36000)              # EMU: 1 mm = 36000
    cy = round(cx * ih / iw)
    for e in drawing.iter(WP + "extent", A + "ext"):
        e.set("cx", str(cx)); e.set("cy", str(cy))
    return cy / 36000


def apply_fixes(dx: Docx, tsv_path, verbose=True):
    """TSV lines: 'DEL<TAB>caption start' deletes that caption (and a picture-only paragraph
    before it); 'old<TAB>new' replaces inside exactly one w:t; '=old' the w:t equals old;
    '*=old' every w:t equal to old. Anything not found is an error."""
    for line in open(tsv_path, encoding="utf-8"):
        line = line.rstrip("\n")
        if not line.strip() or line.startswith("#"):
            continue
        a, b = line.split("\t", 1)
        if a == "DEL":
            hits = [p for p in dx.body.findall(W + "p") if ptext(p).strip().startswith(b)]
            if len(hits) != 1:
                raise HwpxError(f"DEL {b!r}: {len(hits)} paragraphs (need 1)")
            p = hits[0]
            prev = p.getprevious()
            if prev is not None and prev.tag == W + "p" and not ptext(prev).strip() \
                    and prev.find(f".//{W}drawing") is not None:
                dx.body.remove(prev)
            dx.body.remove(p)
            if verbose:
                print(f"  deleted {b!r}")
            continue
        every = a.startswith("*")
        a = a[1:] if every else a
        exact = a.startswith("=")
        old = a[1:] if exact else a
        hits = [t for t in dx.doc.iter(W + "t") if (t.text == old if exact else old in (t.text or ""))]
        if (not hits) if every else len(hits) != 1:
            raise HwpxError(f"{old!r}: found in {len(hits)} text runs (need {'at least' if every else 'exactly'} 1)")
        for h in hits:
            h.text = b if exact else h.text.replace(old, b)
        if verbose:
            print(f"  {old!r} -> {b!r}" + (f" ({len(hits)}x)" if len(hits) > 1 else ""))


def split_captions(dx: Docx, prefixes=("<그림", "<표")) -> int:
    n = 0
    for p in list(dx.body.findall(W + "p")):
        if not norm(ptext(p)).startswith(tuple(prefixes)) or p.find(f".//{W}drawing") is None:
            continue
        pic_p = etree.Element(W + "p")
        ppr = p.find(W + "pPr")
        if ppr is not None:
            pic_p.append(copy.deepcopy(ppr))
        for run in [r for r in p.findall(W + "r") if r.find(f".//{W}drawing") is not None]:
            p.remove(run)
            pic_p.append(run)
        p.addprevious(pic_p)
        n += 1
    return n


def swap_image(dx: Docx, label, img_path, width_mm=None):
    """Replace the image of the figure captioned label; width_mm default = current width."""
    els, ci = dx.caption_index(label)
    cap = els[ci]
    holder = cap if cap.find(f".//{W}drawing") is not None else cap.getprevious()
    drawing = holder.find(f".//{W}drawing") if holder is not None else None
    if drawing is None:
        raise HwpxError(f"DOCX: no picture at {label!r}")
    if width_mm is None:
        width_mm = int(drawing.find(f".//{WP}extent").get("cx")) / 36000
    h = _set_drawing_image(dx, drawing, img_path, width_mm)
    if holder is cap:                     # picture into its own paragraph
        run = drawing.getparent()
        while run.tag != W + "r":
            run = run.getparent()
        pic_p = etree.Element(W + "p")
        ppr = cap.find(W + "pPr")
        if ppr is not None:
            pic_p.append(copy.deepcopy(ppr))
        cap.remove(run)
        pic_p.append(run)
        cap.addprevious(pic_p)
    return width_mm, h


def table_to_image(dx: Docx, label, img_path, width_mm=170.0):
    """Replace the picture-holding table just before caption `label` with one image paragraph."""
    els, ci = dx.caption_index(label)
    ti = next((i for i in range(ci - 1, max(ci - 6, -1), -1)
               if els[i].tag == W + "tbl" and els[i].find(f".//{A}blip") is not None), None)
    if ti is None:
        raise HwpxError(f"DOCX: no picture table before {label!r}")
    src = next((e for e in reversed(els[:ti]) if e.tag == W + "p" and e.find(f".//{W}drawing") is not None), None)
    src = src if src is not None else next(e for e in els[ti].iter(W + "p") if e.find(f".//{W}drawing") is not None)
    new_p = copy.deepcopy(src)
    for t in new_p.iter(W + "t"):
        t.text = ""
    drawings = new_p.findall(f".//{W}drawing")
    for extra in drawings[1:]:
        extra.getparent().remove(extra)
    h = _set_drawing_image(dx, drawings[0], img_path, width_mm)
    ids = [int(x.get("id")) for x in dx.doc.iter(WP + "docPr") if (x.get("id") or "").isdigit()]
    for x in drawings[0].iter(WP + "docPr"):
        x.set("id", str(max(ids, default=0) + 1)); x.set("name", f"Picture {max(ids, default=0) + 1}")
    els[ti].addprevious(new_p)
    dx.body.remove(els[ti])
    return width_mm, h
