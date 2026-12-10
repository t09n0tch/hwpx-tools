"""Look inside documents: outline, plain text, structural check, PDF style reverse-engineering."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from lxml import etree

from .core import HP, MM, OLE_MAGIC, Hwpx, ptext, t_text

OBJ_TAGS = ("tbl", "pic", "rect", "line", "container", "equation", "fieldBegin", "pageHiding", "secPr",
            "header", "footer", "pageNum", "colPr", "newNum", "bookmark")


def outline(doc: Hwpx, width=100):
    """One line per top-level paragraph: index, paragraph style id, objects, text."""
    lines = []
    for si, sec in enumerate(doc.sections()):
        for i, p in enumerate(sec.findall(HP + "p")):
            kinds = sorted({etree.QName(c).localname for c in p.iter() if etree.QName(c).localname in OBJ_TAGS})
            extra = ""
            t = p.find(f".//{HP}tbl")
            if t is not None:
                sz = t.find(HP + "sz")
                extra = f" tbl {t.get('rowCnt')}rows x {t.get('colCnt')}cols w={int(sz.get('width')) / MM:.0f}mm"
            for pic in p.findall(f".//{HP}pic")[:1]:
                cs = pic.find(HP + "curSz")
                extra += f" pic {int(cs.get('width')) / MM:.0f}x{int(cs.get('height')) / MM:.0f}mm"
            txt = ptext(p).replace("\n", " ")[:width]
            lines.append(f"{si}:{i:<4} para={p.get('paraPrIDRef'):<4} {','.join(kinds):<20}{extra} | {txt}")
    return lines


def text(path) -> list[str]:
    """Paragraph texts of an HWPX, or of an HWP 5.0 file (also one misnamed .hwpx)."""
    head = Path(path).read_bytes()[:8]
    if head == OLE_MAGIC:
        from . import hwp5
        return hwp5.paragraphs(path)
    doc = Hwpx(path)
    # each paragraph's own runs only (a table's cells come after the paragraph holding it)
    return ["".join(t_text(t) for t in p.findall(f"{HP}run/{HP}t"))
            for sec in doc.sections() for p in sec.iter(HP + "p")]


def check(path) -> list[str]:
    """Problems known to make Hangul refuse or crash on a file. Empty list = looks fine."""
    probs = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        infos = z.infolist()
        if names[:1] != ["mimetype"]:
            probs.append("zip: 'mimetype' is not the first entry")
        elif infos[0].compress_type != zipfile.ZIP_STORED:
            probs.append("zip: 'mimetype' is compressed (must be stored)")
        parts = {n: z.read(n) for n in names}
    for n, data in parts.items():
        if n.endswith((".xml", ".hpf", ".rdf")):
            try:
                etree.fromstring(data)
            except etree.XMLSyntaxError as e:
                probs.append(f"{n}: XML error {e}")
    hpf = parts.get("Contents/content.hpf", b"").decode("utf-8", "replace")
    items = dict(re.findall(r'<opf:item id="([^"]+)" href="([^"]+)"', hpf))
    for n in sorted(x for x in names if re.fullmatch(r"Contents/section\d+\.xml", x)):
        s = parts[n].decode("utf-8", "replace")
        empty = len(re.findall(r"<hp:subList [^>]*[^/]>\s*</hp:subList>|<hp:subList [^>]*/>", s))
        if empty:
            probs.append(f"{n}: {empty} table cells without a paragraph (Mac Hangul crashes)")
        if re.search(r"<hp:p (?![^>]*\bid=)", s):
            probs.append(f"{n}: paragraphs without id")
        fids = re.findall(r'<hp:fieldBegin id="(\d+)"', s)
        if len(fids) != len(set(fids)):
            probs.append(f"{n}: duplicate hyperlink field ids")
        for ref in set(re.findall(r'binaryItemIDRef="([^"]+)"', s)):
            if ref not in items:
                probs.append(f"{n}: image {ref} not in content.hpf")
            elif items[ref] not in parts:
                probs.append(f"{n}: image file {items[ref]} missing")
    return probs


def pdf_styles(pdf, out_json):
    """Font size, width % (장평) and letter spacing (자간) of every text span in a PDF that
    Hangul for Mac (Quartz) wrote; matched to PyMuPDF spans for text and colour."""
    import json

    import pymupdf as fitz
    doc = fitz.open(pdf)
    NUM = r"-?\d*\.?\d+"
    RUN = re.compile(rf"q ({NUM}) 0 0 ({NUM}) ({NUM}) ({NUM}) cm BT (?:({NUM}) Tc )?({NUM}) 0 0 ({NUM}) 0 0 Tm(.*?)ET")
    FONT = re.compile(r"/(\w+) 1 Tf")
    rows = []
    for pno, page in enumerate(doc):
        fonts = {f[4]: f[3].split("+")[-1] for f in page.get_fonts(full=True)}
        content = b"".join(doc.xref_stream(x) for x in page.get_contents()).decode("latin-1")
        content = re.sub(r"\s+", " ", content)
        H = page.rect.height
        runs = []
        for m in RUN.finditer(content):
            sx, sy, X, Y, tc, a, d, body = m.groups()
            sx, sy, a, d = float(sx), float(sy), float(a), float(d)
            fn = FONT.findall(body)
            runs.append({"x": float(X), "y": H - float(Y), "size": round(abs(d * sy), 2),
                         "width_pct": round(abs(a / d) * 100, 1),
                         "tc_pt": round((float(tc) if tc else 0.0) * abs(a * sx), 3),
                         "font": fonts.get(fn[0], fn[0]) if fn else None})
        for b in page.get_text("dict")["blocks"]:
            if b["type"] != 0:
                continue
            for line in b["lines"]:
                for s in line["spans"]:
                    if not s["text"].strip():
                        continue
                    ox, oy = s["origin"]
                    best = min(runs, key=lambda r: abs(r["x"] - ox) + abs(r["y"] - oy), default=None)
                    if best is None or abs(best["x"] - ox) + abs(best["y"] - oy) > 2.0:
                        same = [r for r in runs if abs(r["y"] - oy) < 0.6 and r["x"] <= ox + 0.5]
                        best = max(same, key=lambda r: r["x"]) if same else None
                    rows.append({"page": pno + 1, "text": s["text"], "font": s["font"].split("+")[-1],
                                 "size_pt": round(s["size"], 2), "color": "#%06X" % s["color"],
                                 "bbox_pt": [round(v, 1) for v in s["bbox"]],
                                 **({k: best[k] for k in ("width_pct", "tc_pt")} if best else {})})
    Path(out_json).write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
    return rows
