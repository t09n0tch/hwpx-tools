"""Open, edit and save HWPX packages (the zip format Hangul 2014+ writes).

    doc = Hwpx("in.hwpx")
    for sec in doc.sections(): ...          # lxml trees of Contents/section*.xml
    doc.header                               # lxml tree of Contents/header.xml
    doc.save("out.hwpx")                     # Hangul's zip order, mimetype stored first

Units used everywhere in this package:
    HWPUNIT = 1/100 pt.  Object sizes and margins: 1 mm = 283.465 HWPUNIT.
    Character height: pt x 100.  Paragraph margins/spacing (hc:prev/next/left/intent): HWPUNIT.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from lxml import etree

NS = {
    "hp": "http://www.hancom.co.kr/hwpml/2011/paragraph",
    "hh": "http://www.hancom.co.kr/hwpml/2011/head",
    "hc": "http://www.hancom.co.kr/hwpml/2011/core",
    "hs": "http://www.hancom.co.kr/hwpml/2011/section",
}
HP = "{%s}" % NS["hp"]
HH = "{%s}" % NS["hh"]
HC = "{%s}" % NS["hc"]
MM = 283.465                      # HWPUNIT per mm
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

# zip order Hangul writes; mimetype and version.xml are stored uncompressed
FRONT = ["mimetype", "version.xml", "Contents/header.xml", "Contents/section0.xml",
         "Preview/PrvText.txt", "settings.xml", "Preview/PrvImage.png",
         "META-INF/container.rdf", "Contents/content.hpf", "META-INF/container.xml",
         "META-INF/manifest.xml"]
STORED = {"mimetype", "version.xml"}


class HwpxError(Exception):
    pass


def check_hwpx(path) -> None:
    head = Path(path).read_bytes()[:8]
    if head == OLE_MAGIC:
        raise HwpxError(f"{path}: this is an HWP 5.0 binary file (only the extension is .hwpx). "
                        "Open it in Hangul and save as HWPX (파일 > 다른 이름으로 저장 > HWPX). "
                        "To just read its text: hwpx text FILE")
    if head[:2] != b"PK":
        raise HwpxError(f"{path}: not an HWPX (zip) file")


class Hwpx:
    """An HWPX package held in memory. Parts are bytes until parsed with xml()."""

    def __init__(self, path):
        check_hwpx(path)
        self.path = str(path)
        with zipfile.ZipFile(path) as z:
            self.names = z.namelist()
            self.parts = {n: z.read(n) for n in self.names}
            self.infos = {i.filename: i for i in z.infolist()}
        self._trees: dict[str, etree._Element] = {}

    # ---- parts -------------------------------------------------------------
    def xml(self, name: str) -> etree._Element:
        if name not in self._trees:
            self._trees[name] = etree.fromstring(self.parts[name])
        return self._trees[name]

    def get_bytes(self, name: str) -> bytes:
        if name in self._trees:
            return tostring(self._trees[name])
        return self.parts[name]

    def set_bytes(self, name: str, data: bytes) -> None:
        if name not in self.parts:
            self.names.append(name)
        self.parts[name] = data
        self._trees.pop(name, None)

    def set_xml(self, name: str, tree) -> None:
        if name not in self.parts:
            self.names.append(name)
            self.parts[name] = b""
        self._trees[name] = tree

    def remove(self, name: str) -> None:
        self.names.remove(name)
        self.parts.pop(name, None)
        self._trees.pop(name, None)

    @property
    def header(self) -> etree._Element:
        return self.xml("Contents/header.xml")

    def section_names(self) -> list[str]:
        secs = [n for n in self.names if re.fullmatch(r"Contents/section\d+\.xml", n)]
        return sorted(secs, key=lambda n: int(re.search(r"\d+", n).group()))

    def sections(self) -> list[etree._Element]:
        return [self.xml(n) for n in self.section_names()]

    # ---- save --------------------------------------------------------------
    def save(self, path) -> None:
        order = [n for n in FRONT if n in self.names] + [n for n in self.names if n not in FRONT]
        with zipfile.ZipFile(path, "w") as z:
            for n in order:
                old = self.infos.get(n)
                zi = zipfile.ZipInfo(n, date_time=old.date_time if old else (2026, 1, 1, 0, 0, 0))
                zi.compress_type = zipfile.ZIP_STORED if n in STORED else zipfile.ZIP_DEFLATED
                zi.create_system = 0
                z.writestr(zi, self.get_bytes(n))


def tostring(el) -> bytes:
    return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)


# ---- text helpers ------------------------------------------------------------
def t_text(t) -> str:
    """Text of one hp:t, including text after inline children (tabs, line breaks)."""
    s = t.text or ""
    for c in t:
        s += c.tail or ""
    return s


def ptext(p) -> str:
    return "".join(t_text(t) for t in p.iter(HP + "t"))


def norm(s: str) -> str:
    """Text without any whitespace, for matching labels such as '<그림 1>'."""
    return re.sub(r"\s", "", s)


def drop_linesegs(p) -> None:
    """Remove cached line layout so Hangul re-flows an edited paragraph."""
    for ls in p.findall(HP + "linesegarray"):
        p.remove(ls)


def top_paragraphs(sec) -> list:
    return sec.findall(HP + "p")


def find_caption(paras, label: str) -> int:
    """Index of the first paragraph whose text starts with label (whitespace ignored)."""
    key = norm(label)
    for i, p in enumerate(paras):
        if norm(ptext(p)).startswith(key):
            return i
    raise HwpxError(f"no paragraph starts with {label!r}")


def text_width(sec) -> int:
    """Body text width (HWPUNIT) from the section's page settings."""
    page = sec.find(f".//{HP}pagePr")
    if page is None:
        return round(170 * MM)
    w = int(page.get("width"))
    m = page.find(HP + "margin")
    if m is not None:
        w -= int(m.get("left", 0)) + int(m.get("right", 0)) + int(m.get("gutter", 0))
    return w
