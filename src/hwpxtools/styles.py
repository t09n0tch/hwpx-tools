"""Create character / paragraph / border styles in an HWPX header, reusing identical ones.

    st = Styler(doc.header)
    cid = st.char(size=10, bold=True, color="#C8025A", face="나눔바른고딕", ratio=96, spacing=-5)
    pid = st.para(("JUSTIFY", 0, 1000, 0, 0, 160, False))   # see para() for the tuple
    bid = st.border_fill(fill="#E9EEF6", edges=[("SOLID", "0.12 mm", "#000000")] * 4)

New styles are copies of the header's base style (the one style 0 "바탕글" uses), so every
attribute Hangul expects is present.
"""
from __future__ import annotations

import copy

from lxml import etree

from .core import HC, HH, NS

ALIGN = {"JUSTIFY", "LEFT", "RIGHT", "CENTER", "DISTRIBUTE", "DISTRIBUTE_SPACE"}
BORDER_WIDTHS = ["0.1 mm", "0.12 mm", "0.15 mm", "0.2 mm", "0.25 mm", "0.3 mm", "0.4 mm", "0.5 mm",
                 "0.6 mm", "0.7 mm", "1.0 mm", "1.5 mm", "2.0 mm", "3.0 mm", "4.0 mm", "5.0 mm"]


class Styler:
    def __init__(self, header, base_char: str | None = None, base_para: str | None = None):
        self.header = header
        self.charprops = header.find(".//hh:charProperties", NS)
        self.paraprops = header.find(".//hh:paraProperties", NS)
        self.borderfills = header.find(".//hh:borderFills", NS)
        st0 = header.find(".//hh:styles/hh:style[@id='0']", NS)
        self.base_char = base_char or (st0.get("charPrIDRef") if st0 is not None else "0")
        self.base_para = base_para or (st0.get("paraPrIDRef") if st0 is not None else "0")
        self._char, self._para, self._bf, self._faces = {}, {}, {}, {}

    # ---- helpers -------------------------------------------------------------
    def _by_id(self, parent, tag, i):
        el = parent.find(f"hh:{tag}[@id='{i}']", NS)
        if el is None:
            el = parent.find(f"hh:{tag}", NS)
        return el

    @staticmethod
    def _new_id(parent, tag):
        return str(max(int(e.get("id")) for e in parent.findall(f"hh:{tag}", NS)) + 1)

    def font_ids(self, face: str) -> dict:
        """{lang attr: font id} for face, registering the face in every language slot if new."""
        if face in self._faces:
            return self._faces[face]
        out = {}
        for ff in self.header.iterfind(".//hh:fontface", NS):
            for f in ff.findall("hh:font", NS):
                if f.get("face") == face:
                    out[ff.get("lang").lower()] = f.get("id")
        if not out:
            for ff in self.header.iterfind(".//hh:fontface", NS):
                fonts = ff.findall("hh:font", NS)
                fid = str(max(int(f.get("id")) for f in fonts) + 1) if fonts else "0"
                el = etree.SubElement(ff, HH + "font")
                el.set("id", fid); el.set("face", face); el.set("type", "TTF"); el.set("isEmbedded", "0")
                ff.set("fontCnt", str(len(fonts) + 1))
                out[ff.get("lang").lower()] = fid
        self._faces[face] = out
        return out

    # ---- character style ------------------------------------------------------
    def char(self, size: float = 10, bold: bool = False, color: str | None = None, underline: bool = False,
             face: str | None = None, ratio: int = 100, spacing: int = 0, shade: str | None = None,
             italic: bool = False, underline_color: str | None = None) -> str:
        """size in pt; ratio = 장평 %, spacing = 자간 %; shade = background colour or None."""
        key = (round(size * 100), bool(bold), color, bool(underline), face, ratio, spacing, shade, bool(italic),
               underline_color)
        if key in self._char:
            return self._char[key]
        el = copy.deepcopy(self._by_id(self.charprops, "charPr", self.base_char))
        el.set("id", self._new_id(self.charprops, "charPr"))
        el.set("height", str(round(size * 100)))
        el.set("textColor", color or "#000000")
        el.set("shadeColor", shade or "none")
        for tag, v in (("ratio", ratio), ("spacing", spacing)):
            node = el.find(f"hh:{tag}", NS)
            if node is not None:
                for lang in list(node.attrib):
                    node.set(lang, str(v))
        if face:
            fr = el.find("hh:fontRef", NS)
            for lang, fid in self.font_ids(face).items():
                if fr is not None and fr.get(lang) is not None:
                    fr.set(lang, fid)
        for tag in ("bold", "italic"):
            for b in el.findall(f"hh:{tag}", NS):
                el.remove(b)
        ul = el.find("hh:underline", NS)
        anchor = ul if ul is not None else el.find("hh:strikeout", NS)
        for flag, tag in ((italic, "italic"), (bold, "bold")):
            if flag:
                new = etree.Element(HH + tag)
                if anchor is not None:
                    anchor.addprevious(new)
                else:
                    el.append(new)
        if ul is not None:
            ul.set("type", "BOTTOM" if underline else "NONE")
            ul.set("shape", ul.get("shape") or "SOLID")
            ul.set("color", underline_color or color or "#000000")
        self.charprops.append(el)
        self._char[key] = el.get("id")
        return self._char[key]

    def char_spec(self, spec: dict, **defaults) -> str:
        """char() from a preset dict: face, size, bold, color, ratio, spacing, shade, underline, italic."""
        m = {**defaults, **{k: v for k, v in spec.items() if v is not None}}
        return self.char(size=m.get("size", 10), bold=bool(m.get("bold", False)), color=m.get("color"),
                         underline=bool(m.get("underline", False)), face=m.get("face"),
                         ratio=m.get("ratio", 100), spacing=m.get("spacing", 0), shade=m.get("shade"),
                         italic=bool(m.get("italic", False)))

    # ---- paragraph style --------------------------------------------------------
    def para(self, key) -> str:
        """key = (align, left, indent, space_before, space_after, line_spacing_percent, keep_with_next).

        align: JUSTIFY LEFT RIGHT CENTER DISTRIBUTE; left/indent/spaces in HWPUNIT (1/100 pt;
        10 pt = 1000); negative indent = hanging indent.
        """
        key = tuple(key)
        if key in self._para:
            return self._para[key]
        align, left, intent, prev, nxt, line, keep = key
        if align not in ALIGN:
            raise ValueError(f"paragraph align must be one of {sorted(ALIGN)}: {align}")
        el = copy.deepcopy(self._by_id(self.paraprops, "paraPr", self.base_para))
        el.set("id", self._new_id(self.paraprops, "paraPr"))
        el.find("hh:align", NS).set("horizontal", align)
        bs = el.find("hh:breakSetting", NS)
        if bs is not None:
            bs.set("keepWithNext", "1" if keep else "0")
        for m in el.iterfind(".//hh:margin", NS):
            for tag, v in (("intent", intent), ("left", left), ("prev", prev), ("next", nxt)):
                node = m.find(f"hc:{tag}", NS)
                if node is not None:
                    node.set("value", str(v))
        for ls in el.iterfind(".//hh:lineSpacing", NS):
            ls.set("type", "PERCENT")
            ls.set("value", str(line))
        self.paraprops.append(el)
        self._para[key] = el.get("id")
        return self._para[key]

    # ---- border / fill ----------------------------------------------------------
    def border_fill(self, fill: str | None, edges) -> str:
        """edges = 4 x (type, width, colour) for left, right, top, bottom; e.g. ("SOLID", "0.12 mm", "#000000")."""
        key = (fill, tuple(tuple(e) for e in edges))
        if key in self._bf:
            return self._bf[key]
        tmpl = next((b for b in self.borderfills.findall("hh:borderFill", NS)
                     if b.find(".//hc:winBrush", NS) is not None), None)
        tmpl = tmpl if tmpl is not None else self.borderfills.find("hh:borderFill", NS)
        el = copy.deepcopy(tmpl)
        el.set("id", self._new_id(self.borderfills, "borderFill"))
        for side, spec in zip(("leftBorder", "rightBorder", "topBorder", "bottomBorder"), edges):
            b = el.find(f"hh:{side}", NS)
            if b is None:
                continue
            b.set("type", spec[0]); b.set("width", spec[1]); b.set("color", spec[2])
        diag = el.find("hh:diagonal", NS)
        if diag is not None:
            diag.set("type", "NONE")
        brush = el.find(".//hc:winBrush", NS)
        if brush is None:
            fb = el.find("hc:fillBrush", NS)
            if fb is None:
                fb = etree.SubElement(el, HC + "fillBrush")
            brush = etree.SubElement(fb, HC + "winBrush")
            brush.set("hatchColor", "#999999"); brush.set("alpha", "0")
        brush.set("faceColor", fill or "none")
        self.borderfills.append(el)
        self._bf[key] = el.get("id")
        return self._bf[key]

    def finish(self):
        """Update itemCnt attributes (call before saving)."""
        for parent, tag in ((self.charprops, "charPr"), (self.paraprops, "paraPr"),
                            (self.borderfills, "borderFill")):
            parent.set("itemCnt", str(len(parent.findall(f"hh:{tag}", NS))))


def nearest_border_width(mm: float) -> str:
    return min(BORDER_WIDTHS, key=lambda s: abs(float(s.split()[0]) - mm))
