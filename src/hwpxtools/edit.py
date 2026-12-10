"""Edits on finished HWPX files: text replacement, picture size, object margins, table import."""
from __future__ import annotations

import copy

from lxml import etree

from .core import HP, MM, NS, Hwpx, HwpxError, drop_linesegs, find_caption, norm, ptext
from .docxfmt import set_picture_size


# ------------------------------------------------------------- replace text ----
def read_fixes(path):
    """TSV: 'old<TAB>new' per line, '#' comments. '=old' = a run whose whole text is old;
    '*old' = every occurrence (each inside one run)."""
    out = []
    with open(path, encoding="utf-8") as fh:
        for n, line in enumerate(fh, 1):
            line = line.rstrip("\n")
            if not line.strip() or line.lstrip().startswith("#"):
                continue
            if "\t" not in line:
                raise HwpxError(f"{path}:{n}: expected old<TAB>new")
            out.append(tuple(line.split("\t", 1)))
    return out


def replace_text(doc: Hwpx, fixes, verbose=True) -> int:
    """Replace phrases keeping the run's formatting. Each phrase must lie inside one run.
    Plain phrases must occur exactly once in the document (so a fix never lands in the wrong
    place); '*phrase' replaces every occurrence; '=phrase' matches a run's whole text."""
    ts = [t for sec in doc.sections() for t in sec.iter(HP + "t")]
    whole = "".join(t.text or "" for t in ts)
    touched = set()
    for old, new in fixes:
        if old.startswith("="):
            old = old[1:]
            hits = [t for t in ts if (t.text or "").strip() == old and len(t) == 0]
            if len(hits) != 1:
                raise HwpxError(f"exact fix: {len(hits)} runs are exactly {old!r} (need 1)")
        elif old.startswith("*"):
            old = old[1:]
            hits = [t for t in ts if t.text and old in t.text]
            if not hits:
                raise HwpxError(f"not found inside any run: {old!r}")
        else:
            n = whole.count(old)
            hits = [t for t in ts if t.text and old in t.text]
            if n != 1 or len(hits) != 1 or hits[0].text.count(old) != 1:
                raise HwpxError(f"{old!r}: found {n}x in the text, {len(hits)}x inside one run (need exactly 1; "
                                "use '*' for all, or a longer phrase)")
        for t in hits:
            t.text = t.text.replace(old, new)
            p = t
            while p.tag != HP + "p":
                p = p.getparent()
            touched.add(p)
        if verbose:
            print(f"  {old!r} -> {new!r}" + (f" ({len(hits)}x)" if len(hits) > 1 else ""))
    for p in touched:
        drop_linesegs(p)
    return len(fixes)


# ------------------------------------------------------------------ pictures ----
def _caption_pictures(doc: Hwpx, label: str, all_before: bool):
    for sec in doc.sections():
        top = sec.findall(HP + "p")
        try:
            ci = find_caption(top, label)
        except HwpxError:
            continue
        pics, paras = [], [top[ci]]
        if top[ci].find(f".//{HP}pic") is not None:
            pics.append(top[ci].find(f".//{HP}pic"))
        k = ci - 1
        while k >= 0 and top[k].find(f".//{HP}pic") is not None and (all_before or not pics):
            pics.append(top[k].find(f".//{HP}pic")); paras.append(top[k]); k -= 1
        if pics:
            return list(reversed(pics)), paras
    raise HwpxError(f"no picture at caption {label!r}")


def all_pictures(doc: Hwpx, until: str | None = None):
    """Every picture in top-level order, stopping at the paragraph starting with `until`."""
    out = []
    for sec in doc.sections():
        for p in sec.findall(HP + "p"):
            if until and norm(ptext(p)).startswith(norm(until)):
                return out
            out += p.findall(f".//{HP}pic")
    return out


def scale_pictures(doc: Hwpx, factor=None, width_mm=None, label=None, all_before=False, verbose=True):
    """Scale pictures keeping the aspect ratio: by factor, or to width_mm.
    label: the caption ('<그림 1>') whose picture(s) to scale; None = every picture."""
    if label:
        pics, paras = _caption_pictures(doc, label, all_before)
    else:
        pics, paras = all_pictures(doc), []
    for pic in pics:
        cur = pic.find(HP + "curSz")
        w0, h0 = int(cur.get("width")), int(cur.get("height"))
        f = factor if factor else (width_mm * MM) / w0
        set_picture_size(pic, round(w0 * f), round(h0 * f))
        if verbose:
            print(f"  picture {w0 / MM:.1f} x {h0 / MM:.1f} mm -> {w0 * f / MM:.1f} x {h0 * f / MM:.1f} mm")
        p = pic
        while p.tag != HP + "p":
            p = p.getparent()
        paras.append(p)
    for p in paras:
        drop_linesegs(p)
    return len(pics)


def figure_tables(doc: Hwpx, prefixes=("<그림", "<표"), until=None):
    """Tables in a paragraph followed by a caption paragraph (tables used as figures)."""
    out = []
    for sec in doc.sections():
        top = sec.findall(HP + "p")
        for i, p in enumerate(top):
            if until and norm(ptext(p)).startswith(norm(until)):
                return out
            nxt = norm(ptext(top[i + 1])) if i + 1 < len(top) else ""
            if nxt.startswith(tuple(prefixes)):
                out += p.findall(f"{HP}run/{HP}tbl")
    return out


def set_out_margin(objs, top=None, bottom=None, left=None, right=None) -> int:
    """Outer margin (개체 속성 > 여백 > 바깥 여백) in mm on pictures / tables."""
    for o in objs:
        om = o.find(HP + "outMargin")
        if om is None:
            om = etree.SubElement(o, HP + "outMargin")
            for side in ("left", "right", "top", "bottom"):
                om.set(side, "0")
        for side, v in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
            if v is not None:
                om.set(side, str(round(v * MM)))
    return len(objs)


# --------------------------------------------------------------- table import ----
GROUP = {"charPr": "charProperties", "paraPr": "paraProperties", "borderFill": "borderFills"}
REF = {"charPrIDRef": "charPr", "paraPrIDRef": "paraPr", "borderFillIDRef": "borderFill"}
LANG_ATTR = {"HANGUL": "hangul", "LATIN": "latin", "HANJA": "hanja", "JAPANESE": "japanese",
             "OTHER": "other", "SYMBOL": "symbol", "USER": "user"}


class StyleImporter:
    """Copy styles referenced by elements of another HWPX into doc's header (reusing equal ones)."""

    def __init__(self, dhdr, thdr):
        self.dhdr, self.thdr = dhdr, thdr
        self.dparent = {tag: dhdr.find(f".//hh:{g}", NS) for tag, g in GROUP.items()}
        self.tparent = {tag: thdr.find(f".//hh:{g}", NS) for tag, g in GROUP.items()}
        self.tfaces = {ff.get("lang"): {f.get("id"): f.get("face") for f in ff.findall("hh:font", NS)}
                       for ff in thdr.iterfind(".//hh:fontface", NS)}
        self.done = {}

    def _font_id(self, lang, face):
        ff = self.dhdr.find(f".//hh:fontface[@lang='{lang}']", NS)
        fonts = ff.findall("hh:font", NS)
        for f in fonts:
            if f.get("face") == face:
                return f.get("id")
        el = etree.SubElement(ff, "{%s}font" % NS["hh"])
        el.set("id", str(max(int(f.get("id")) for f in fonts) + 1 if fonts else 0))
        el.set("face", face); el.set("type", "TTF"); el.set("isEmbedded", "0")
        ff.set("fontCnt", str(len(fonts) + 1))
        return el.get("id")

    def style(self, tag, tid):
        key = (tag, tid)
        if key in self.done:
            return self.done[key]
        src = self.tparent[tag].find(f"hh:{tag}[@id='{tid}']", NS)
        el = copy.deepcopy(src)
        self.remap(el)
        if tag == "charPr":
            fr = el.find("hh:fontRef", NS)
            for lang, attr in LANG_ATTR.items():
                if fr is not None and fr.get(attr) is not None and lang in self.tfaces:
                    fr.set(attr, self._font_id(lang, self.tfaces[lang][fr.get(attr)]))
        body = lambda e: etree.tostring(e).replace(b' id="%s"' % e.get("id").encode(), b"")
        for ex in self.dparent[tag].findall(f"hh:{tag}", NS):
            el.set("id", ex.get("id"))
            if body(ex) == body(el):
                self.done[key] = ex.get("id")
                return self.done[key]
        el.set("id", str(max(int(e.get("id")) for e in self.dparent[tag].findall(f"hh:{tag}", NS)) + 1))
        self.dparent[tag].append(el)
        self.done[key] = el.get("id")
        return self.done[key]

    def remap(self, root):
        for e in root.iter():
            for attr, tag in REF.items():
                if e.get(attr) is not None:
                    e.set(attr, self.style(tag, e.get(attr)))

    def finish(self):
        for tag, parent in self.dparent.items():
            parent.set("itemCnt", str(len(parent.findall(f"hh:{tag}", NS))))


def insert_table(doc: Hwpx, table_doc: Hwpx, label: str, table_index: int = 0, verbose=True):
    """Replace the picture of the figure captioned `label` with a table from table_doc
    (its n-th top-level table), importing every style the table uses."""
    imp = StyleImporter(doc.header, table_doc.header)
    tsec = table_doc.sections()[0]
    holders = [p for p in tsec.findall(HP + "p") if p.find(f".//{HP}tbl") is not None]
    if table_index >= len(holders):
        raise HwpxError(f"table file has {len(holders)} tables")
    tp = holders[table_index]
    tbl_run = next(r for r in tp.findall(HP + "run") if r.find(HP + "tbl") is not None)
    tbl = copy.deepcopy(tbl_run.find(HP + "tbl"))
    imp.remap(tbl)
    for sec in doc.sections():
        top = sec.findall(HP + "p")
        try:
            ci = find_caption(top, label)
        except HwpxError:
            continue
        cap = top[ci]
        pic_p = cap if cap.find(f".//{HP}pic") is not None else top[ci - 1]
        pic = pic_p.find(f".//{HP}pic")
        if pic is None:
            raise HwpxError(f"no picture at {label!r}")
        ids = [int(e.get("id")) for e in sec.iter(HP + "tbl", HP + "pic") if (e.get("id") or "").isdigit()]
        tbl.set("id", str(max(ids, default=0) + 1))
        new_p = etree.Element(HP + "p")
        for a, v in (("id", "2147483648"), ("paraPrIDRef", imp.style("paraPr", tp.get("paraPrIDRef"))),
                     ("styleIDRef", "0"), ("pageBreak", "0"), ("columnBreak", "0"), ("merged", "0")):
            new_p.set(a, v)
        run = etree.SubElement(new_p, HP + "run")
        run.set("charPrIDRef", imp.style("charPr", tbl_run.get("charPrIDRef")))
        run.append(tbl)
        if pic_p is cap:
            r = pic.getparent()
            r.remove(pic)
            if len(r) == 0:
                cap.remove(r)
            cap.addprevious(new_p)
        else:
            new_p.set("paraPrIDRef", pic_p.get("paraPrIDRef"))
            pic_p.addprevious(new_p)
            pic_p.getparent().remove(pic_p)
        drop_linesegs(cap)
        imp.finish()
        if verbose:
            print(f"  {label}: picture -> table {tbl.get('rowCnt')} x {tbl.get('colCnt')}, "
                  f"{len(imp.done)} styles imported")
        return
    raise HwpxError(f"no caption {label!r}")
