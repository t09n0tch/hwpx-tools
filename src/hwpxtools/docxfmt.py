"""Bring DOCX formatting into a pypandoc-hwpx conversion, or style it by paragraph role.

pypandoc-hwpx keeps the text and structure but drops sizes, colours, alignment, picture sizes
and table borders. format_section() puts them back by aligning the converted text with the
DOCX text character by character:

  mode="docx"    every run and paragraph gets the DOCX values (font size, bold, colour,
                 underline, alignment, indents, spacing, picture sizes, table widths/borders)
  mode="preset"  paragraphs are classified into roles (heading, subhead, subhead2, body,
                 caption, cell, ref, pic) and styled from a preset JSON; bold/underline inside
                 body text still follow the DOCX. Picture sizes and table borders follow the DOCX.

Roles (preset mode):
  heading / subhead / subhead2 / subhead3   short paragraphs that start with an outline number
        ("1.", "1)", "가.", "(1)", "가)"); the depth comes from the order the numbering styles
        appear (the first style seen is "heading", the next "subhead", ...)
  caption   starts with one of preset["_rules"]["caption_prefixes"] (default "<그림", "<표")
  ref       starts with "[n]"
  cell      inside a table;  pic  holds only a picture;  body  everything else
"""
from __future__ import annotations

import re
import zipfile
from collections import Counter, namedtuple

from lxml import etree

from .core import HC, HP, drop_linesegs, norm, ptext, t_text, text_width
from .styles import Styler, nearest_border_width

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

RunFmt = namedtuple("RunFmt", "size bold color underline italic face")
LINE_FACTOR = 1.30                 # Word "auto" line multiple -> Hangul percent (single = 130%)
TWIP = 5                           # 1 twip (1/20 pt) = 5 HWPUNIT (1/100 pt)
EMU = 1 / 127                      # 1 EMU = 1/127 HWPUNIT (914400 EMU = 1 in = 7200 HWPUNIT)

DEFAULT_RULES = {
    "heading_max_len": 40,
    "outline": [                    # numbering styles that make a short paragraph a heading
        ["num_dot", r"^\d+\.(?!\d)"],
        ["num_paren", r"^\d+\)"],
        ["kor_dot", r"^[가나다라마바사아자차카타파하](\.|\s)"],
        ["paren_num", r"^\(\d+\)"],
        ["kor_paren", r"^[가나다라마바사아자차카타파하]\)"],
    ],
    "heading_extra": [r"^-\s*참고문헌", r"^참고문헌", r"^References?$"],
    "caption_prefixes": ["<그림", "<표"],
    "ref": r"^\[\d+\]",
}
ROLE_DEFAULTS = {"heading": 16, "subhead": 13, "subhead2": 12, "subhead3": 11, "body": 10,
                 "caption": 9, "cell": 9, "ref": 9, "pic": 10}


def _val(el, tag, attr="val"):
    if el is None:
        return None
    c = el.find(W + tag)
    return None if c is None else c.get(W + attr)


def _onoff(el, tag):
    if el is None:
        return None
    c = el.find(W + tag)
    if c is None:
        return None
    return c.get(W + "val") not in ("0", "false", "off")


class DocxInfo:
    """Formatting facts read straight from a DOCX (pandoc does not carry them)."""

    def __init__(self, path):
        z = zipfile.ZipFile(path)
        self.doc = etree.fromstring(z.read("word/document.xml"))
        self.styles = etree.fromstring(z.read("word/styles.xml")) if "word/styles.xml" in z.namelist() else None
        self.body = self.doc.find(W + "body")
        # styles: id -> (basedOn, rPr, pPr); defaults from docDefaults and the default paragraph style
        self._st, self.default_pstyle = {}, None
        d_rpr = d_ppr = None
        if self.styles is not None:
            for st in self.styles.findall(W + "style"):
                sid = st.get(W + "styleId")
                self._st[sid] = (_val(st, "basedOn"), st.find(W + "rPr"), st.find(W + "pPr"))
                if st.get(W + "type") == "paragraph" and st.get(W + "default") in ("1", "true"):
                    self.default_pstyle = sid
            dd = self.styles.find(W + "docDefaults")
            if dd is not None:
                d_rpr, d_ppr = dd.find(f"{W}rPrDefault/{W}rPr"), dd.find(f"{W}pPrDefault/{W}pPr")
        self.def_run = {"sz": 20, "b": False, "i": False, "color": None, "u": False, "face": None}
        self.def_run.update(self._rpr(d_rpr))
        self.def_para = {"jc": None, "left": 0, "hanging": 0, "firstLine": 0,
                         "before": None, "after": None, "line": None, "lineRule": None}
        self.def_para.update(self._ppr(d_ppr))
        self.paras, self.chars, self.blips = [], [], []
        for p in self.body.iter(W + "p"):
            idx = len(self.paras)
            ppr = p.find(W + "pPr")
            pstyle = _val(ppr, "pStyle") or self.default_pstyle
            self.paras.append(self._para(ppr, pstyle))
            prun = dict(self.def_run)
            for _, rpr, _ in self._chain(pstyle):
                prun.update(self._rpr(rpr))
            for r in p.iter(W + "r"):
                fmt = self._run(r.find(W + "rPr"), prun)
                for t in r.findall(W + "t"):
                    for ch in t.text or "":
                        if not ch.isspace():
                            self.chars.append((ch, fmt, idx))
            for blip in p.iter(A + "blip"):
                holder = blip
                while holder is not None and holder.tag not in (WP + "inline", WP + "anchor"):
                    holder = holder.getparent()
                if holder is None:
                    continue
                ext = holder.find(WP + "extent")
                self.blips.append((idx, int(ext.get("cx")), int(ext.get("cy"))))
        self.tables = list(self.body.iter(W + "tbl"))

    def _chain(self, sid):
        """Style records from the root ancestor down to sid."""
        out, seen = [], set()
        while sid and sid in self._st and sid not in seen:
            seen.add(sid)
            out.append(self._st[sid])
            sid = self._st[sid][0]
        return list(reversed(out))

    @staticmethod
    def _rpr(rpr) -> dict:
        """Only the properties this rPr sets."""
        d = {}
        if rpr is None:
            return d
        sz = _val(rpr, "sz")
        if sz:
            d["sz"] = int(float(sz))
        for tag in ("b", "i"):
            v = _onoff(rpr, tag)
            if v is not None:
                d[tag] = v
        color = _val(rpr, "color")
        if color:
            d["color"] = None if color == "auto" else "#" + color.upper()
        u = _val(rpr, "u")
        if u:
            d["u"] = u != "none"
        f = rpr.find(W + "rFonts")
        if f is not None:
            face = f.get(W + "eastAsia") or f.get(W + "ascii") or f.get(W + "hAnsi")
            if face:
                d["face"] = face
        return d

    @staticmethod
    def _ppr(ppr) -> dict:
        d = {}
        if ppr is None:
            return d
        jc = _val(ppr, "jc")
        if jc:
            d["jc"] = jc
        ind = ppr.find(W + "ind")
        if ind is not None:
            for k, alt in (("left", "start"), ("hanging", None), ("firstLine", None)):
                v = ind.get(W + k) or (ind.get(W + alt) if alt else None)
                if v is not None:
                    d[k] = int(float(v))
            if "hanging" in d:
                d["firstLine"] = 0
            elif "firstLine" in d:
                d["hanging"] = 0
        sp = ppr.find(W + "spacing")
        if sp is not None:
            for k in ("before", "after", "line", "lineRule"):
                if sp.get(W + k) is not None:
                    d[k] = sp.get(W + k)
        return d

    def _run(self, rpr, base) -> RunFmt:
        d = dict(base)
        for _, srpr, _ in self._chain(_val(rpr, "rStyle")):
            d.update(self._rpr(srpr))
        d.update(self._rpr(rpr))
        return RunFmt(d["sz"] / 2, bool(d["b"]), d["color"], bool(d["u"]), bool(d["i"]), d["face"])

    def _para(self, ppr, pstyle):
        d = dict(self.def_para)
        for _, _, sppr in self._chain(pstyle):
            d.update(self._ppr(sppr))
        d.update(self._ppr(ppr))
        return {"jc": d["jc"], "left": d["left"], "hanging": d["hanging"], "firstLine": d["firstLine"],
                "spacing": {k: d[k] for k in ("before", "after", "line", "lineRule")}}

    def para_key(self, info, pic_only=False):
        align = {"center": "CENTER", "right": "RIGHT", "end": "RIGHT", "left": "LEFT",
                 "start": "LEFT", "distribute": "DISTRIBUTE"}.get(info["jc"], "JUSTIFY")
        if info["hanging"]:
            left, intent = info["left"] * TWIP, -info["hanging"] * TWIP
        else:
            left, intent = info["left"] * TWIP, info["firstLine"] * TWIP
        sp = info["spacing"]
        prev = int(float(sp["before"] or 0)) * TWIP
        nxt = int(float(sp["after"] or 0)) * TWIP
        line = 160
        if sp["line"] and sp["lineRule"] in (None, "auto"):
            line = round(float(sp["line"]) / 240 * LINE_FACTOR * 100)
        return (align, max(left, 0), intent, prev, nxt, 100 if pic_only else line, False)


# ------------------------------------------------------------------ mapping ----
def map_runs(sec, info: DocxInfo):
    """run element -> RunFmt, paragraph -> DOCX paragraph index. Text the DOCX has but the
    conversion lost (deleted revisions, fields) is skipped; a real mismatch stops the mapping."""
    run_map, para_map = {}, {}
    k, dchars = 0, info.chars
    lost = False
    for p in sec.iter(HP + "p"):
        for r in p.findall(HP + "run"):
            ts = r.findall(HP + "t")
            if not ts:
                continue
            txt = [c for c in "".join(t_text(t) for t in ts) if not c.isspace()]
            if not txt or lost:
                continue
            seg = []
            for c in txt:
                j = k
                while j < len(dchars) and dchars[j][0] != c:
                    j += 1
                if j == len(dchars):
                    lost = True
                    break
                seg.append(dchars[j])
                k = j + 1
            if not seg:
                continue
            run_map[r] = Counter(s[1] for s in seg).most_common(1)[0][0]
            para_map.setdefault(p, seg[0][2])
    if lost:
        print(f"  [warn] DOCX text alignment stopped early ({len(run_map)} runs mapped); "
              "later runs keep default formatting")
    cpics = list(sec.iter(HP + "pic"))
    if len(cpics) == len(info.blips):
        for pic, (pidx, _, _) in zip(cpics, info.blips):
            p = pic.getparent()
            while p.tag != HP + "p":
                p = p.getparent()
            para_map.setdefault(p, pidx)
    return run_map, para_map


# ----------------------------------------------------------------- roles ----
class RoleTagger:
    def __init__(self, rules=None):
        self.rules = {**DEFAULT_RULES, **(rules or {})}
        self.outline = [(name, re.compile(rx)) for name, rx in self.rules["outline"]]
        self.extra = [re.compile(rx) for rx in self.rules["heading_extra"]]
        self.ref = re.compile(self.rules["ref"])
        self.stack: list[str] = []

    def heading_style(self, p):
        """Outline style name of a heading paragraph, or None."""
        raw = ptext(p).lstrip()
        if not raw or len(norm(raw)) > self.rules["heading_max_len"]:
            return None
        if any(rx.search(raw) for rx in self.extra):
            return "_top"
        for name, rx in self.outline:
            if rx.search(raw):
                return name
        return None

    def role(self, p) -> str:
        if any(a.tag == HP + "tc" for a in p.iterancestors()):
            return "cell"
        s = norm(ptext(p))
        if not s:
            return "pic" if p.find(f".//{HP}pic") is not None else "body"
        if s.startswith(tuple(self.rules["caption_prefixes"])):
            return "caption"
        if self.ref.search(s):
            return "ref"
        style = self.heading_style(p)
        if style is None:
            return "body"
        if style == "_top":
            self.stack = []
            return "heading"
        if style in self.stack:
            del self.stack[self.stack.index(style) + 1:]
        else:
            self.stack.append(style)
        depth = len(self.stack)
        return ["heading", "subhead", "subhead2", "subhead3"][min(depth, 4) - 1]


NUM_RX = re.compile(r"^(\s*)(\(\d+\)|\d+\.(?!\d)|\d+\)|[가나다라마바사아자차카타파하][.)]?|-)(\s*)(.*)$", re.S)


def style_heading(p, spec: dict, st: Styler, runs=None, keep_docx_bold=None):
    """Restyle a heading paragraph: all text with spec, the outline number in its own run
    styled with spec["number"] (colour, shade, ...). spec["number"] options:
    paren=false drops ")" ("1)" -> "1"), pad=true puts a space each side (for shaded boxes).
    A Korean letter without its period ("다 연구의 ...") gets one ("다.")."""
    runs = runs if runs is not None else [r for r in p.findall(HP + "run") if r.find(HP + "t") is not None]
    if not runs:
        return
    base = st.char_spec(spec)
    for r in runs:
        r.set("charPrIDRef", base)
    if "number" in spec:
        t0 = runs[0].find(HP + "t")
        m = NUM_RX.match(t0.text or "") if len(t0) == 0 else None
        # number and title in one run, or the number alone in the first run
        if m and (m.group(4) or (len(runs) > 1 and m.group(0).strip() == m.group(2))):
            num = m.group(2)
            if re.fullmatch(r"[가-힣]", num):
                num += "."
            if spec["number"].get("paren") is False:
                num = num.strip("()") if num.startswith("(") else num.rstrip(")")
            if spec["number"].get("pad"):
                num = " " + num + " "
            num_run = etree.Element(HP + "run")
            num_run.set("charPrIDRef", st.char_spec({**spec, **spec["number"]}))
            etree.SubElement(num_run, HP + "t").text = m.group(1) + num
            if m.group(4):
                t0.text = " " + m.group(4)
                runs[0].addprevious(num_run)
            else:                       # replace the number-only run; title run starts with a space
                runs[0].addprevious(num_run)
                runs[0].getparent().remove(runs[0])
                t1 = runs[1].find(HP + "t")
                if t1 is not None and len(t1) == 0 and not (t1.text or "").startswith(" "):
                    t1.text = " " + (t1.text or "").lstrip()
    if "para" in spec:
        p.set("paraPrIDRef", st.para(spec["para"]))
    drop_linesegs(p)


# ------------------------------------------------------------- formatting ----
def format_section(sec, header, info: DocxInfo | None, mode="preset", preset=None, styler=None,
                   default_face=None, protect=()):
    """Apply DOCX or preset formatting to one converted section (in place). Returns the Styler.
    protect: paragraphs left as they are (in preset mode)."""
    preset = preset or {}
    st = styler or Styler(header)
    run_map, para_map = map_runs(sec, info) if info else ({}, {})
    tagger = RoleTagger(preset.get("_rules"))
    for p in sec.iter(HP + "p"):
        runs = p.findall(HP + "run")
        _spread(runs, run_map)
        text_runs = [r for r in runs if r.find(HP + "t") is not None]
        if mode == "docx":
            for r in text_runs:
                f = run_map.get(r)
                if f:
                    r.set("charPrIDRef", st.char(f.size, f.bold, f.color, f.underline,
                                                 face=default_face or f.face, italic=f.italic))
            if p in para_map:
                pic_only = not any(r in run_map for r in runs) and p.find(f".//{HP}pic") is not None
                p.set("paraPrIDRef", st.para(info.para_key(info.paras[para_map[p]], pic_only)))
            continue
        role = tagger.role(p)                      # (also for protected paragraphs: keeps heading depth)
        if p in protect:
            continue
        spec = dict(preset.get(role, {}))
        if role.startswith("subhead") and role not in preset:
            spec = dict(preset.get("subhead", {}))
        spec.setdefault("size", ROLE_DEFAULTS.get(role, 10))
        if default_face:
            spec.setdefault("face", default_face)
        if role in ("heading", "subhead", "subhead2", "subhead3"):
            spec.setdefault("bold", True)
            style_heading(p, spec, st, text_runs)
            if "para" not in spec:
                p.set("paraPrIDRef", st.para(("LEFT", 0, 0, 600 if role == "heading" else 300, 200, 160, True)))
            continue
        label_runs = []
        if role == "caption" and "label" in spec:   # "<그림 1>" styled apart, up to the run holding '>'
            for r in text_runs:
                label_runs.append(r)
                if ">" in "".join(t_text(t) for t in r.findall(HP + "t")):
                    break
        for r in text_runs:
            f = run_map.get(r)
            sub = spec["label"] if r in label_runs else {}
            m = {**spec, **sub}
            if m.get("bold") is None and f:
                m["bold"] = f.bold
            if f and f.underline:
                m["underline"] = True
            r.set("charPrIDRef", st.char_spec(m))
        if "para" in spec:
            key = spec["para"]
        elif role == "cell":
            jc = info.paras[para_map[p]]["jc"] if (info and p in para_map) else None
            key = ({"center": "CENTER", "right": "RIGHT"}.get(jc, "LEFT"), 0, 0, 0, 0, 130, False)
        elif role == "ref":
            hang = info.paras[para_map[p]]["hanging"] if (info and p in para_map) else 0
            key = ("LEFT", 0, -hang * TWIP, 0, 200, 130, False)   # LEFT: long URLs stretch justified lines
        elif role == "pic":
            key = ("CENTER", 0, 0, 0, 0, 100, True)
        elif role == "caption":
            key = ("CENTER", 0, 0, 0, 600, 130, False)
        else:
            key = info.para_key(info.paras[para_map[p]]) if (info and p in para_map) else \
                ("JUSTIFY", 0, 0, 0, 0, 160, False)
        p.set("paraPrIDRef", st.para(key))
    _merge_runs(sec)
    if info:
        size_pictures(sec, info)
        style_tables(sec, info, st)
    return st


def _spread(runs, run_map):
    """Whitespace-only runs take the formatting of a neighbour."""
    last = None
    for r in runs:
        if r in run_map:
            last = run_map[r]
        elif last is not None and r.find(HP + "t") is not None:
            run_map[r] = last
    nxt = None
    for r in reversed(runs):
        if r in run_map:
            nxt = run_map[r]
        elif nxt is not None and r.find(HP + "t") is not None:
            run_map[r] = nxt


def _merge_runs(sec):
    """Join adjacent plain-text runs that ended up with the same character style."""
    for p in sec.iter(HP + "p"):
        prev = None
        for r in list(p.findall(HP + "run")):
            kids = list(r)
            simple = len(kids) == 1 and kids[0].tag == HP + "t" and len(kids[0]) == 0
            if simple and prev is not None and prev.get("charPrIDRef") == r.get("charPrIDRef"):
                prev[0].text = (prev[0].text or "") + (kids[0].text or "")
                p.remove(r)
                continue
            prev = r if simple else None


def set_picture_size(pic, wd: int, ht: int):
    for tag in ("orgSz", "curSz", "sz"):
        e = pic.find(HP + tag)
        if e is not None:
            e.set("width", str(wd)); e.set("height", str(ht))
    rect = pic.find(HP + "imgRect")
    if rect is not None:
        for name, (x, y) in zip(("pt0", "pt1", "pt2", "pt3"), ((0, 0), (wd, 0), (wd, ht), (0, ht))):
            pt = rect.find(HC + name)
            if pt is not None:
                pt.set("x", str(x)); pt.set("y", str(y))
    rot = pic.find(HP + "rotationInfo")
    if rot is not None:
        rot.set("centerX", str(wd // 2)); rot.set("centerY", str(ht // 2))


def size_pictures(sec, info: DocxInfo):
    """DOCX picture sizes (pypandoc-hwpx caps them at 15 cm), limited to the text width."""
    cpics = list(sec.iter(HP + "pic"))
    if len(cpics) != len(info.blips):
        print(f"  [warn] {len(cpics)} pictures in HWPX vs {len(info.blips)} in DOCX: sizes not restored")
        return
    tw = text_width(sec)
    for pic, (_, cx, cy) in zip(cpics, info.blips):
        wd, ht = round(cx * EMU), round(cy * EMU)
        if wd > tw:
            ht, wd = round(ht * tw / wd), tw
        set_picture_size(pic, wd, ht)


BORDER_T = {"single": "SOLID", "dashed": "DASH", "dotted": "DOT", "double": "DOUBLE_SLIM", "thick": "SOLID"}


def _border(b):
    if b is None or b.get(W + "val") in (None, "nil", "none"):
        return ("NONE", "0.1 mm", "#000000")
    mm = int(float(b.get(W + "sz") or 4)) / 8 * 0.3528
    color = b.get(W + "color")
    color = "#000000" if color in (None, "auto") else "#" + color.upper()
    return (BORDER_T.get(b.get(W + "val"), "SOLID"), nearest_border_width(mm), color)


def _style_cell_margins(info, tbl):
    sid = _val(tbl.find(W + "tblPr"), "tblStyle")
    st = None
    if sid and info.styles is not None:
        st = info.styles.find(f"{W}style[@{W}styleId='{sid}']")
    res = {}
    for src in (st.find(f"{W}tblPr/{W}tblCellMar") if st is not None else None,
                tbl.find(f"{W}tblPr/{W}tblCellMar")):
        if src is None:
            continue
        for side in ("top", "left", "bottom", "right"):
            e = src.find(W + side)
            if e is None and side in ("left", "right"):
                e = src.find(W + {"left": "start", "right": "end"}[side])
            if e is not None:
                res[side] = int(float(e.get(W + "w") or 0))
    return res


def style_tables(sec, info: DocxInfo, st: Styler):
    """Table widths, borders, shading, cell margins and header rows from the DOCX."""
    ctables = list(sec.iter(HP + "tbl"))
    if len(ctables) != len(info.tables):
        print(f"  [warn] {len(ctables)} tables in HWPX vs {len(info.tables)} in DOCX: table formatting skipped")
        return
    tw = text_width(sec)
    for ti, (ct, dt) in enumerate(zip(ctables, info.tables)):
        grid_el = dt.find(W + "tblGrid")
        if grid_el is None:
            continue
        grid = [int(float(g.get(W + "w") or 0)) for g in grid_el.findall(W + "gridCol")]
        total = sum(grid) * TWIP or tw
        scale = min(1.0, tw / total)
        tblpr = dt.find(W + "tblPr")
        tb = tblpr.find(W + "tblBorders") if tblpr is not None else None
        tbget = (lambda s: tb.find(W + s) if tb is not None else None)
        rows = dt.findall(W + "tr")
        nrows, ncols = len(rows), len(grid)
        origin = {}
        for r_i, tr in enumerate(rows):
            trpr = tr.find(W + "trPr")
            c_i = int(_val(trpr, "gridBefore") or 0) if trpr is not None else 0
            hdr = bool(_onoff(trpr, "tblHeader")) if trpr is not None else False
            for tc in tr.findall(W + "tc"):
                tcpr = tc.find(W + "tcPr")
                span = int(_val(tcpr, "gridSpan") or 1)
                vm = tcpr.find(W + "vMerge") if tcpr is not None else None
                if vm is None or vm.get(W + "val") == "restart":
                    origin[(c_i, r_i)] = (tc, hdr)
                c_i += span
        margins = _style_cell_margins(info, dt)
        ct.find(HP + "sz").set("width", str(round(total * scale)))
        im = ct.find(HP + "inMargin")
        for side in ("left", "right", "top", "bottom"):
            if side in margins and im is not None:
                im.set(side, str(margins[side] * TWIP))
        if _val(tblpr, "jc") == "center":
            ct.find(HP + "pos").set("horzAlign", "CENTER")
        for tc in ct.findall(f"{HP}tr/{HP}tc"):
            addr = tc.find(HP + "cellAddr")
            col, row = int(addr.get("colAddr")), int(addr.get("rowAddr"))
            span = tc.find(HP + "cellSpan")
            cs, rs = int(span.get("colSpan")), int(span.get("rowSpan"))
            tc.find(HP + "cellSz").set("width", str(round(sum(grid[col:col + cs]) * TWIP * scale)))
            if (col, row) not in origin:
                continue
            dtc, hdr = origin[(col, row)]
            tcpr = dtc.find(W + "tcPr")
            tcb = tcpr.find(W + "tcBorders") if tcpr is not None else None

            def edge(side, outer, inner, alt=None):
                e = tcb.find(W + side) if tcb is not None else None
                if e is None and alt and tcb is not None:
                    e = tcb.find(W + alt)
                if e is not None:
                    return _border(e)
                return _border(tbget(outer) if outer else tbget(inner))

            edges = (edge("left", "left" if col == 0 else None, "insideV", "start"),
                     edge("right", "right" if col + cs == ncols else None, "insideV", "end"),
                     edge("top", "top" if row == 0 else None, "insideH"),
                     edge("bottom", "bottom" if row + rs == nrows else None, "insideH"))
            shd = tcpr.find(W + "shd") if tcpr is not None else None
            fill = shd.get(W + "fill") if shd is not None else None
            fill = None if fill in (None, "auto") else "#" + fill.upper()
            tc.set("borderFillIDRef", st.border_fill(fill, edges))
            if hdr:
                tc.set("header", "1")
            va = _val(tcpr, "vAlign")
            tc.find(HP + "subList").set("vertAlign", {"center": "CENTER", "bottom": "BOTTOM"}.get(va, "TOP"))
            cm = tc.find(HP + "cellMargin")
            tcmar = tcpr.find(W + "tcMar") if tcpr is not None else None
            for side in ("left", "right", "top", "bottom"):
                v = None
                if tcmar is not None and tcmar.find(W + side) is not None:
                    v = int(float(tcmar.find(W + side).get(W + "w") or 0))
                    tc.set("hasMargin", "1")
                elif side in margins:
                    v = margins[side]
                if v is not None and cm is not None:
                    cm.set(side, str(v * TWIP))
