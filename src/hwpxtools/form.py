"""Fill an HWPX form (e.g. a government proposal template) with the content of a DOCX.

The form keeps everything it has (cover page, tables, page settings, the part after the
region); inside the region each form heading stays and the DOCX paragraphs that follow the
matching DOCX heading are put under it. Guide boxes ("작성 요령") and placeholder blank lines
are removed. Matching is by heading number: "1." in the DOCX goes under "1." in the form,
"2)" under the form's "2)" of the same chapter, named headings (e.g. 참고문헌) by name.
A DOCX "n)" for which the form has no heading stays ordinary content.

Profile (TOML or JSON) — all keys optional, defaults shown:

    [headings]
    outline = ['^(\\d+)\\.(?!\\d)', '^(\\d+)\\)']   # level 1, level 2; group 1 = number
    named   = { ref = '^-?\\s*참고문헌' }           # more level-1 headings, matched by name
    max_len = 40                                    # longer paragraphs are never headings

    [region]
    start = ''    # text (spaces ignored) the first rebuilt paragraph starts with; '' = first heading
    stop  = ''    # text the first paragraph after the region starts with; '' = end of the section

    [remove]
    boxes = ['작성요령']      # drop form paragraphs whose text (spaces ignored) contains any of these
    blank_lines = true

    [[copy_cells]]            # copy cell text from a DOCX table into the form table
    table = '과제명'          # both tables contain this text
    cells = [[2, 0], [2, 1]]  # [column, row]
"""
from __future__ import annotations

import copy
import json
import re
import tomllib
from pathlib import Path

from lxml import etree

from .core import HP, Hwpx, HwpxError, drop_linesegs, norm, ptext

DEFAULT_PROFILE = {
    "headings": {"outline": [r"^(\d+)\.(?!\d)", r"^(\d+)\)"], "named": {"ref": r"^-?\s*참고문헌"},
                 "max_len": 40},
    "region": {"start": "", "stop": ""},
    "remove": {"boxes": ["작성요령"], "blank_lines": True},
    "copy_cells": [],
}


def load_config(path) -> dict:
    if not path:
        return {}
    p = Path(path)
    if not p.is_file():                 # a built-in name, e.g. "barun-gothic" or "nrf-proposal"
        base = Path(__file__).parent
        cands = [base / d / (p.name + ext) for d in ("presets", "profiles") for ext in ("", ".json", ".toml")]
        p = next((c for c in cands if c.is_file()), None)
        if p is None:
            raise HwpxError(f"config not found: {path} (built-in names: `hwpx list`)")
    if p.suffix == ".toml":
        return tomllib.loads(p.read_text(encoding="utf-8"))
    return json.loads(p.read_text(encoding="utf-8"))


def merged_profile(profile: dict | None) -> dict:
    out = copy.deepcopy(DEFAULT_PROFILE)
    for k, v in (profile or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k].update(v)
        else:
            out[k] = v
    return out


class Headings:
    def __init__(self, prof):
        h = prof["headings"]
        self.levels = [re.compile(rx) for rx in h["outline"]]
        self.named = {name: re.compile(rx) for name, rx in h["named"].items()}
        self.max_len = h["max_len"]

    def key(self, p, main, allowed=None):
        """(chapter, 0) for level 1, (chapter, n) for level 2, (name, 0) for named; else None."""
        raw = ptext(p).strip()
        if not raw or len(norm(raw)) > self.max_len:
            return None
        for name, rx in self.named.items():
            if rx.search(raw):
                return (name, 0)
        m = self.levels[0].search(raw)
        if m:
            return (int(m.group(1)), 0)
        if len(self.levels) > 1 and main is not None:
            m = self.levels[1].search(raw)
            if m:
                k = (main, int(m.group(1)))
                if allowed is None or k in allowed:
                    return k
        return None


def _merge_text_runs(p):
    """Join a heading's plain text runs into its first run (form headings are often split)."""
    trs = [r for r in p.findall(HP + "run") if r.find(HP + "t") is not None]
    if len(trs) < 2 or any(len(r) != 1 or len(r[0]) != 0 for r in trs):
        return
    trs[0][0].text = "".join(r[0].text or "" for r in trs)
    for r in trs[1:]:
        p.remove(r)


def _region(form: Hwpx, prof, H):
    """(section, top paragraphs, start, stop, heading keys) of the part of the form to rebuild."""
    fsec = form.xml(form.section_names()[0])
    ftop = fsec.findall(HP + "p")

    def first_index(pred, default=None):
        return next((i for i, p in enumerate(ftop) if pred(p)), default)

    start_txt, stop_txt = norm(prof["region"]["start"]), norm(prof["region"]["stop"])
    if start_txt:
        start = first_index(lambda p: norm(ptext(p)).startswith(start_txt))
    else:
        start = first_index(lambda p: (H.key(p, None) or (None, 1))[1] == 0)
    if start is None:
        raise HwpxError("form: no start heading found (check profile [region].start / [headings])")
    stop = len(ftop)
    if stop_txt:
        stop = first_index(lambda p: norm(ptext(p)).startswith(stop_txt), None)
        if stop is None:
            raise HwpxError(f"form: stop text {prof['region']['stop']!r} not found")
    fkeys, main = set(), None
    for p in ftop[start:stop]:
        k = H.key(p, main)
        if k:
            if k[1] == 0 and not isinstance(k[0], str):
                main = k[0]
            fkeys.add(k)
    return fsec, ftop, start, stop, fkeys


def matched_headings(form: Hwpx, conv: Hwpx, profile=None) -> set:
    """Converted paragraphs that are headings the form has (they are replaced by the form's
    own headings, so formatting must not change their text before fill())."""
    prof = merged_profile(profile)
    H = Headings(prof)
    *_, fkeys = _region(form, prof, H)
    out, main = set(), None
    for p in conv.xml("Contents/section0.xml").findall(HP + "p"):
        k = H.key(p, main, allowed=fkeys)
        if k:
            if k[1] == 0 and not isinstance(k[0], str):
                main = k[0]
            out.add(p)
    return out


def fill(form: Hwpx, conv: Hwpx, profile=None, preset=None, styler=None, only=None, verbose=True) -> Hwpx:
    """Rebuild form's region with conv's content. conv must be a conversion made with
    form as its reference document (same header ids). Returns conv, now holding the result."""
    from .docxfmt import style_heading

    prof = merged_profile(profile)
    preset = preset or {}
    H = Headings(prof)
    if len(form.section_names()) != 1:
        print(f"  [warn] form has {len(form.section_names())} sections; only the first is filled")
    csec = conv.xml("Contents/section0.xml")
    ctop = csec.findall(HP + "p")
    fsec, ftop, start, stop, fkeys = _region(form, prof, H)

    # ---- group converted paragraphs under their headings
    groups, corder, cur, main, pre = {}, [], None, None, []
    for p in ctop:
        k = H.key(p, main, allowed=fkeys)
        if k:
            if k[1] == 0 and not isinstance(k[0], str):
                main = k[0]
            cur = k
            groups[cur] = []
            corder.append(cur)
        elif cur is not None:
            groups[cur].append(p)
        elif norm(ptext(p)) or p.find(f".//{HP}tbl") is not None or p.find(f".//{HP}pic") is not None:
            pre.append(p)
    if pre and verbose:
        print(f"  {len(pre)} DOCX paragraphs before the first heading are not placed "
              f"(e.g. {norm(ptext(pre[0]))[:30]!r})")

    blank = next((p for p in ftop[start:stop] if not norm(ptext(p)) and p.find(f".//{HP}tbl") is None
                  and p.find(f".//{HP}ctrl") is None), None)
    blank = copy.deepcopy(blank) if blank is not None else None
    if blank is not None:
        drop_linesegs(blank)

    def selected(k):
        return only is None or k[0] in only or str(k[0]) in only

    boxes = [norm(b) for b in prof["remove"]["boxes"]]
    gap_preset = "chapter_gap" in preset.get("heading", {})
    new_mid, used, main = [], set(), None
    section_key, prev_selected = None, False
    for p in ftop[start:stop]:
        k = H.key(p, main)
        if k and k[1] == 0:
            prev_selected = section_key is not None and selected(section_key)
            section_key = k
        if section_key is not None and not selected(section_key):
            if k and k[1] == 0 and prev_selected and blank is not None:
                new_mid.append(copy.deepcopy(blank))
            if k and k[1] == 0 and not isinstance(k[0], str):
                main = k[0]
            new_mid.append(p)
            continue
        txt = norm(ptext(p))
        if k:
            if k[1] == 0 and not isinstance(k[0], str):
                main = k[0]
            if k[1] == 0 and new_mid and not gap_preset and blank is not None:
                new_mid.append(copy.deepcopy(blank))
            new_mid.append(p)
            content = groups.get(k, [])
            used.add(k)
            new_mid.extend(content)
            if not content and k[1] == 0 and not any(c[0] == k[0] and c[1] > 0 for c in corder) \
                    and blank is not None:
                new_mid.append(copy.deepcopy(blank))     # empty chapter left for the author
            if verbose:
                kept = [norm(ptext(c))[:20] for c in content if H.key(c, None) is None and
                        len(norm(ptext(c))) <= H.max_len and any(rx.search(ptext(c).strip()) for rx in H.levels[1:])]
                print(f"  heading {k}: {txt[:24]} <- {len(content)} paragraphs"
                      + (f" (DOCX subheadings the form lacks, kept as content: {kept})" if kept else ""))
        elif any(b in txt for b in boxes):
            hide = p.find(f".//{HP}pageHiding")
            if hide is not None:              # keep page-number hiding: move it into the heading
                head = next((x for x in reversed(new_mid) if H.key(x, main) or H.key(x, None)), None)
                if head is not None and head.find(HP + "run") is not None:
                    head.find(HP + "run").append(hide.getparent())
            if verbose:
                print(f"  removed guide box: {txt[:30]}")
        elif not txt and prof["remove"]["blank_lines"] and p.find(f".//{HP}tbl") is None \
                and p.find(f".//{HP}pic") is None:
            if p.find(f".//{HP}pageHiding") is not None or p.find(f".//{HP}ctrl") is not None:
                new_mid.append(p)             # keep controls, drop plain blank lines
        else:
            new_mid.append(p)
    missing = [k for k in corder if k not in used and selected(k)]
    if missing:
        raise HwpxError(f"DOCX headings with no matching form heading: {missing} "
                        "(adjust the DOCX numbering or the profile [headings])")

    # ---- restyle form headings with the preset
    if styler is not None:
        hmain, first_chapter = None, True
        for p in new_mid:
            k = H.key(p, hmain)
            if not k or not selected(k) or p not in ftop:
                continue
            if k[1] == 0:
                if not isinstance(k[0], str):
                    hmain = k[0]
                spec = preset.get("heading")
                if spec:
                    _merge_text_runs(p)
                    style_heading(p, spec, styler)
                    if "chapter_gap" in spec and not first_chapter and "para" in spec:
                        para = list(spec["para"]); para[3] = spec["chapter_gap"]
                        p.set("paraPrIDRef", styler.para(para))
                first_chapter = False
            else:
                spec = preset.get("subhead")
                if spec:
                    _merge_text_runs(p)
                    style_heading(p, spec, styler)

    # ---- copy cells (e.g. project title on the cover)
    for cc in prof.get("copy_cells", []):
        key = norm(cc["table"])
        ftbl = next((t for t in fsec.iter(HP + "tbl") if key in norm(ptext(t))), None)
        ctbl = next((t for t in csec.iter(HP + "tbl") if key in norm(ptext(t))), None)
        if ftbl is None or ctbl is None:
            print(f"  [warn] copy_cells: table with {cc['table']!r} not found in "
                  f"{'form' if ftbl is None else 'DOCX'}")
            continue
        for col, row in cc["cells"]:
            _copy_cell_text(_cell(ctbl, col, row), _cell(ftbl, col, row))
            if verbose:
                print(f"  copied cell {cc['table']} ({col},{row}): {norm(ptext(_cell(ftbl, col, row)))[:30]}")

    # ---- rebuild the section and move it into the converted package
    for p in ftop[start:stop]:
        if p.getparent() is fsec:
            fsec.remove(p)
    anchor = ftop[start - 1] if start > 0 else None
    for p in new_mid:
        if p.getparent() is not None and p.getparent() is not fsec:
            p.getparent().remove(p)
        if anchor is None:
            fsec.insert(0, p)
        else:
            anchor.addnext(p)
        anchor = p
    conv.set_xml("Contents/section0.xml", fsec)
    _carry_form_images(form, conv, fsec)
    return conv


def _cell(tbl, col, row):
    for tc in tbl.iter(HP + "tc"):
        a = tc.find(HP + "cellAddr")
        if a is not None and a.get("colAddr") == str(col) and a.get("rowAddr") == str(row):
            return tc
    raise HwpxError(f"no cell ({col}, {row})")


def _copy_cell_text(src_tc, dst_tc):
    src_p = src_tc.find(f"{HP}subList/{HP}p")
    dst_p = dst_tc.find(f"{HP}subList/{HP}p")
    run = dst_p.find(HP + "run")
    for c in list(run):
        run.remove(c)
    t = etree.SubElement(run, HP + "t")
    t.text, tail = "", None
    for r in src_p.findall(HP + "run"):
        for st in r.findall(HP + "t"):
            if tail is None:
                t.text += st.text or ""
            else:
                tail.tail = (tail.tail or "") + (st.text or "")
            for c in st:
                if c.tag == HP + "lineBreak":
                    tail = etree.SubElement(t, HP + "lineBreak")
                    tail.tail = c.tail or ""
    drop_linesegs(dst_p)


def _carry_form_images(form: Hwpx, conv: Hwpx, sec):
    """Images the form itself uses (logos, stamps) must exist in the output package."""
    refs = {e.get("binaryItemIDRef") for e in sec.iter() if e.get("binaryItemIDRef")}
    chpf = conv.get_bytes("Contents/content.hpf").decode("utf-8")
    fhpf = form.get_bytes("Contents/content.hpf").decode("utf-8")
    have = set(re.findall(r'<opf:item id="([^"]+)"', chpf))
    added = 0
    for m in re.finditer(r'<opf:item id="([^"]+)" href="(BinData/[^"]+)"[^>]*/>', fhpf):
        if m.group(1) in refs and m.group(1) not in have:
            chpf = chpf.replace("</opf:manifest>", m.group(0) + "</opf:manifest>")
            conv.set_bytes(m.group(2), form.parts[m.group(2)])
            added += 1
    if added:
        conv.set_bytes("Contents/content.hpf", chpf.encode("utf-8"))
