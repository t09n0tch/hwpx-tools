"""Make an HWPX open cleanly in Hangul (Mac Hangul force-quits on some of these).

fix(doc) applies, to every section:
  - empty table cells (hp:subList with no paragraph) get one empty paragraph
  - every hp:p gets an id (the first "0", the rest "2147483648", as Hangul writes)
  - table-cell subList ids reset to ""
  - hyperlink fields get unique, paired ids; whitespace inside hp:ctrl removed
and moves the caret (settings.xml) to the start of the document.
prune(doc) drops images that nothing references any more.
Saving with Hwpx.save() also writes the zip in Hangul's order (mimetype stored first).
"""
from __future__ import annotations

import re

from .core import Hwpx, HwpxError


def _fix_section(sec: str, used_ids: set, counter: list) -> tuple[str, int]:
    # whitespace between tags inside hp:ctrl (pretty-printed hyperlink fields)
    sec = re.sub(r"<hp:ctrl>.*?</hp:ctrl>", lambda m: re.sub(r">\s+<", "><", m.group(0)), sec, flags=re.S)

    def new_id():
        while str(counter[0]) in used_ids:
            counter[0] += 1
        v = str(counter[0])
        used_ids.add(v)
        counter[0] += 1
        return v

    open_field = [None]

    def field_repl(m):
        if m.group(0).startswith("<hp:fieldBegin"):
            if open_field[0] is not None:
                raise HwpxError("nested hp:fieldBegin")
            open_field[0] = new_id()
            return f'<hp:fieldBegin id="{open_field[0]}"{m.group(1)}fieldid="{open_field[0]}"'
        if open_field[0] is None:
            raise HwpxError("hp:fieldEnd without hp:fieldBegin")
        v, open_field[0] = open_field[0], None
        return f'<hp:fieldEnd beginIDRef="{v}" fieldid="{v}"'

    sec = re.sub(r'<hp:fieldBegin id="\d+"([^>]*?)fieldid="\d+"|<hp:fieldEnd beginIDRef="\d+" fieldid="\d+"',
                 field_repl, sec)
    if open_field[0] is not None:
        raise HwpxError("unpaired hp:fieldBegin")

    empty_p = ('<hp:p paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
               '<hp:run charPrIDRef="0"/></hp:p>')
    sec, n1 = re.subn(r"(<hp:subList [^>]*[^/]>)\s*(</hp:subList>)", r"\1" + empty_p + r"\2", sec)
    sec, n2 = re.subn(r"<hp:subList ([^>]*?)\s*/>", r"<hp:subList \1>" + empty_p + "</hp:subList>", sec)
    n_empty = n1 + n2
    sec = re.sub(r'(<hp:subList )id="[^"]*"', r'\1id=""', sec)

    first = [True]

    def p_repl(m):
        attrs = re.sub(r'\s*\bid="[^"]*"', "", m.group(1))
        pid = "0" if first[0] else "2147483648"
        first[0] = False
        return f'<hp:p id="{pid}"{attrs}>'

    sec = re.sub(r"<hp:p\b([^>]*)>", p_repl, sec)
    return sec, n_empty


def fix(doc: Hwpx, verbose: bool = True) -> Hwpx:
    texts = {n: doc.get_bytes(n).decode("utf-8") for n in doc.section_names()}
    used = set()
    for s in texts.values():
        used |= set(re.findall(r'\bid="(\d+)"', s))
    counter = [1_000_000]
    total = 0
    for n, s in texts.items():
        s, k = _fix_section(s, used, counter)
        total += k
        doc.set_bytes(n, s.encode("utf-8"))
    if "settings.xml" in doc.parts:
        st = doc.get_bytes("settings.xml").decode("utf-8")
        st = re.sub(r"<ha:CaretPosition [^>]*/>",
                    '<ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/>', st)
        doc.set_bytes("settings.xml", st.encode("utf-8"))
    if verbose:
        print(f"fix: filled {total} empty table cells, paragraph and field ids normalised")
    return doc


def prune(doc: Hwpx, verbose: bool = True) -> Hwpx:
    used = set()
    for n in doc.section_names() + ["Contents/header.xml"]:
        if n in doc.parts:
            used |= set(re.findall(rb'binaryItemIDRef="([^"]+)"', doc.get_bytes(n)))
    used = {u.decode() for u in used}
    hpf = doc.get_bytes("Contents/content.hpf").decode("utf-8")
    item = re.compile(r'<opf:item id="([^"]+)" href="(BinData/[^"]+)"[^>]*/>\s*')
    drop = [m.group(2) for m in item.finditer(hpf) if m.group(1) not in used]
    hpf = item.sub(lambda m: m.group(0) if m.group(1) in used else "", hpf)
    doc.set_bytes("Contents/content.hpf", hpf.encode("utf-8"))
    for name in drop:
        if name in doc.parts:
            doc.remove(name)
    if verbose:
        print(f"prune: kept {len(used)} images, dropped {len(drop)}")
    return doc
