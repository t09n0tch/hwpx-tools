"""hwpx — DOCX to HWPX conversion and HWPX editing from the command line.

Run `hwpx <command> -h` for the options of each command.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .core import Hwpx, HwpxError


def _edited(doc: Hwpx, out, verbose=True):
    from .fix import fix, prune
    fix(doc, verbose=False)
    prune(doc, verbose=False)
    doc.save(out)
    if verbose:
        print(f"written {out}")


def cmd_convert(a):
    from .convert import convert
    convert(a.docx, a.out, template=a.template, preset=a.preset, mode=a.mode, font=a.font)


def cmd_fill_form(a):
    from .convert import fill_form
    from .form import load_config
    only = set(a.only.split(",")) if a.only else None
    profile = load_config(a.profile) if a.profile else {}
    for key, val in (("start", a.start), ("stop", a.stop)):
        if val is not None:
            profile.setdefault("region", {})[key] = val
    if a.box:
        profile.setdefault("remove", {})["boxes"] = a.box
    fill_form(a.docx, a.form, a.out, preset=a.preset, profile=profile, only=only, font=a.font)


def cmd_fix(a):
    _edited(Hwpx(a.input), a.out)


def cmd_replace(a):
    from .edit import read_fixes, replace_text
    doc = Hwpx(a.input)
    replace_text(doc, read_fixes(a.fixes))
    _edited(doc, a.out)


def cmd_picture(a):
    from .edit import scale_pictures
    if (a.scale is None) == (a.width is None):
        raise HwpxError("give exactly one of --scale or --width")
    doc = Hwpx(a.input)
    n = scale_pictures(doc, factor=a.scale, width_mm=a.width, label=a.caption, all_before=a.all_before)
    print(f"{n} pictures resized")
    _edited(doc, a.out)


def cmd_margin(a):
    from .edit import all_pictures, figure_tables, set_out_margin
    doc = Hwpx(a.input)
    objs = []
    if not a.no_pictures:
        objs += all_pictures(doc, a.until)
    if a.figure_tables:
        objs += figure_tables(doc, a.caption_prefix or ("<그림", "<표"), a.until)
    n = set_out_margin(objs, a.top, a.bottom, a.left, a.right)
    print(f"outer margin set on {n} objects")
    _edited(doc, a.out)


def cmd_insert_table(a):
    from .edit import insert_table
    doc = Hwpx(a.input)
    insert_table(doc, Hwpx(a.table), a.caption, a.index)
    _edited(doc, a.out)


def cmd_docx(a):
    from . import docxprep as d
    dx = d.Docx(a.input)
    if a.fixes:
        d.apply_fixes(dx, a.fixes)
    if a.split_captions:
        print(f"split {d.split_captions(dx, a.caption_prefix or ('<그림', '<표'))} picture+caption paragraphs")
    for label, img, *w in a.swap or []:
        wd, h = d.swap_image(dx, label, img, float(w[0]) if w else None)
        print(f"  {label}: image -> {img} ({wd:.0f} x {h:.0f} mm)")
    for label, img, *w in a.table_to_image or []:
        wd, h = d.table_to_image(dx, label, img, float(w[0]) if w else 170.0)
        print(f"  {label}: picture table -> {img} ({wd:.0f} x {h:.0f} mm)")
    dx.save(a.out)
    print(f"written {a.out}")


def cmd_text(a):
    from .info import text
    lines = text(a.input)
    out = "\n".join(lines)
    if a.out:
        Path(a.out).write_text(out, encoding="utf-8")
        print(f"{len(lines)} paragraphs -> {a.out}")
    else:
        print(out)


def cmd_outline(a):
    from .info import outline
    print("\n".join(outline(Hwpx(a.input), a.width)))


def cmd_check(a):
    from .info import check
    probs = check(a.input)
    for p in probs:
        print("  -", p)
    print("OK" if not probs else f"{len(probs)} problem(s); `hwpx fix IN OUT` repairs most of them")
    return 1 if probs else 0


def cmd_pdf_styles(a):
    from .info import pdf_styles
    rows = pdf_styles(a.pdf, a.out)
    print(f"{len(rows)} text spans -> {a.out}")


def cmd_list(a):
    base = Path(__file__).parent
    for kind in ("presets", "profiles"):
        print(f"{kind}:")
        for f in sorted((base / kind).glob("*")):
            print(f"  {f.stem:<24} {f}")


def build_parser():
    ap = argparse.ArgumentParser(prog="hwpx", description="DOCX -> HWPX conversion and HWPX editing")
    ap.add_argument("--version", action="version", version=f"hwpx-tools {__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("convert", help="DOCX -> HWPX (formatting restored from the DOCX, or a preset)")
    s.add_argument("docx"); s.add_argument("out")
    s.add_argument("--template", help="reference HWPX whose styles/page setup to use (default: blank A4)")
    s.add_argument("--preset", help="role style preset (JSON file or built-in name, see `hwpx list`)")
    s.add_argument("--mode", choices=["docx", "preset"], help="default: preset if --preset, else docx")
    s.add_argument("--font", help="font face for all text (e.g. 나눔바른고딕)")
    s.set_defaults(func=cmd_convert)

    s = sub.add_parser("fill-form", help="put DOCX content into an HWPX form under its headings")
    s.add_argument("docx"); s.add_argument("form"); s.add_argument("out")
    s.add_argument("--preset", help="role style preset (JSON or built-in name)")
    s.add_argument("--profile", help="form profile: headings, region, boxes to remove (TOML/JSON or built-in name)")
    s.add_argument("--start", help="override [region].start: text the first rebuilt paragraph starts with")
    s.add_argument("--stop", help="override [region].stop: text of the first paragraph kept as the form has it")
    s.add_argument("--box", action="append", help="override [remove].boxes: text of guide boxes to delete (repeatable)")
    s.add_argument("--only", help="rebuild only these chapters, e.g. 1,2,ref")
    s.add_argument("--font", help="font face for all text")
    s.set_defaults(func=cmd_fill_form)

    s = sub.add_parser("fix", help="repair an HWPX so Hangul (incl. Mac) opens it; drop unused images")
    s.add_argument("input"); s.add_argument("out"); s.set_defaults(func=cmd_fix)

    s = sub.add_parser("replace", help="replace phrases from a TSV (old<TAB>new), keeping formatting")
    s.add_argument("input"); s.add_argument("out"); s.add_argument("fixes")
    s.set_defaults(func=cmd_replace)

    s = sub.add_parser("picture", help="resize pictures (one figure by caption, or all)")
    s.add_argument("input"); s.add_argument("out")
    s.add_argument("--scale", type=float, help="factor, e.g. 0.9")
    s.add_argument("--width", type=float, help="new width in mm")
    s.add_argument("--caption", help="caption the picture belongs to, e.g. '<그림 1>' (default: all pictures)")
    s.add_argument("--all-before", action="store_true", help="every picture paragraph right before the caption")
    s.set_defaults(func=cmd_picture)

    s = sub.add_parser("margin", help="outer margins (mm) of pictures and figure tables")
    s.add_argument("input"); s.add_argument("out")
    for side in ("top", "bottom", "left", "right"):
        s.add_argument(f"--{side}", type=float)
    s.add_argument("--no-pictures", action="store_true", help="leave pictures alone")
    s.add_argument("--figure-tables", action="store_true", help="also tables followed by a caption")
    s.add_argument("--caption-prefix", action="append", help="caption start (default '<그림', '<표')")
    s.add_argument("--until", help="stop at the paragraph starting with this text, e.g. 참고문헌")
    s.set_defaults(func=cmd_margin)

    s = sub.add_parser("insert-table", help="replace a figure's picture with a table from another HWPX")
    s.add_argument("input"); s.add_argument("table"); s.add_argument("out")
    s.add_argument("--caption", required=True, help="e.g. '<그림 8>'")
    s.add_argument("--index", type=int, default=0, help="which table of the table file (default 0)")
    s.set_defaults(func=cmd_insert_table)

    s = sub.add_parser("docx", help="edit the source DOCX before conversion")
    s.add_argument("input"); s.add_argument("out")
    s.add_argument("--fixes", help="TSV: DEL<TAB>caption | old<TAB>new | =old | *=old")
    s.add_argument("--split-captions", action="store_true", help="picture and caption into separate paragraphs")
    s.add_argument("--caption-prefix", action="append")
    s.add_argument("--swap", nargs="+", action="append", metavar=("CAPTION", "IMAGE"),
                   help="CAPTION IMAGE [WIDTH_MM]: replace a figure's image")
    s.add_argument("--table-to-image", nargs="+", action="append", metavar=("CAPTION", "IMAGE"),
                   help="CAPTION IMAGE [WIDTH_MM]: replace the picture table before CAPTION with one image")
    s.set_defaults(func=cmd_docx)

    s = sub.add_parser("text", help="paragraph text of an HWPX or HWP 5.0 file")
    s.add_argument("input"); s.add_argument("-o", "--out"); s.set_defaults(func=cmd_text)

    s = sub.add_parser("outline", help="top-level paragraphs with styles, tables and pictures")
    s.add_argument("input"); s.add_argument("--width", type=int, default=80); s.set_defaults(func=cmd_outline)

    s = sub.add_parser("check", help="look for problems that make Hangul refuse or crash")
    s.add_argument("input"); s.set_defaults(func=cmd_check)

    s = sub.add_parser("pdf-styles", help="font size / 장평 / 자간 of text in a PDF made by Hangul (Mac)")
    s.add_argument("pdf"); s.add_argument("out"); s.set_defaults(func=cmd_pdf_styles)

    s = sub.add_parser("list", help="built-in presets and form profiles")
    s.set_defaults(func=cmd_list)
    return ap


def main(argv=None):
    a = build_parser().parse_args(argv)
    try:
        return a.func(a) or 0
    except HwpxError as e:
        print(f"error: {e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
