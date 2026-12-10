"""DOCX -> HWPX.

convert()    plain conversion: DOCX formatting restored (mode "docx") or styled by a preset
fill_form()  DOCX content put into an HWPX form under the form's own headings

Both run pandoc + pypandoc-hwpx first, working around pypandoc-hwpx bugs:
  - BlockQuote blocks are dropped (indented paragraphs vanish) -> unwrapped first
  - link URLs are not XML-escaped ('&' breaks the file)        -> escaped first
  - empty table cells / duplicate field ids crash Mac Hangul   -> fix()
  - pictures capped at 15 cm, sizes/colours/alignment lost    -> restored from the DOCX
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from .core import Hwpx, HwpxError
from .docxfmt import DocxInfo, format_section
from .fix import fix, prune
from .form import fill, load_config, matched_headings
from .styles import Styler


def blank_template() -> str:
    try:
        import pypandoc_hwpx
    except ImportError as e:
        raise HwpxError("pypandoc-hwpx is not installed (pip install hwpx-tools installs it)") from e
    return str(Path(pypandoc_hwpx.__file__).parent / "blank.hwpx")


def pandoc_to_hwpx(docx, out, reference=None) -> None:
    """Raw pypandoc-hwpx conversion (with the BlockQuote / link workarounds)."""
    if shutil.which("pandoc") is None:
        raise HwpxError("pandoc not found. Install it: macOS 'brew install pandoc', "
                        "Windows 'winget install pandoc', or https://pandoc.org/installing.html")
    src, out = os.path.abspath(docx), os.path.abspath(out)
    reference = os.path.abspath(reference or blank_template())
    work = tempfile.mkdtemp(prefix="hwpxtools_")
    try:
        with zipfile.ZipFile(src) as z:
            for n in z.namelist():
                if n.startswith("word/media/"):
                    os.makedirs(os.path.join(work, "media"), exist_ok=True)
                    with open(os.path.join(work, "media", os.path.basename(n)), "wb") as f:
                        f.write(z.read(n))
        raw = subprocess.run(["pandoc", src, "-t", "json"], check=True, capture_output=True).stdout
        doc = json.loads(raw)

        def unwrap(blocks):
            res = []
            for b in blocks:
                res.extend(unwrap(b["c"]) if b["t"] == "BlockQuote" else [b])
            return res

        def fix_links(x):
            if isinstance(x, dict):
                if x.get("t") == "Link":
                    x["c"][2][0] = escape(x["c"][2][0])
                for v in x.values():
                    fix_links(v)
            elif isinstance(x, list):
                for v in x:
                    fix_links(v)

        doc["blocks"] = unwrap(doc["blocks"])
        fix_links(doc["blocks"])
        with open(os.path.join(work, "doc.json"), "w", encoding="utf-8") as f:
            json.dump(doc, f, ensure_ascii=False)
        r = subprocess.run([sys.executable, "-m", "pypandoc_hwpx.cli", "doc.json",
                            f"--reference-doc={reference}", "-o", out], cwd=work, capture_output=True, text=True)
        if r.returncode != 0 or not os.path.exists(out):
            raise HwpxError(f"pypandoc-hwpx failed:\n{r.stderr[-2000:]}")
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _finish(doc: Hwpx, styler: Styler, out, verbose=True):
    styler.finish()
    fix(doc, verbose)
    prune(doc, verbose)
    doc.save(out)
    if verbose:
        print(f"written {out}")


def convert(docx, out, template=None, preset=None, mode=None, font=None, verbose=True) -> None:
    """mode: "docx" (restore DOCX formatting) or "preset" (role styles); default: preset if given."""
    preset = load_config(preset) if isinstance(preset, (str, Path)) else (preset or {})
    mode = mode or ("preset" if preset else "docx")
    tmp = tempfile.mktemp(suffix=".hwpx")
    try:
        pandoc_to_hwpx(docx, tmp, template)
        doc = Hwpx(tmp)
        info = DocxInfo(docx)
        st = format_section(doc.xml("Contents/section0.xml"), doc.header, info, mode, preset,
                            default_face=font)
        _finish(doc, st, out, verbose)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def fill_form(docx, form, out, preset=None, profile=None, only=None, font=None, verbose=True) -> None:
    preset = load_config(preset) if isinstance(preset, (str, Path)) else (preset or {})
    profile = load_config(profile) if isinstance(profile, (str, Path)) else (profile or {})
    tmp = tempfile.mktemp(suffix=".hwpx")
    try:
        pandoc_to_hwpx(docx, tmp, form)
        conv, fdoc = Hwpx(tmp), Hwpx(form)
        info = DocxInfo(docx)
        keep = matched_headings(fdoc, conv, profile)     # replaced by the form's headings later
        st = format_section(conv.xml("Contents/section0.xml"), conv.header, info,
                            "preset" if preset else "docx", preset, default_face=font, protect=keep)
        fill(fdoc, conv, profile, preset, st if preset else None, only, verbose)
        _finish(conv, st, out, verbose)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
