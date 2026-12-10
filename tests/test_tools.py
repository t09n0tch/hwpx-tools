"""End-to-end tests on the example documents (needs pandoc on PATH)."""
import shutil
import subprocess
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from hwpxtools.cli import main
from hwpxtools.core import HP, NS, Hwpx, HwpxError, ptext
from hwpxtools.info import check, text

EX = Path(__file__).parent.parent / "examples"
pytestmark = pytest.mark.skipif(shutil.which("pandoc") is None, reason="pandoc not installed")


@pytest.fixture(scope="module")
def work(tmp_path_factory):
    d = tmp_path_factory.mktemp("ex")
    for f in ("content.md", "form.md", "form-profile.toml", "fixes.tsv"):
        shutil.copy(EX / f, d / f)
    from PIL import Image
    Image.new("RGB", (1600, 700), "#E9EEF6").save(d / "figure.png")
    subprocess.run(["pandoc", "content.md", "-o", "content.docx", "--resource-path=."], cwd=d, check=True)
    subprocess.run(["pandoc", "form.md", "-o", "form.docx"], cwd=d, check=True)
    assert main(["convert", str(d / "form.docx"), str(d / "form.hwpx")]) == 0
    return d


def paras(path):
    doc = Hwpx(path)
    return [ptext(p) for p in doc.sections()[0].findall(HP + "p")]


def test_convert_restores_docx(work):
    out = work / "plain.hwpx"
    assert main(["convert", str(work / "content.docx"), str(out)]) == 0
    assert check(out) == []
    t = "\n".join(text(out))
    assert "들여쓴 문단(인용)" in t                       # BlockQuote no longer dropped
    sec = zipfile.ZipFile(out).read("Contents/section0.xml").decode()
    assert "a=1&amp;b=2" in sec                           # link '&' escaped
    with zipfile.ZipFile(out) as z:
        assert z.namelist()[0] == "mimetype"
        assert z.infolist()[0].compress_type == zipfile.ZIP_STORED


def test_convert_preset_styles_headings(work):
    out = work / "styled.hwpx"
    assert main(["convert", str(work / "content.docx"), str(out), "--preset", "barun-gothic"]) == 0
    doc = Hwpx(out)
    hdr, sec = doc.header, doc.sections()[0]
    head = next(p for p in sec.findall(HP + "p") if ptext(p).strip().startswith("1."))
    runs = [r for r in head.findall(HP + "run") if r.find(HP + "t") is not None]
    num = hdr.find(f".//hh:charPr[@id='{runs[0].get('charPrIDRef')}']", NS)
    assert num.get("height") == "1800" and num.get("textColor") == "#C8025A"


def test_fill_form(work):
    out = work / "filled.hwpx"
    assert main(["fill-form", str(work / "content.docx"), str(work / "form.hwpx"), str(out),
                 "--preset", "hamchorom", "--profile", str(work / "form-profile.toml")]) == 0
    assert check(out) == []
    ps = [p.strip() for p in paras(out)]
    joined = "\n".join(ps)
    assert "작성 요령" not in joined                       # guide boxes removed
    assert "이 문단은 그대로 남아야 합니다." in ps           # after the region: untouched
    assert ps.index("1) 세부 목표") < ps.index("2) 추진 방법")
    i = next(i for i, p in enumerate(ps) if p.startswith("방법 설명"))
    assert ps[i - 1] == "2) 추진 방법"                    # content under the matching heading
    assert "예시 연구과제" in joined                        # cover cell copied
    assert sum(p.startswith("1) 세부") for p in ps) == 1  # DOCX heading not duplicated


def test_edits(work):
    src = work / "filled.hwpx"
    if not src.exists():
        test_fill_form(work)
    a, b, c = work / "e1.hwpx", work / "e2.hwpx", work / "e3.hwpx"
    assert main(["replace", str(src), str(a), str(work / "fixes.tsv")]) == 0
    assert any("(수정됨)" in p for p in paras(a))
    assert main(["picture", str(a), str(b), "--caption", "<그림 1>", "--width", "100"]) == 0
    pic = Hwpx(b).sections()[0].find(f".//{HP}pic")
    assert abs(int(pic.find(HP + "curSz").get("width")) - 100 * 283.465) < 2
    assert main(["margin", str(b), str(c), "--bottom", "1.5"]) == 0
    om = Hwpx(c).sections()[0].find(f".//{HP}pic/{HP}outMargin")
    assert om.get("bottom") == str(round(1.5 * 283.465))
    assert check(c) == []


def test_replace_must_be_unique(work, tmp_path):
    fx = tmp_path / "bad.tsv"
    fx.write_text("문단\t단락\n", encoding="utf-8")
    assert main(["replace", str(work / "filled.hwpx"), str(tmp_path / "x.hwpx"), str(fx)]) == 2


def test_hwp5_disguised_as_hwpx(tmp_path):
    f = tmp_path / "old.hwpx"
    f.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600)
    with pytest.raises(HwpxError, match="HWP 5.0"):
        Hwpx(f)


def test_fix_fills_empty_cells(work, tmp_path):
    doc = Hwpx(work / "form.hwpx")
    name = doc.section_names()[0]
    s = doc.get_bytes(name).decode()
    s = s.replace("<hp:t>국문</hp:t>", "", 1)
    sec = etree.fromstring(s.encode())
    for sl in sec.iter(HP + "subList"):
        for p in list(sl):
            sl.remove(p)
        break
    doc.set_xml(name, sec)
    broken = tmp_path / "broken.hwpx"
    doc.save(broken)
    assert any("without a paragraph" in p for p in check(broken))
    assert main(["fix", str(broken), str(tmp_path / "fixed.hwpx")]) == 0
    assert check(tmp_path / "fixed.hwpx") == []


def test_fill_form_flags_override_profile(work):
    out = work / "flags.hwpx"
    assert main(["fill-form", str(work / "content.docx"), str(work / "form.hwpx"), str(out),
                 "--profile", "generic", "--stop", "※부록", "--box", "작성요령(제출시삭제할것)"]) == 0
    ps = [p.strip() for p in paras(out)]
    assert "이 문단은 그대로 남아야 합니다." in ps
    assert not any("작성 요령" in p for p in ps)
