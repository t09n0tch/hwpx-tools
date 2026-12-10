---
name: hwpx
description: Convert Word (DOCX) documents into Hangul/한글 HWPX files, fill official HWPX forms (government or institution templates such as research proposals, 연구계획서, 보고서 양식) with DOCX content, and edit or repair existing HWPX files with the `hwpx` command line tool (hwpx-tools). Use this skill whenever the user mentions 한글, 한컴, HWP, HWPX, .hwpx files, 한글 양식, 양식에 넣기/채우기, 작성 요령 상자, moving a Word/DOCX/markdown document into a Korean form, fixing fonts, spacing, figure sizes or margins in an HWPX, replacing text in an HWPX, or a .hwpx that Hangul (especially Mac Hangul) refuses to open or crashes on — even if they never say "hwpx-tools".
---

# hwpx: DOCX → 한글(HWPX), form filling, HWPX editing

The `hwpx` CLI does the file work; this skill is the way to use it well. Hangul cannot be driven
from here and LibreOffice cannot open HWPX, so you can check structure and text but not the
rendered page. Plan around that: make every result reproducible, check what you can, and ask
the user to look at the file in Hangul (or export a PDF) for anything visual.

## 0. Setup check

```bash
hwpx --version            # hwpx-tools
pandoc --version | head -1
```

If `hwpx` is missing: `pip install git+https://github.com/t09n0tch/hwpx-tools` (or
`uv tool install git+https://github.com/t09n0tch/hwpx-tools`). pandoc: `brew install pandoc`
(macOS) / `winget install pandoc` (Windows). Python 3.11+.

## 1. Look at the inputs first

- **Is the "HWPX" really HWPX?** Institutions often hand out HWP 5.0 binaries renamed to
  `.hwpx`. `hwpx outline FILE` fails with "HWP 5.0 binary" for these. Text can still be read
  (`hwpx text FILE`), but to use it as a form the user must open it in Hangul and save as HWPX
  (파일 > 다른 이름으로 저장 > HWPX). Ask for that rather than working around it, and check that
  the re-saved file has the same content (`hwpx text` both and compare).
- **Form structure**: `hwpx outline form.hwpx` lists top-level paragraphs with tables and
  pictures. Note the heading numbering (`1.`, `1)`, `가.`), the guide boxes to delete (usually a
  1-cell table starting "작성 요령 (제출 시 삭제할 것)"), and where the part to rebuild ends
  (e.g. "※ 대표적 연구실적" pages that must stay as the form has them).
- **DOCX structure**: `pandoc in.docx -t plain | head -80` shows its headings. The DOCX headings
  must use the form's numbers ("2. …" under form "2. …", "1) …" under the form's "1) …").

## 2. Choose the path

| Goal | Command |
|---|---|
| Just turn a DOCX into HWPX, keeping its look | `hwpx convert in.docx out.hwpx` |
| Same, with a consistent house style | `hwpx convert in.docx out.hwpx --preset hamchorom` |
| Put DOCX content into an institution's form | `hwpx fill-form in.docx form.hwpx out.hwpx --profile P --preset S` |
| Change an existing HWPX | `replace`, `picture`, `margin`, `insert-table`, `fix` (section 4) |
| Read / diagnose | `text`, `outline`, `check`, `pdf-styles` |

Built-in presets and profiles: `hwpx list`. Presets: `hamchorom` (fonts bundled with Hangul,
safest), `barun-gothic` (나눔바른고딕; needs the TTF version installed). Profiles: `generic`,
`nrf-proposal` (한국연구재단 연구계획서). Schemas are in `references/config.md`; read it before
writing a new profile or preset.

When the user names no style: for a plain conversion keep the DOCX look (no `--preset`); for a
form use `--preset hamchorom`, because forms are set in Hangul's own fonts and DOCX fonts
(Calibri, 맑은 고딕, Noto) look out of place there. Say which you chose so they can ask for
another.

## 3. Filling a form

1. Pick a profile and adjust it to this form. Every form differs in where the untouched tail
   starts and how its guide boxes read, so check both against `hwpx outline`:
   - small differences: flags on the command, e.g. `--profile generic --stop "※부록"
     --box "작성요령(제출시삭제할것)"` (text matched with spaces removed);
   - cover-page cells to fill (project title etc.) or other heading patterns: copy a built-in
     profile to a TOML file next to the inputs and edit it (`[[copy_cells]]` takes
     `[column, row]`, 0-based; `outline` prints tables as `Nrows x Mcols`).
2. Run `fill-form`. Read its report line by line — it is the main check you have:
   - `heading (2, 1): … <- 3 paragraphs` for every form heading. A 0 is normal for a chapter
     heading whose text all sits under its `1)`/`2)` subheadings; a 0 where the DOCX has text
     for that heading means the numbers do not match.
   - "DOCX subheadings the form lacks, kept as content" lists DOCX `n)` headings that stayed
     as ordinary subheadings; fine if intended, otherwise renumber the DOCX.
   - `removed guide box: …` once per box.
   - `N DOCX paragraphs before the first heading are not placed` — usually the DOCX's own title
     block; confirm nothing real is lost.
   - An error "DOCX headings with no matching form heading" means the DOCX has a chapter the
     form lacks: fix the DOCX numbering or the profile, don't force it.
3. `hwpx check out.hwpx` must print OK.
4. Compare text: `hwpx text out.hwpx` against the DOCX text for the rebuilt chapters, so that
   nothing was dropped or duplicated.

Keep the user's wording. These are usually documents they will submit; change text only where
they asked, and through a fixes file (below) so the change is visible and repeatable.

## 4. Editing an HWPX

- **Text**: `hwpx replace in.hwpx out.hwpx fixes.tsv`, one `old<TAB>new` per line. A phrase must
  occur exactly once and inside one run, otherwise it stops with an error — that is deliberate,
  so a fix never lands in the wrong place. Use a longer phrase, `*phrase` for every occurrence,
  or `=phrase` for a run (table cell) whose whole text is the phrase.
- **Pictures**: `hwpx picture in out --caption "<그림 3>" --scale 0.85` (or `--width 150` mm;
  `--all-before` when a figure has several picture paragraphs above one caption). Without
  `--caption` every picture changes.
- **Margins around figures** (개체 속성 > 여백 > 바깥 여백): `hwpx margin in out --bottom 1.5
  --figure-tables --until 참고문헌` (mm; `--figure-tables` also covers tables used as figures,
  `--until` stops before a section such as an appendix).
- **Swap a figure for a native Hangul table** built in another HWPX:
  `hwpx insert-table in table.hwpx out --caption "<그림 8>"`.
- **Before conversion** (so rebuilds stay reproducible): `hwpx docx in.docx out.docx --fixes
  docx_fixes.tsv --split-captions --swap "<그림 2>" new.png 170`.
- **Repair** a file Hangul will not open or Mac Hangul crashes on: `hwpx check`, then
  `hwpx fix in out`. Every other command already runs `fix` before saving.

## 5. Make it a build, not a one-off

Documents like these go through many rounds (new DOCX from the user, a figure swapped, spacing
tweaked). Write the steps into a `build.sh` next to the inputs the first time, e.g.

```bash
set -e
hwpx docx inputs/본문.docx build/src.docx --fixes inputs/docx_fixes.tsv --split-captions
hwpx fill-form build/src.docx inputs/양식.hwpx build/a.hwpx --profile inputs/form.toml --preset barun-gothic
hwpx picture build/a.hwpx build/b.hwpx --caption "<그림 1>" --scale 0.9
hwpx margin build/b.hwpx build/c.hwpx --bottom 1.5 --figure-tables --until 참고문헌
hwpx replace build/c.hwpx outputs/결과_v03.hwpx inputs/text_fixes.tsv
hwpx check outputs/결과_v03.hwpx
```

and rerun it for every change. Give each delivered file a new version number (`_v03`, `_v04`)
instead of overwriting: the user may have opened or edited the previous one in Hangul. If the
user sends back a file they edited in Hangul, diff its text (`hwpx text`) against your last
output before building on it, and carry their edits into the inputs/fixes so the next build
keeps them.

## 6. What you cannot see, and how to get it

- Page count, line breaks, and how spacing looks need Hangul. Ask the user to open the file,
  or to save a PDF from Hangul; then you can measure it: page count and text positions with
  PyMuPDF, and font size / 장평 / 자간 with `hwpx pdf-styles doc.pdf styles.json`. This is also
  how to copy the look of a document the user likes: measure their PDF, then set the preset.
- Report plainly which parts are checked (structure, text, sizes in the XML) and which still
  need a look in Hangul.

## Pitfalls worth knowing

- **Units**: character size = pt×100; paragraph margins/spacing (`para` in presets) = 1/100 pt
  (10 pt = 1000; first-line indent of one 10 pt character ≈ 1000); object sizes and margins:
  1 mm = 283.465. The CLI takes mm for pictures and margins.
- **Fonts**: the document stores the font *name*. 나눔바른고딕 OTF installs as "나눔바른고딕OTF",
  which does not match "나눔바른고딕" — the user needs the TTF version. Suggest PDF export (or
  embedding fonts) for the submitted copy.
- **References with long URLs** look gappy when justified (an unbreakable URL stretches the
  line before it). The `ref` role is left-aligned for this reason; keep it that way.
- **Numbers inside images** (e.g. citation numbers drawn into a figure) do not change when
  references are renumbered. Mention it whenever reference numbering changes.
- **Page limits**: institution forms usually cap the body (e.g. 10 pages). After a big change,
  ask for a PDF and count before calling it done.

More detail: `references/config.md` (profile and preset schema, role rules),
`references/hwpx-internals.md` (file structure, what Hangul rejects, manual XML edits).
