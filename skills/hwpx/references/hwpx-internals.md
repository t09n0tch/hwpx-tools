# HWPX internals (for edits the CLI does not cover)

Read this only when you need to change the XML yourself. Prefer adding a function to
hwpx-tools over a one-off script, so the next document benefits.

## Package

A zip. Hangul expects `mimetype` first and stored (uncompressed), then `version.xml`.
- `Contents/header.xml` — fonts (`hh:fontface` per language), character styles `hh:charPr`,
  paragraph styles `hh:paraPr`, borders/fills `hh:borderFill`, named styles `hh:style`.
- `Contents/section0.xml` (… `sectionN.xml`) — the body: `hp:p` paragraphs → `hp:run`
  (`charPrIDRef`) → `hp:t` text; objects (`hp:tbl`, `hp:pic`) sit inside runs.
- `Contents/content.hpf` — manifest; every image in `BinData/` needs an `opf:item` here.
- `settings.xml` — caret position.

In Python: `from hwpxtools.core import Hwpx` → `doc.sections()`, `doc.header`, `doc.save(path)`
(writes the right zip order). `hwpxtools.styles.Styler(doc.header)` creates or reuses
charPr / paraPr / borderFill and returns the id to reference. Call `styler.finish()` and
`hwpxtools.fix.fix(doc)` before saving.

## What Hangul rejects or crashes on

- A table cell whose `hp:subList` has no `hp:p` (Mac Hangul force-quits). `fix` adds one.
- Paragraphs without `id` (Hangul writes "0" for the first, "2147483648" for the rest).
- Duplicate or unpaired hyperlink field ids (`hp:fieldBegin` / `hp:fieldEnd`).
- An image referenced in a section but missing from `content.hpf` or `BinData/`.
- `mimetype` not first / compressed.

`hwpx check` looks for all of these.

## Editing rules of thumb

- After changing text or sizes in a paragraph, delete its `hp:linesegarray` (cached layout) so
  Hangul re-flows it (`hwpxtools.core.drop_linesegs`).
- Units: `height` of charPr = pt×100; paraPr margins (`hc:left`, `hc:intent`, `hc:prev`,
  `hc:next`) = 1/100 pt; `hh:lineSpacing value` = percent when type is PERCENT; object `hp:sz`,
  `hp:outMargin`, cell sizes = HWPUNIT, 1 mm = 283.465.
- A picture's size lives in `hp:orgSz`, `hp:curSz`, `hp:sz` and `hp:imgRect` points; change all
  (`hwpxtools.docxfmt.set_picture_size`).
- Table rows are never shorter than the text in their cells, including an empty paragraph's
  line. For thin rows, give the empty paragraph a 1 pt character style.
- `treatAsChar="1"` on `hp:pos` makes a table behave like a character in its paragraph (useful
  for heading bars); otherwise it floats relative to the paragraph.
- Text inside a run may be split across several `hp:t` and runs; match on the paragraph's
  joined text, then edit the run that holds the phrase.
- Copying a table from another file: its `charPrIDRef` / `paraPrIDRef` / `borderFillIDRef`
  point into that file's header; import them (`hwpxtools.edit.StyleImporter`).

## HWP 5.0 (binary) files

OLE compound file, `BodyText/SectionN` streams (raw deflate), records with tag 67 = paragraph
text. `hwpxtools.hwp5.paragraphs(path)` and `.images(path)` read them; writing is not supported.
