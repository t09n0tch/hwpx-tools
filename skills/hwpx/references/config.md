# Profiles (form rules) and presets (styles)

Both are loaded by file path or by built-in name (`hwpx list`). Unknown keys are ignored, so
keys starting with `_` can hold notes.

## Form profile (TOML) — `fill-form --profile`

```toml
[headings]
outline = ['^(\d+)\.(?!\d)', '^(\d+)\)']   # level 1, level 2 regexes; group 1 = the number
named = { ref = '^-?\s*참고문헌' }           # extra level-1 headings matched by name
max_len = 40                                 # longer paragraphs (spaces removed) are never headings

[region]
start = ''        # first paragraph to rebuild starts with this text (spaces ignored); '' = first level-1 heading
stop = ''         # first paragraph NOT rebuilt; '' = end of the section

[remove]
boxes = ['작성요령']   # form paragraphs (usually 1-cell tables) containing any of these are deleted
blank_lines = true     # drop the form's empty placeholder lines inside the region

[[copy_cells]]         # repeatable
table = '과제명'       # a table containing this text, in both the DOCX and the form
cells = [[2, 0], [2, 1]]   # [column, row], 0-based, as in Hangul's cell address
```

Matching rules:
- DOCX paragraphs are grouped under the DOCX headings, then placed under the form heading with
  the same key: level 1 → `(n, 0)`, level 2 → `(chapter, n)`, named → `(name, 0)`.
- A DOCX level-2 heading the form does not have stays as content (styled as a subheading).
- A DOCX level-1 heading the form does not have is an error.
- Form headings stay (their text is the form's); DOCX headings that matched are dropped.
- `--only 1,3,ref` rebuilds only those chapters; the rest of the form is left as it is.

## Style preset (JSON) — `--preset`

```json
{
  "heading":  {"face": "함초롬돋움", "size": 15, "bold": true,
               "para": ["LEFT", 0, 0, 1200, 600, 130, true],
               "number": {"color": "#C8025A"}, "chapter_gap": 0},
  "subhead":  {"face": "함초롬돋움", "size": 12, "bold": true,
               "number": {"color": "#FFFFFF", "shade": "#C8025A", "pad": true, "paren": false}},
  "subhead2": {"size": 11, "bold": true},
  "body":     {"face": "함초롬바탕", "size": 10, "bold": null, "ratio": 96, "spacing": -5,
               "para": ["JUSTIFY", 0, 1000, 0, 0, 160, false]},
  "caption":  {"size": 9, "para": ["JUSTIFY", 0, 0, 0, 400, 160, false],
               "label": {"bold": true, "color": "#147558"}},
  "pic":      {"para": ["CENTER", 0, 0, 0, 0, 100, true]},
  "cell":     {"size": 9},
  "ref":      {"size": 9},
  "_rules":   {"caption_prefixes": ["<그림", "<표"]}
}
```

Character keys: `face`, `size` (pt), `bold` (`null` = keep the DOCX's bold), `italic`,
`underline`, `color`, `shade` (background), `ratio` (장평 %), `spacing` (자간 %).

`para` = `[align, left, first-line indent, space before, space after, line spacing %, keep with next]`
- align: `JUSTIFY` `LEFT` `RIGHT` `CENTER` `DISTRIBUTE`
- lengths in 1/100 pt (10 pt = 1000); a negative indent is a hanging indent
- without `para`, body paragraphs keep the DOCX's paragraph settings; refs get a left-aligned
  hanging indent from the DOCX; cells keep the DOCX alignment

Roles:
- `heading`, `subhead`, `subhead2`, `subhead3`: short paragraphs (≤ 40 chars) starting with an
  outline number. Depth follows the order numbering styles appear: under `1.` the first new style
  (`1)` or `가.`) is `subhead`, the next is `subhead2`. A missing role falls back to `subhead`.
- `caption`: starts with a caption prefix; `label` styles the `<그림 n>` part up to `>`.
- `ref`: starts with `[n]`. `cell`: inside a table. `pic`: a paragraph holding only a picture.
- `body`: everything else.

`number` (headings): styles the outline number as its own run. `paren: false` turns `1)` into
`1`; `pad: true` adds a space on each side (for a shaded number box). A Korean letter without
its period ("다 연구의 …") gets one.

`chapter_gap` (heading, fill-form only): space before chapters 2+ (first chapter keeps `para`).

`_rules` (optional): `heading_max_len`, `outline` (list of `[name, regex]`), `heading_extra`
(regexes for unnumbered top headings such as 참고문헌), `caption_prefixes`, `ref`.

## Tuning a preset from a PDF the user likes

`hwpx pdf-styles liked.pdf styles.json` (PDF saved by Hangul for Mac) gives each text span's
size, width % (장평 = `width_pct`) and letter spacing in pt (`tc_pt`; 자간 % ≈ tc_pt / size × 100).
Vertical gaps can be measured from span bounding boxes (`bbox_pt`) with PyMuPDF: the gap between
the last line of one paragraph and the first of the next, minus the line height, is the space
before/after. Copy those values into the preset.
