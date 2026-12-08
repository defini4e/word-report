# Input contract (v0.2.0)

One UTF-8 JSON object, not a Markdown document. This deliberately uses an explicit, small schema instead of guessing object boundaries or parsing ambiguous Markdown. The agent converts the requested report into this form; users need not write JSON themselves. See `../examples/report.json` for a complete example.

Top-level keys:
- `title`: optional string; uses existing 无编号标题 style, no extra title style.
- `header`: optional string; blank by default.
- `toc`: optional boolean, default true; false omits the TOC. The default TOC includes levels 1 and 2 only; body headings still support level 3. Requires a numbered heading when true.
- `blocks`: nonempty array in reading order.
- `references`: object keyed by stable source ID; each value has `text` (already verified/formatted bibliographic entry without numbering) and optional `url` (HTTP(S) hyperlink; no fetching). Include only cited sources. Citation ordering is determined by first occurrence. Provide canonical IDs for identical sources; the tool does not identify bibliographic duplicates by fuzzy matching or verify citation facts.

Block types (required fields shown):

```json
{"type":"heading","level":1,"id":"intro","text":"研究背景"}
{"type":"unnumbered","text":"摘要"}
{"type":"paragraph","text":"根据相关研究[[cite:source-a]]，见[[fig:trend]]。"}
{"type":"figure","id":"trend","path":"images/trend.png","caption":"试验结果","width_cm":12,"alt":"试验趋势曲线"}
{"type":"table","id":"data","caption":"试验参数","rows":[["参数","数值"],["温度","25 ℃"]]}
{"type":"equation","id":"ratio","math":["q = ",{"frac":["F","A"]}]}
```

- Heading levels 1–3, never skip an ancestor, no handwritten heading numbers. Use a unique ID per object type. IDs: ASCII letter followed by up to 79 letters/digits/underscore/hyphen.
- Paragraphs are plain text, one block per paragraph. No inline Markdown formatting, HTML or bold. Use line breaks only where intentional.
- Figure: PNG/JPEG located inside the source directory, path relative to the JSON; width defaults to 12 cm and is capped by available page dimensions. `alt` and `width_cm` are optional. Caption omits its label/number. Use properly licensed images and keep image text/font quality under separate review. The program does not rewrite image pixels.
- Table: rectangular array of strings, first row header, at least one data row, up to 20 columns; equal column widths; repeating header and white three-line style. No merged cells, nested tables or arbitrary widths in this release. Review wide/long content visually.
- Equation: editable OMML. A string is a literal math run; a list concatenates expressions. Supported operators: `{"frac":[numerator,denominator]}`, `{"sup":[base,exponent]}`, `{"sub":[base,index]}`, `{"sqrt":expression}`. Expressions may nest. No raw LaTeX/MathML import or arbitrary OMML. Long expressions may exceed one line; inspect. The template requests Times New Roman, but an Office math renderer may require a math-capable fallback.

## Internal references

| Token | Result | Mechanism |
|---|---|---|
| `[[cite:source-a]]` | superscript `[1]` | native numbered paragraph, bookmark, REF with paragraph number |
| `[[fig:trend]]` | 图 1 | SEQ Figure + bookmark + REF |
| `[[tab:data]]` | 表 1 | SEQ Table + bookmark + REF |
| `[[eq:ratio]]` | 式 (1) | SEQ Equation + bookmark + REF |
| `[[sec:intro]]` | 第 1 节 | native heading list + bookmark + REF full number |

Use tokens in body paragraphs, unnumbered paragraphs, captions and cells. Forward references are supported. Use adjacent citation tokens for multiple sources, e.g. `[[cite:a]][[cite:b]]`; The generator sorts each adjacent cluster by final numeric bibliography number (horizontal spaces between tokens are permitted and removed). References separated by punctuation or prose are distinct citation positions and are not moved. Do not collapse to ranges, because references must remain individually linked. Keep pinpoint pages/sections as explicit prose next to the citation, e.g. `参见[[cite:a]]第 12 页。` IDs, not current numbers, identify targets. Numeric square brackets in normal input prose are reserved for citations; use other notation for arrays or intervals. External source figure numbers in ordinary prose are allowed, but internal figure/table numbers must be tokens. Headings, header, title and math do not accept reference tokens. Bibliographic text is preserved verbatim; the agent is responsible for GB/T 7714 or other requested citation standard and source verification.

## Template contract

`assets/default.dotx` is the user's final template. It indents TOC2 by 0.5 cm and sets 15 pt of space before numbered level-1 chapter headings. Level-2 and level-3 headings, unnumbered headings, and the rest of the styles are unchanged; output packages normalize `w:sz`/`w:szCs` values like `21.0` to `21` (integer half-points, same 10.5 pt). The generator uses the following existing stable IDs, regardless of localized Word display names:

`a1` 正文; `1`, `21`, `31` 标题1–3; `ReportUnnumberedHeading` 无编号标题; `ReportFigure` 图片; `ReportFigureCaption` 图题; `ReportTableCaption` 表题; `ReportTableText` 表格正文; `ReportEquation` 公式; `ReportBibliography` 参考文献; `ReportCitation` 文献引用; `ReportTable` 三线表; `a5` 页眉; `TOC1`–`TOC3` 目录。

For customization, make a copy of the bundled DOTX and edit the existing styles in Word (do not delete/recreate styles or change IDs, numbering bindings or equation tabs). Supply `--template` to both commands. Arbitrary unrelated templates and automatic style mapping are not supported. A custom template must be separately reviewed for correctness; validation compares generated styles to the supplied template, not to an invented format.

## Updating in Word

The initial file contains genuine REF, SEQ and TOC fields and cached reference numbers. Page numbers for the TOC cannot be calculated by the generator. Open in desktop Word, Ctrl+A, F9, choose 更新整个目录, repeat once if forward references changed, save. Ctrl+click references to jump. On macOS use Word's Select All and Update Field commands. Update after moving or inserting targets; if the source changes, regenerate for guaranteed ID-based mapping and first-citation ordering and ascending order within each citation cluster. Updating fields in Word after manual bibliography reordering updates numbers but does not reorder adjacent REF fields; regenerate from source to restore cluster order. Moving an existing bookmarked paragraph preserves the target only if the bookmark moves with it. Deleting a referenced target is an error, not an automatic reassignment. The structural validator is for freshly generated files before Word rewrites fields/TOC; it does not certify arbitrary edited documents.
