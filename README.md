# Word Report Skill

A portable, template-backed Word report generator for agent workflows. Chinese technical report formatting by default. No Microsoft Word, network service, API key or machine-specific path is required to generate DOCX files.

**Version: 0.2.0.** See [中文说明](README.zh-CN.md), [test records](TEST-RESULTS.md) and [GitHub Actions](https://github.com/defini4e/word-report/actions).

## Install

Download the versioned ZIP from [GitHub Releases](https://github.com/defini4e/word-report/releases) and extract the entire `word-report/` folder. For Codex, place it in `~/.agents/skills/` (user scope) or `.agents/skills/` (project scope). Use one recognized location and keep the directory structure intact. Start a new session and ask: “Use the word-report skill to generate an editable Word report.”

Python 3.10+ is required. From this directory, run:

```sh
python -m pip install -r requirements.txt
python scripts/generate.py examples/report.json example.docx
python scripts/validate.py example.docx examples/report.json
python -m unittest discover -s tests -v
```

Use an isolated Python environment if appropriate. On systems with `python3` rather than `python`, use that interpreter consistently. The generator refuses to overwrite files.

## Design

- Stable Chinese template styles, native Word multilevel lists, white three-line tables, no bold. Level-1 chapter titles have 15 pt of space above them; subheadings are unchanged.
- Semantic UTF-8 JSON input; agent writes content, deterministic Python builds DOCX. No custom styles invented per report.
- Native numbered bibliography + superscript REF fields; figures, tables and equations use SEQ and REF; section links use heading numbering.
- Independent read-back validation checks actual XML, reference links/targets, cached values, source block order/text, style and numbering preservation.
- Optional compatible template (`--template`); edit a copy of the included DOTX, preserve style IDs and numbering bindings.

See [input contract](references/input.md) for supported types. The bundled example uses deliberately fictional sources and a synthetic plot, not real research. The source file and images are the editable generation inputs.

## Iterative revisions

Retain the source JSON and assets. `scripts/revise.py inspect` returns a compact outline or the selected section; `apply` accepts a small, hash-guarded block patch and writes a new source version. See [revision contract](references/revision.md). Unaffected blocks are preserved; the engine recalculates all numbering. Default TOC covers levels 1–2 with level 2 indented 0.5 cm; body headings retain all three levels. Adjacent citation tokens are sorted by final numeric reference number. Regenerate after manual Word bibliography reordering to restore cluster order.

## Limitations and license

`PASS_STRUCTURE` means XML/read-back validation, not proof of identical Word pagination. Open the output in desktop Word, update all fields and the entire TOC (repeat if needed), and inspect/save. The initial TOC shows an update prompt; no fake page numbers are generated. Fonts must be installed; native equation math may require a math fallback. The validator is for freshly generated files, not arbitrary Word-edited documents. The engine does not import arbitrary DOCX, parse all Markdown or LaTeX, verify bibliographic facts, detect fuzzy duplicate sources, or support arbitrary template styles, complex tables or page sections. Use the documented contract.

The project, including the bundled template, is available under the [MIT License](LICENSE). Fonts are provided by your system. For desktop Word validation and the known LibreOffice TOC layout issue, see [test records](TEST-RESULTS.md).
