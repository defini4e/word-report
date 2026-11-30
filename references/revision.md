# Incremental revision contract

Use this for ordinary localized natural-language feedback. The user need not supply detailed edits or block IDs. The agent decides a coherent edit scope, reads only needed sections, checks relevant evidence and preserves unaffected content. Use stable IDs for headings, figures, tables, equations and sources. No new dependencies, external service or indexing database.

## Inspect

```sh
python scripts/revise.py inspect /project/report.json
python scripts/revise.py inspect /project/report.json --section method
```

The first returns heading IDs, titles and original half-open block ranges; the second returns the selected numbered section (including descendant headings), its indexed blocks, local cited bibliography and SHA-256 of the source. Full source parsing happens in Python, not model context. Read another section when necessary to check shared conclusions/definitions. Unnumbered front matter and global restructures require targeted direct source edits; this tool is scoped to numbered sections.

## Patch

Write a small UTF-8 JSON patch, containing only changed blocks, using the actual hash and indices from inspection. Example (the hash below is a placeholder; replace it):

```json
{
  "base_sha256": "<sha256 from inspect>",
  "section": "method",
  "edits": [
    {"start": 4, "stop": 5, "blocks": [{"type": "paragraph", "text": "Updated paragraph with [[cite:demo-b]]."}]}
  ]
}
```

`start` inclusive, `stop` exclusive, both refer to the original source; edits must be nonoverlapping in ascending order. For insertion use `start == stop`, for deletion use an empty `blocks` list. Preserve the selected heading ID and level; do not insert an equal/higher heading outside the selected section. For new citations add a top-level `references` object containing newly verified source entries; existing shared metadata cannot be silently overwritten. Unused bibliography entries after the patch are removed and explicitly reported. Unknown or deleted-but-still-referenced targets, duplicate IDs, invalid blocks, stale source hashes and out-of-scope edits cause failure before output.

```sh
python scripts/revise.py apply /project/report.json /project/patch.json /project/report-v2.json
python scripts/generate.py /project/report-v2.json /project/report-v2.docx
python scripts/validate.py /project/report-v2.docx /project/report-v2.json
```

New JSON must reside beside the old JSON (relative image paths); originals are not overwritten. `PASS_PATCH` means the source is valid, not that the technical content has been reviewed. Unchanged block values and retained reference data are preserved; the program serializes the full JSON to disk (not model output). The generator rebuilds the DOCX deterministically and globally recalculates numbering/REF caches. Manual Word changes are not automatically synchronized. For multiple disjoint sections use separate patches against each new version. For broader changes, use a direct targeted edit, then generate and validate. Do not run the entire developer test suite on each ordinary revision.
