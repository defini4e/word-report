# Test record

## Earlier Linux checks

- Version: 0.2.0 preview; Linux, Python 3.13, python-docx 1.2.0.
- 29/29 unittest cases passed, including existing 18 cases and new tests for scoped revisions, unchanged blocks, stale source hashes, dangling references, new/removed bibliography entries, shared metadata protection, numeric citation order and two-level TOC.
- Demo: 6 body headings, 2 bibliography entries, 11 real REF fields, 3 SEQ fields; PASS_STRUCTURE. Rendered and visually reviewed with LibreOffice. Adjacent citation group displayed [1][2].
- LibreOffice UNO updated actual TOC: four entries, no level-3 entries; level 2 indented relative to level 1. Known preview issue: last short TOC entry's page number appears immediately after its title instead of at the right margin. Actual desktop Word behavior still needs acceptance. No claim of full TOC layout verification.
- Template changes limited to TOC2 left indentation and text tab position (0.5 cm increment); other template parts and styles unchanged. Generator uses TOC levels 1–2. Body numbering unchanged.
- Portable copy regression passes in a separate path with spaces and Chinese characters. No additional runtime dependencies.
- Adjacent references are ordered during generation; manually moving references in Word then updating fields does not reorder the REF fields themselves. Regenerate from source to restore ascending order.
- These checks did not cover desktop Word field updates or layout, nor token savings on real reports. Manual Word changes are not automatically imported.

## v0.2.0 release checks

- Windows, Python 3.12.16, python-docx 1.2.0: 29/29 unit tests passed. The bundled example generated and returned `PASS_STRUCTURE` on independent validation.
- Windows, macOS, and Linux CI results for the tagged commit are recorded in [GitHub Actions](https://github.com/defini4e/word-report/actions). The CI checks run generation and structural validation without a desktop Word layout engine.

## Chapter heading spacing change

- Linux: 30/30 unit tests passed, and the bundled example passed independent structural validation.
- Before/after LibreOffice rendering of the bundled example showed 15 pt of additional space before each of its two numbered chapter headings, without adding space before subheadings or changing its page count. Desktop Word field and TOC updates were not tested for this change.
