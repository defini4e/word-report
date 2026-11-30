# AGENTS.md

- Make the smallest change that satisfies the request. Preserve the JSON input contract, document semantics, and template formatting unless the task explicitly calls for a change.
- After a runtime or template change, run `python -m unittest discover -s tests -v`. Generate the bundled example into a fresh path and validate it against `examples/report.json`. For layout changes, also inspect the actual Word output and record which field and TOC updates were verified.
- Keep release notes and both READMEs aligned with verified behavior. Use a `vMAJOR.MINOR.PATCH` tag on a commit that passed the Windows, macOS, and Linux Actions matrix. Build the install ZIP from the tagged tree and include the entire skill under `word-report/`.
- Before committing or publishing, review the staged files and archive contents. Check Office package metadata, comments, hidden content, external relationships, embedded objects, and asset redistribution rights. Use synthetic examples and keep credentials, personal data, internal material, real reports, and machine-specific paths out of the repository and release.
