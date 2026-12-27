# Changelog

All notable changes are recorded here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased]

### Features

- Structured Keep a Changelog notes grouped as Features, Bug fixes, and Tax-law updates.
- User-initiated offline `check-update` compares the installed version against local `CHANGELOG.md` or a caller-specified `--changelog` / `--manifest` file and prints a multi-version delta grouped by Features, Bug fixes, and Tax-law updates. The command never runs on startup and never phones home.
- Dismissible `whats-new --state <file>` / `whats-new --state <file> --dismiss` stores the last seen version in a user-chosen state file and refuses symlink, vault, secret, and file-as-parent paths. OS root symlink ancestors such as macOS `/var` are allowed so a normal temp path still works.
- Command line: when a PDF is passed to `extract` (a `.pdf` name, in any letter case, or a file with a `%PDF-` header read with `--format`), the error on standard error ends with `For PDF files, see sovereign-pdf-extract (https://github.com/ShatteredSovereign/sovereign-pdf-extract).` Standard output, JSON results and exit codes are unchanged, and other unsupported inputs get no hint.
- Repository: GitHub Actions in `.github/workflows` are pinned to full commit SHAs, with the version in a comment so Dependabot can update them.
- Repository: `.github/workflows/release.yml` publishes a `v*` tag to npm with provenance (`npm publish --provenance`) after checking that the tag matches `package.json` and running `verify` and `smoke`, then attaches the packed tarball to the GitHub Release. It uses npm trusted publishing (OIDC), which must be configured on npmjs.com before the first tagged release.
- Repository: `CODE_OF_CONDUCT.md` (Contributor Covenant 2.1), `.github/PULL_REQUEST_TEMPLATE.md` and `llms.txt`.
- Repository: `CHANGELOG.md` is included in the npm package.
- `examples/`: a runnable Node.js example that uses the built package from a checkout.
- README: a "More from Tyler" section linking the GitHub profile and the other public repositories.
- CONTRIBUTING: documents the CI platform policy (Ubuntu and Windows required, macOS optional).
- Command line: `--help`, `-h`, no command, `extract --help` and `feedback --help` end with the repository and feedback links, and a `feedback` draft ends with one line pointing to the repository, only when a person is reading in a terminal. Output is unchanged when piped, in CI, or with `--json`. No install script was added.
- Skip reason `unsafe-entry`: a ZIP part whose name is not a plain relative path, or whose metadata marks it as a symlink, directory or other non-regular file, is listed in `skippedEntries` and is not read.
- Package description names Word, Excel and PowerPoint alongside .docx, .xlsx and .pptx. Keywords include `zip-bomb`, `nodejs`, `typescript`, `zero-dependency`, `document-parsing`, `rag`, `llm`, `word`, `excel`, `powerpoint`, `grok-build` and `byok`.
- README: the opening sentence names Word, Excel and PowerPoint files. Extracted text can be passed to Grok Build or another BYOK workflow. This package does not run a model and does not read an API key.
- `llms.txt`: adds When to use, When not to use (including a pointer to sovereign-pdf-extract for PDFs), install with a minimal example, CLI flags and exit codes, and sibling packages.
- README: the install section says the package is ESM only and that CommonJS can still `require()` it on Node 22.12 and newer.
- Tests: the hostile-input timing checks in `test/hostile-input.test.ts` compare a large input with a quarter-size one instead of a fixed wall-clock budget, so a busy machine no longer fails them while quadratic growth still does. The zip bomb and entity cases, whose work does not grow with the input, use a generous ceiling only.
- Command line: `help` shows the top-level usage, matching `--help` and `-h`.
- CHANGELOG: the Unreleased section is listed first, as Keep a Changelog requires.

### Bug fixes

- CLI fail-closed parsing: unknown flags (`--bogus`, `-Z`), missing option values, invalid subcommands, and trailing arguments after `--help`/`--version` exit 2 with a stderr usage error.
- ZIP reader: a central-directory record is used only when its header, name, extra field and comment all lie inside the directory span declared by the end record. Truncated extra or comment lengths, a directory size that stops before a later record, ZIP64 sentinel values, and a directory that runs past the end record no longer accept a partial or out-of-span entry. A local-header offset that does not point at a local header, or whose name and extra lengths leave the archive, is treated as unreadable.
- ZIP reader: stopping at a bad or truncated central-directory header is no longer silent. `extractOoxml` sets `directoryIncomplete: true`, `extractOoxmlText` calls `onIncomplete`, the command line warns, and `review: true` reports `directory_incomplete` so a partly walked directory cannot read as `clean`. Entries read before the stop are still returned.
- Feedback redaction: the home directory's trailing `/` and `\` characters are now trimmed by a linear scan instead of a `/[\\/]+$/` replace, which CodeQL flagged as polynomial (`js/polynomial-redos`). Results are unchanged.
- Command line: `--help`, `-h`, `help`, `--version` and `-v` reject trailing unknown flags (`--bogus`, `-Z`, `--unknown=1`) with a stderr error and exit code 2. `check-update --help` and `update --help` do the same instead of ignoring the extra flag.
- ZIP reader: entry names with null bytes, `..` segments, absolute paths, Windows drive letters or backslashes are skipped with reason `unsafe-entry`. A spreadsheet part named `xl/worksheets/sheet1.xml` plus a hidden suffix after a null byte is no longer read as a worksheet.
- ZIP reader: symlink, FIFO, device, socket and directory entries are skipped with reason `unsafe-entry` instead of treating the stored payload as document XML or text.
- Built CLI tests rebuild `dist/` through Node and the local TypeScript compiler, so they run on Windows without spawning `npm`.

### Tax-law updates

- None in this release.

## [0.4.0] - 2026-12-24

### Features

- Zero-telemetry update UX:
  - Offline build-age hint (`TOOL_RELEASE_DATE = "2026-12-24"`): emits one neutral stderr line pointing to `check-update` on interactive TTYs once a build is more than 90 days old; silent in CI, non-TTY pipes, `--json`, `--format=json`, `--quiet`, or with `NO_UPDATE_NOTIFIER`, with zero network calls, background watchers, or state files.
  - Explicit opt-in `update [--dry-run] [--json]` command: detects global npm/pnpm/yarn/bun installs and upgrades via direct argument list (no shell), while leaving local `node_modules`, `npx` caches, and source checkouts untouched and printing the exact upgrade command instead.

### Bug fixes

- None in this release.

### Tax-law updates

- None in this release.

## [0.3.0] - 2026-12-22

### Features

- Opt-in deterministic extraction fidelity scoring and structural review flags via `extractOoxml(bytes, format, { review: true, reviewLimits? })`. Leaving `review` unset keeps output byte-for-byte and key-for-key identical to v0.2.0.
- Package, `.docx`, `.xlsx` and `.pptx` detectors covering unreadable/skipped/truncated inputs, embedded images and OLE objects, low text-to-size ratio (pasted scans), hidden sheets/rows/columns/slides/text, missing cached formula values, Excel formula error literals, external workbook links, merged cells, tracked changes, unresolved deletions, comments, footnotes/endnotes, headers/footers, charts/diagrams, and presentation slide order differences.
- Bounded report size (`maxFlags` default 100 with `omitted` counts, `maxSamplesPerFlag` default 5 with contiguous xlsx range collapsing, `maxReviewXmlBytes` default 16 MiB) and deterministic integer scoring (`fidelityScore` 0-100, tiers `clean` / `review_recommended` / `review_required`).
- CLI flags `--review` (adds `review` to `--json` or prints a sanitized one-line summary to stderr without altering stdout) and `--fail-on-review[=review_required|review_recommended]` (exit code `3` when threshold is met; exit `1` and `2` retain precedence).
- Exported review types: `ReviewReport`, `ReviewFlag`, `ReviewFlagCode`, `ReviewTier`, `ReviewSeverity`, `ReviewCategory`, `SuggestedAction`, `ReviewLocation`, `ReviewLimits`.

### Bug fixes

- None in this release.

### Tax-law updates

- None in this release.

## [0.2.0] - 2026-12-22

### Features

- `npx sovereign-ooxml-text-extract extract <file> [--json] [--format docx|xlsx|pptx]`: prints the plain text of a `.docx`, `.xlsx` or `.pptx` file (`.docm`, `.xlsm` and `.pptm` too), or the full result as JSON. The file is refused before reading when it is over 256 MiB, and error messages escape control characters. Exit codes: 0 done, 1 unreadable or not a document, 2 wrong usage. `--help` and `--version` work on the command and on `extract`. `feedback` works as before. The fresh-install smoke test now runs `extract` on the real fixtures.
- Spreadsheet worksheets are read in the order `xl/workbook.xml` lists them, resolved through `xl/_rels/workbook.xml.rels`, instead of by the number in the part name. Worksheets the workbook does not list follow in part-name order. When the workbook or its relationships are missing or unusable, the old part-name order is kept. External relationships and targets that leave the package are ignored. The workbook and relationships parts have their own 4 MiB budget and do not count against `maxXmlBytes`.

### Bug fixes

- None in this release.

### Tax-law updates

- None in this release.

## [0.1.6] - 2026-12-21

### Features

- `npm run benchmark`: a reproducible suite that builds synthetic .docx, .xlsx and .pptx files and hostile archives in code, then measures throughput, memory and safety handling. The report from one run is in `docs/benchmarks/2026-12-21-ooxml-benchmark/report.md`.
- `npm run demo`: the terminal demo shown in the README, measured live.
- `npx sovereign-ooxml-text-extract feedback`: drafts a bug report or feature request, with versions attached and home paths, keys, tokens, e-mail addresses and environment values removed, and opens a pre-filled GitHub issue for the user to review and submit. It sends nothing itself. The same is available in code as `buildFeedbackReport()`, `feedbackUrl()` and `redactText()`. The issue forms gained a link to it and an optional version field on feature requests. The package now has a `bin` entry that does only this.

### Bug fixes

- A Word part made of many start tags that never reach a closing `>` (for example 400,000 repeats of `<w:p a="`, 3.2 MB) took about 12 seconds to read, and over a minute at twice that size, because each tag searched to the end of the part for a `>` that was not there. It now stops at the first such tag and finishes in about 20 ms. The inputs sit well inside the default 16 MiB budget, so `maxXmlBytes` did not bound the cost. Found by the new scaling probe in `scripts/benchmark.mjs`; the regression tests are in `test/hostile-xml.test.ts` and `test/docx-nested-paragraphs.test.ts`. Output is unchanged for every input that finished before.

### Tax-law updates

- None in this release.

## [0.1.5] - 2026-12-12

### Features

- XML parts saved as UTF-16 (little-endian or big-endian, with or without a byte-order mark) are read. Before, they read as empty text.
- A part in UTF-32 is skipped and listed in `skippedEntries` with reason `unsupported-encoding`, instead of reading as empty text.
- Stress tests: 100,000 paragraphs, 50,000 spreadsheet cells, 1,000 slides with notes, 2,000 mutated archives, and an archive with 65,535 entries.

### Bug fixes

- None in this release.

### Tax-law updates

- None in this release.

## [0.1.4] - 2026-12-12

### Features

- When an archive lists the same text part more than once, only the first copy is read. Later copies are listed in `skippedEntries` with reason `duplicate`. Before, every copy was read and its text repeated. Real Office files do not list a part twice.

### Bug fixes

- None in this release.

### Tax-law updates

- None in this release.

## [0.1.3] - 2026-12-12

### Features

- None in this release.

### Bug fixes

- Spreadsheet cells no longer include East Asian phonetic guides (ruby, `rPh`) after the text they annotate, in both shared strings and inline strings. `東京` with the guide `トウキョウ` used to read `東京トウキョウ`.

### Tax-law updates

- None in this release.

## [0.1.2] - 2026-12-12

### Features

- None in this release.

### Bug fixes

- Word paragraphs that contain a text box no longer lose the text after the text box. A text box holds paragraphs of its own, and a paragraph used to end at the first end tag, which belonged to the text box. Paragraphs are now matched with nesting, and the text box's text is read inline.
- Content written as a markup-compatibility alternative (`mc:AlternateContent`) is read once, from `mc:Choice`. Word writes a text box in both `mc:Choice` and `mc:Fallback`, so its text used to appear twice. A fallback with no choice is still read. This applies to all three formats.

### Tax-law updates

- None in this release.

## [0.1.1] - 2026-12-12

### Features

- `emptyReason` on `Extraction` (type `EmptyReason`): when `text` is empty because the input could not be read, it says whether the input is not a ZIP archive (`not-a-zip`), an OLE compound file such as a password-protected or legacy Office file (`encrypted`), or a ZIP archive with no readable parts for the format (`no-text-parts`). `extractOoxmlText` calls `onIncomplete` in these cases. Before, all empty results looked alike.
- `maxCompressionRatio` option and skip reason `compression-ratio`: an optional per-part compression-ratio check for parts that inflate to 1 MiB or more. Off by default, because legitimate XML can compress about 1,000:1.
- Hostile-input tests for zip bombs, path-traversal entry names, XXE and billion-laughs payloads, 100,000-deep nesting, malformed and encrypted files, and huge single parts.
- `extractOoxml` and `extractOoxmlText` for `.docx`, `.xlsx` and `.pptx`.
- Limits on entry count, total uncompressed XML and output length, with `skippedEntries`, `entryLimitReached` and `truncated` diagnostics.
- docx text is read per paragraph with runs rejoined, so words split across formatting runs stay intact.
- xlsx output is one line per row with tab-separated cells, covering shared strings, inline strings, formula string results and numeric values, with worksheets in numeric order.
- pptx slides in numeric order, each followed by its speaker notes.
- XML entities are decoded in a single pass, including numeric references.
- `npm run smoke`: a fresh-install smoke test against the packed package, covering real Office files and hostile archives.
- TSDoc on every export, strict TypeScript configuration, ESLint with a TSDoc requirement, 100% coverage thresholds and CI.
- `extractOoxmlText` takes an `onIncomplete` callback (type `ExtractTextOptions`) that reports when its text is partial: truncated, part limit reached or entries skipped. Before, only `extractOoxml` could say so.
- CI runs on Ubuntu, macOS and Windows with Node 22 and 24. Checkouts are forced to LF so Windows behaves like the other systems.
- Development dependencies: ESLint 9 to 10, `@eslint/js` 9 to 10, `eslint-plugin-jsdoc` 50 to 65 and `vite` 6 to 8. `eslint-plugin-jsdoc` 65 requires Node `^22.22.2 || >=24.15.0`, so working on the repository now needs Node 22.22.2 or newer (or 24.15+); the published package has no runtime dependencies and still supports 22.12. The code already passes the stricter ESLint 10 recommended rules, so no source change was needed.
- Node 18 and 20 are no longer supported. `engines.node` is now `>=22.12.0` and CI runs Node 22 and 24 on Ubuntu, macOS and Windows. Node 18 and 20 are past upstream end-of-life, and the test runner now needs 22.12.
- Development dependencies: vitest and `@vitest/coverage-v8` moved from 2.1 to 5.1.2 (with `vite` 6.4.6 as their peer) and `@types/node` to 22.x. `npm audit` on the full dependency tree now reports 0 vulnerabilities (it reported 10 in the test runner before, 3 of them critical), and CI runs it on every push. None of those advisories reached the published package, which has no runtime dependencies.
- A weekly Dependabot configuration (`.github/dependabot.yml`) proposes npm and GitHub Actions updates as pull requests.
- The default `maxEntries` is 1,024 (was 64). With 64, a 33-slide deck with speaker notes already lost its last slides without any sign of it. The total-XML byte budget remains the limit that bounds a hostile archive's cost.

### Bug fixes

- Input that is not bytes (`null`, `undefined`, a number) returns empty text with `emptyReason: "not-a-zip"` instead of throwing a `TypeError`, and `null` options are treated as no options. A string was already read as its UTF-8 bytes.
- The input `Buffer` is no longer copied before reading.
- XML elements are now found by a linear scan. The previous regular expressions were quadratic on start tags with no end tag, so a few kilobytes of hostile `.docx` could block the event loop for minutes.
- A self-closing `<row/>` in a worksheet is read as an empty row instead of swallowing the next row.
- XML comments are removed before reading, in every format. A comment inside a paragraph, such as `<!-- <w:t>x</w:t> -->`, used to be read as body text.
- Word documents with tracked changes now read as if every change were accepted. Text inside `w:del` and `w:moveFrom` (which Word writes as ordinary `w:t` runs there) used to be included, so deleted wording appeared in the extract.
- `maxOutputChars` no longer cuts an emoji or other astral character in half. Cutting `ab🙂cd` at 3 used to return `ab` plus a lone surrogate (malformed UTF-16); it now returns `ab`. The limit is documented in UTF-16 code units, and a negative limit counts as zero (it used to drop characters from the end).
- Worksheet cell types are read with a small attribute reader, so `t='s'`, bare `t=s` and `t = "s"` work as well as `t="s"`. Before, a single-quoted shared-string cell printed its table index instead of its text, and text that merely looked like `t="s"` inside another attribute could be mistaken for the type.
- A Word line break with attributes, such as the page break `<w:br w:type="page"/>`, now ends the line. Before, the text on either side of a page break ran together (`onetwo`). Tab stop definitions (`<w:tab w:val="left" .../>`) are still not read as tabs.
- Spreadsheet cells keep their grid column. Excel leaves empty cells out and stores a merged range's value in its first cell only, so `A1` and `C1` used to read as two adjacent fields and every field after a merged range shifted left. Cell `r` references now set the column, and a row missing between two written rows shows as one blank line. Padding is capped so a hostile reference like `XFD1` repeated on every cell cannot multiply the output.

### Tax-law updates

- None in this release.
