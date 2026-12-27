# sovereign-ooxml-text-extract

[![npm](https://img.shields.io/npm/v/sovereign-ooxml-text-extract)](https://www.npmjs.com/package/sovereign-ooxml-text-extract)
[![CI](https://github.com/ShatteredSovereign/sovereign-ooxml-text-extract/actions/workflows/ci.yml/badge.svg)](https://github.com/ShatteredSovereign/sovereign-ooxml-text-extract/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![node](https://img.shields.io/node/v/sovereign-ooxml-text-extract)](https://nodejs.org)

![Terminal demo: text extracted from synthetic docx, xlsx and pptx files, then a zip bomb, zip-slip names, XXE, entity expansion and corrupted archives handled with default limits](https://raw.githubusercontent.com/ShatteredSovereign/sovereign-ooxml-text-extract/main/docs/demo.gif)

Extract plain text from Word, Excel and PowerPoint files (`.docx`, `.xlsx`, `.pptx`) in Node.js, with no runtime dependencies. It uses Node's built-in `zlib`, reads only the XML parts that hold text, and enforces limits on entry count and uncompressed size, counted while inflating, so a hostile archive cannot expand past a budget you control. [Limits and safety](#limits-and-safety) says what that does and does not cover.

It is meant for ingestion tasks such as search indexing, document classification and feeding text to Grok Build or another BYOK (Bring Your Own Key) workflow. This package does not run a model and does not read an API key. It is not a document converter: layout, styles, images, comments and formulas are not preserved.

## Quickstart: command line

```sh
npx sovereign-ooxml-text-extract extract report.docx
npx sovereign-ooxml-text-extract extract book.xlsx --json --review
npx sovereign-ooxml-text-extract extract book.xlsx --fail-on-review
```

`extract` prints the plain text of a `.docx`, `.xlsx` or `.pptx` file (`.docm`, `.xlsm` and `.pptm` too). The format comes from the extension; `--format docx|xlsx|pptx` sets it for a file with another name. `--json` prints the full result (`text`, `truncated`, `entryLimitReached`, `skippedEntries`, `emptyReason`). Add `--review` to compute a deterministic fidelity score and structural review flags (included in `--json`, or printed as one summary line on stderr without altering stdout). Add `--fail-on-review` (or `--fail-on-review=review_recommended`) to exit 3 when the review tier meets or exceeds the threshold. The exit code is 0 when done, 1 when the file cannot be read or holds no readable document, 2 for wrong usage, and 3 when `--fail-on-review` triggers. Files over 256 MiB are refused before they are read. Skipped parts and limits that cut the text short are reported on standard error. `npx sovereign-ooxml-text-extract feedback` still drafts a bug report or feature request, as before.

## Install

```sh
npm install sovereign-ooxml-text-extract
```

Requires Node 22.12 or newer (Node 18 and 20 are past upstream end-of-life). Working on the repository itself needs 22.22.2 or newer (or 24.15+ on Node 24); see [CONTRIBUTING.md](CONTRIBUTING.md). ESM only: the package ships no CommonJS build. On Node 22.12 and newer, CommonJS code can still load it with `require()`, because those Node versions can `require()` an ES module that has no top-level `await`.

## Usage

```ts
import { readFile } from "node:fs/promises";
import { extractOoxml, extractOoxmlText } from "sovereign-ooxml-text-extract";

const bytes = await readFile("report.docx");

// Just the text. Pass onIncomplete to hear when a limit made it partial:
const text = extractOoxmlText(bytes, "docx", {
  onIncomplete: (result) => console.warn("partial text", result.entryLimitReached, result.skippedEntries),
});

// Text plus diagnostics:
const result = extractOoxml(bytes, "docx", { maxOutputChars: 100_000 });
if (result.truncated) console.warn("text was cut at maxOutputChars");
for (const skipped of result.skippedEntries) {
  console.warn(`skipped ${skipped.name}: ${skipped.reason}`);
}
```

You choose the format with the second argument; the file extension is not inspected. A file that is not a ZIP archive, or has no text parts, returns empty text.

### What you get

| Format | Output |
| --- | --- |
| `docx` | One line per paragraph (`word/document.xml`). Tabs and line breaks are kept. Text split across runs is rejoined, so `Rev` + `enue` reads `Revenue`. Text boxes anchored in a paragraph are read once, in place, each of their paragraphs on its own line. The pronunciation guide above ruby text (furigana) is left out, so only the base text is read. Tracked changes read as if all were accepted: deleted and moved-away text is dropped, inserted and moved-in text is kept. |
| `xlsx` | One line per row, cells separated by tabs. Each cell keeps its column: empty cells, and the cells a merged range covers, show as empty fields, and rows missing between two written rows show as one blank line. Shared strings, inline strings, formula string results and raw numbers are read. Strings written as `_x000D_`-style escapes are decoded. Worksheets are every `.xml` file directly under `xl/worksheets/` (`sheet1.xml`, `Sheet1.xml`, `sheet.xml`), read in the order `xl/workbook.xml` lists them (resolved through `xl/_rels/workbook.xml.rels`). Worksheets the workbook does not list follow in part-name order; when the workbook or its relationships are missing or unusable, all sheets are read in the order of the number that ends the name. |
| `pptx` | One line per paragraph, slides in numeric order, each slide followed by its speaker notes. |

XML entities (`&amp;`, `&lt;`, numeric references and so on) are decoded once. Runs of more than one blank line are collapsed.

## Deterministic review flags (`review: true`)

Pass `{ review: true }` to `extractOoxml` (or `--review` / `--fail-on-review` on the CLI) to attach a deterministic `review` report alongside the extracted text. Without `review: true`, output is byte-for-byte and key-for-key identical to v0.2.0.

```ts
const result = extractOoxml(bytes, "xlsx", { review: true });
if (result.review?.tier === "review_required") {
  console.warn("Needs review:", result.review.fidelityScore, result.review.flags);
}
```

### Scoring and tiers

All scoring uses deterministic integer math with zero runtime dependencies and zero network/LLM calls:

- Penalty per code: `high` = 40 (+5 per repeat, cap 60), `warn` = 12 (+2, cap 24), `info` = 2 (+1, cap 6).
- `fidelityScore = max(0, 100 - sum(penalty over codes))`.
- Tiers: `review_required` if any flag is `high`, `fidelityScore < 60`, or `scanIncomplete`; `review_recommended` if any flag is `warn` or `fidelityScore < 90`; otherwise `clean`.
- Output is bounded by `reviewLimits` (`maxFlags` default 100, `maxSamplesPerFlag` default 5, `maxReviewXmlBytes` default 16 MiB). Overflow is summarised in `review.omitted`.

### Flag catalog

- **Package**: `input_unreadable`, `part_skipped`, `duplicate_part`, `entry_limit_reached`, `output_truncated`, `embedded_image` (promoted to `high` when `low_text_for_size` fires; `docProps/` thumbnails are excluded), `embedded_object`, `low_text_for_size`, `empty_text_unread_parts`, `review_scan_incomplete`.
- **docx**: `tracked_insertions`, `tracked_deletions`, `tracked_change_unresolved`, `comments_present`, `footnotes_not_read`, `endnotes_not_read`, `headers_footers_not_read`, `hidden_text`, `alt_chunk`, `floating_content`, `table_structure_flattened`, `content_controls`.
- **xlsx**: `hidden_sheet`, `very_hidden_sheet`, `hidden_rows`, `hidden_columns`, `formula_no_cached_value`, `formula_error_value`, `external_workbook_link`, `merged_cells`, `chart_or_drawing`, `unread_sheet_kind`, `sheet_text_padding_capped`, `comments_present`, `unlisted_sheet`.
- **pptx**: `slide_image`, `chart_or_diagram`, `table_on_slide`, `embedded_object`, `hidden_slide`, `slide_order_differs`, `comments_present`.

*Scope limit*: review flags detect structural extraction risks (missing cached formula values, hidden content, embedded images/OLE objects, unread notes/headers, revisions, truncation). They do not evaluate formulas, run OCR, or verify semantic accuracy.

## Benchmarks and hostile-input results

Every figure below comes from one run of [`scripts/benchmark.mjs`](scripts/benchmark.mjs), which builds its documents in code from a fixed seed. Nothing is hand-edited. Run it yourself with `npm run build && npm run benchmark`. Machine: Intel(R) Xeon(R) Processor, 8 cores, Node v24.24.0. Your numbers will differ; the ratios between sizes and the pass or fail results should not.

Throughput on the large tier (single thread, default limits, about 8 to 9 MiB of inflated XML per file):

| Format | Archive | XML inflated | p50 | p95 | XML MiB/s | Peak RSS, one extraction |
| --- | --- | --- | --- | --- | --- | --- |
| docx | 1.0 MiB | 8.2 MiB | 133 ms | 157 ms | 60 | 85 MiB |
| xlsx | 1.9 MiB | 9.1 MiB | 245 ms | 279 ms | 37 | 126 MiB |
| pptx | 5.2 MiB | 8.0 MiB | 180 ms | 207 ms | 44 | 95 MiB |

A docx with 22 KiB of XML (4.9 KiB zipped) takes 0.43 ms at p50. Text from the synthetic corpus matched the expected lines exactly, in order, for all nine fixtures (up to 43,784 lines), tracked deletions never leaked, and headers, footers, footnotes and comments stayed unread as documented.

Hostile input: 22 of 22 cases pass. That covers a 256 MiB zip bomb in 255 KiB, a bomb whose header lies about its size, zip-slip entry names, XXE with a file and a network entity (the local listener received 0 requests), nested entity expansion, corrupted ZIP structure, 20,000 slides, a 1,000,000-cell shared-string amplification and 300,000-deep nesting. A further 30,000 seeded mutations of valid files threw 0 exceptions.

The suite also found a real bug in 0.1.5: a Word part made of 400,000 start tags that never reach a `>` took 12,437 ms to read. It now takes 20 ms. See the [changelog](CHANGELOG.md) and the before and after table in the [full report](https://github.com/ShatteredSovereign/sovereign-ooxml-text-extract/blob/main/docs/benchmarks/2026-12-21-ooxml-benchmark/report.md).

## Limits and safety

| Option | Default | Meaning |
| --- | --- | --- |
| `maxEntries` | 1,024 | Maximum number of XML parts read (slides and their notes, worksheets, the shared-strings table and the Word body each count as one). |
| `maxXmlBytes` | 16 MiB | Maximum total uncompressed XML across parts, enforced while inflating, so a small archive that declares a small size but inflates to a large one is stopped. |
| `maxCompressionRatio` | off | Optional zip-bomb check: a part that inflates to 1 MiB or more and to more than this many times its compressed size is skipped with reason `compression-ratio`. Off by default, because legitimate XML can compress about 1,000:1 (close to deflate's maximum of about 1,032:1), so any useful default would reject real documents. |
| `maxOutputChars` | none | Truncates the returned text to this many UTF-16 code units (`string.length`). The cut never splits an emoji or other astral character, so the text can be one unit shorter than the limit but is always well-formed. |

Entries that cannot be read are skipped and listed in `skippedEntries` with a reason: `size-limit` (also used for a worksheet whose text would be more than four times `maxXmlBytes`, which shared strings reused by many cells can cause), `inflate-error`, `unsupported-compression`, `encrypted`, `compression-ratio`, `duplicate`, `unsupported-encoding` or `unsafe-entry`. `entryLimitReached` is true when more matching parts existed than `maxEntries` allowed. `directoryIncomplete` is true when the archive's end record named a central directory that could not be walked to the declared entry count and size; entries read before the stop are still returned, and later entries may be missing. When `text` is empty because the input could not be read, `emptyReason` says why: `not-a-zip` (not a ZIP archive, or not bytes at all), `encrypted` (an OLE compound file: a password-protected or legacy Office file) or `no-text-parts` (a ZIP archive with no readable parts for the requested format). Malformed archives never throw, and XML is scanned in linear time, so a part stuffed with unclosed tags or nested 100,000 elements deep cannot stall or crash the process. The only exception is an unsupported `format` argument, which throws a `TypeError`.

### What the limits do and do not cover

- **Compression ratio is not limited by default.** `maxXmlBytes` caps how much any archive can inflate to, so a bomb costs at most the budget (about 16 MiB and a few hundred milliseconds at the default). `maxCompressionRatio` adds a ratio check for callers who want one.
- **Inflated size is counted, not trusted.** Sizes written in a ZIP header are chosen by whoever made the file, so the budget is checked against the bytes that actually come out of `inflate`. A 256 MiB bomb in a few hundred KiB is skipped without being inflated.
- **The whole archive is held in memory.** A Buffer input is read without copying; other byte arrays are copied once. The input size is not limited here; cap uploads before you call.
- **Work is synchronous.** A part at the default 16 MiB budget takes a few hundred milliseconds and roughly four times its size in transient heap (measured at about 60 MiB over the baseline for a 15.5 MiB part of plain text, and about 70 MiB for one made entirely of entity references). On a server that handles untrusted uploads, run extraction in a worker thread with its own heap limit and a timeout; do not rely on any one library's limits as your only defence.
- **Nothing touches the file system.** Entries are read from memory and never written. A part whose name is not a plain relative path (null bytes, `..`, absolute paths, Windows drive letters or backslashes) or whose ZIP metadata marks it as a symlink, directory or other non-regular file is skipped with reason `unsafe-entry` and is not read.
- **DTDs and entity declarations are not processed.** Only the five predefined entities and numeric references are decoded, so external entities are never fetched and entity-expansion ("billion laughs") input stays inert text.
- **No guarantee beyond that.** This has been exercised with the hostile files described in the smoke test and the tests, not audited. A parser this small can still have attack surface nobody has found.

## API

- `extractOoxml(bytes, format, options?)` returns `{ text, truncated, entryLimitReached, skippedEntries, emptyReason?, directoryIncomplete? }`
- `extractOoxmlText(bytes, format, options?)` returns the text only. Its options add `onIncomplete(result)`, called once before it returns when the text is not the whole document (`maxOutputChars` cut it, `maxEntries` left parts unread, the central directory could not be walked completely, or entries were skipped). Without it, partial text looks the same as complete text.

Types `EmptyReason`, `OoxmlFormat`, `ExtractOptions`, `ExtractTextOptions`, `Extraction`, `SkippedEntry` and `EntrySkipReason` are exported. Every export has TSDoc.

## Limitations

- **Text only.** Headers, footers, footnotes, comments, text boxes outside body paragraphs, charts, SmartArt, shapes drawn on worksheets and embedded objects are not read. Table structure in `docx` is not preserved (each cell paragraph becomes a line).
- **Spreadsheets.** Formulas are not evaluated. Only cached values stored in the file are read, so a file saved by a library that does not compute formulas has empty formula cells. Dates appear as the stored serial number and booleans as `1` or `0`. Column padding is capped at the size of the part (and at least one full row of 16,384 columns), so a hostile file cannot inflate the output; past the cap, cells are packed together. Hidden sheets are read. Sheets are read in the order `xl/workbook.xml` lists them. A worksheet that the workbook does not list is read after the listed ones, in part-name order. When `xl/workbook.xml` or `xl/_rels/workbook.xml.rels` is missing, unreadable or lists no sheet that can be resolved, sheets are read in the order of the number in their part name (`sheet2.xml` before `sheet10.xml`). Those two parts are read with their own 4 MiB budget, separate from `maxXmlBytes`. External relationships (`TargetMode="External"`) and targets that leave the package are ignored. Macro sheets and chart sheets are not read.
- **XML handling.** Parts are processed with regular expressions that target the well-formed XML Office applications write. This is not a general XML parser: CDATA sections are not handled. A prefix other than the usual one (`x:` for spreadsheets, `ns0:` or another for Word and slides) is read when the part's root element declares it; a default namespace is read for spreadsheets only, and a prefix declared lower down is not found. XML comments are removed before reading (an unterminated one removes the rest of the part). A tracked deletion whose end tag is missing, or one nested inside another `w:del`, cannot be located, so its text is read.
- **Encoding.** XML parts are decoded as UTF-8 or UTF-16 (either byte order, with or without a byte-order mark). A UTF-32 part is skipped with reason `unsupported-encoding`.
- **ZIP support.** Stored and deflate entries only. ZIP64, multi-disk archives and encrypted entries are not supported. Encrypted (password-protected) Office files use a different container (OLE) and return empty text with emptyReason "encrypted".
- **Legacy formats.** `.doc`, `.xls`, `.ppt`, OpenDocument and Pages/Numbers/Keynote files are not supported.
- **Tested** with synthetic archives and with small files written by python-docx, openpyxl and python-pptx (`test/fixtures/`). A play test also ran about 720 public test files (Apache POI, python-docx, python-pptx) and compared the text with LibreOffice's own conversion; what it found is fixed above. It has not been run against a large corpus of documents from Word, Excel and PowerPoint themselves.

## Check the local changelog (`check-update`)

```sh
npx sovereign-ooxml-text-extract check-update          # human-readable
npx sovereign-ooxml-text-extract check-update --json   # machine-readable
npx sovereign-ooxml-text-extract check-update --changelog ./CHANGELOG.md
npx sovereign-ooxml-text-extract check-update --manifest ./releases.json
```

This command is manual and offline. It compares the installed version with local `CHANGELOG.md`, or with a file you name using `--changelog` or `--manifest`, and prints an aggregated multi-version delta grouped by Features, Bug fixes, and Tax-law updates. Nothing is fetched. No command checks for updates on startup or in the background.

| Result | Output | Exit code |
| --- | --- | --- |
| Up to date | `sovereign-ooxml-text-extract <version> is up to date.` | 0 |
| Newer notes in the changelog | Current version, latest documented version, and the grouped delta | 0 |
| Unreadable changelog, vault path, or wrong arguments | A short message on standard error, no stack trace | 2 |

`--json` prints `{ package, currentVersion, latestVersion, updateAvailable, status, message, changelogDelta }`. Wrong arguments exit 2.

## What's New (`whats-new`)

```sh
npx sovereign-ooxml-text-extract whats-new --state ./whats-new.json
npx sovereign-ooxml-text-extract whats-new --state ./whats-new.json --dismiss
```

`whats-new` is user-initiated. It prints local release notes since the last dismissed version. `--dismiss` records the current version in the `--state` file you choose. The state path must be a regular file path: symlink paths, paths under `.vault`, `vault`, or secret directories, and file-as-parent paths are refused with a clear error and a non-zero exit. Nothing is written unless you pass `--state`.

## Report a bug or request a feature

```sh
npx sovereign-ooxml-text-extract feedback
```

If the package is not installed in the current project, run `npx github:ShatteredSovereign/sovereign-ooxml-text-extract feedback` instead.

It asks what went wrong (or what you would like), drafts the issue with your package, Node.js and operating system versions, and opens a pre-filled GitHub issue. You read it, edit it and submit it from your own GitHub account. The tool sends nothing itself: no telemetry, no server and no token.

Before the draft is shown, home-directory paths, API keys and tokens, e-mail addresses and environment-variable values are removed. That is pattern matching, so it can miss an unusual secret: read the draft before you submit it.

Useful options: `--bug` or `--feature`, `--title`, `--message`, `--error-file <path>` (attach a log), `--out <path>` (save the full text), `--no-open` (print the link only) and `--help`. In code, `buildFeedbackReport()` and `feedbackUrl()` do the same job and return the link without opening anything.

## Star and feedback links on the command line

In a terminal, `--help`, `-h`, running with no command, `extract --help` and `feedback --help` end with the repository and feedback links, and a `feedback` draft ends with one line pointing to the repository. These lines appear only when a person is reading in a terminal: they are left out when output is piped, when standard input or output is not a terminal, when a CI variable such as `CI` or `GITHUB_ACTIONS` is set, and when `--json` is used. Nothing is printed after `extract` or `check-update`, there is no install script, and nothing is contacted. Importing the library prints nothing.

## Development

```sh
npm install
npm run verify     # typecheck, lint, tests with 100% coverage, build
npm run benchmark  # throughput, memory and hostile-input report (needs a build)
npm run demo       # the terminal demo above, measured live
```

CI runs the same steps on Ubuntu, macOS and Windows with Node 22 and 24. See [CONTRIBUTING.md](CONTRIBUTING.md).

### Fresh-install smoke test

`npm run smoke` installs the package the way a new user would (an `npm pack` of this checkout, into an empty project with an empty npm cache), runs `scripts/smoke/scenario.mjs` against the installed copy (the real files in `test/fixtures/`, plus a zip bomb, unclosed tags, thousands of parts, random bytes and truncated files) and type-checks `scripts/smoke/consumer.ts` against its published types. `SMOKE_SOURCE=github npm run smoke` installs from GitHub instead (`SMOKE_REF=<branch>` to pick a branch), which is exactly what the Install section above does. It needs network access to the npm registry.

## Comparison

Checked on 2026-12-21 against each project's README and package metadata. Versions: officeParser 8.9.1 (npm), mammoth 1.13.1 (npm), MarkItDown 0.1.10 (PyPI). These projects do more than this one; the table is about the narrow job of getting plain text out of Office files in Node.js.

| | sovereign-ooxml-text-extract | [officeParser](https://github.com/harshankur/officeParser) | [mammoth.js](https://github.com/mwilliamson/mammoth.js) | [MarkItDown](https://github.com/microsoft/markitdown) |
| --- | --- | --- | --- | --- |
| Runtime | Node.js 22.12+ | Node.js and browser | Node.js and browser | Python 3.10 to 3.14 |
| Runtime dependencies | 0 | 5 (`fflate`, `file-type`, `pdfjs-dist`, `tesseract.js`, `@xmldom/xmldom`) | 8 (`jszip`, `@xmldom/xmldom`, `underscore` and others) | Several Python packages (`beautifulsoup4`, `markdownify`, `magika`, `defusedxml` and others); Office formats need extras such as `mammoth`, `python-pptx`, `pandas` and `openpyxl` |
| Formats | `.docx`, `.xlsx`, `.pptx` | docx, pptx, xlsx, OpenDocument, PDF, RTF, CSV, Markdown, HTML | `.docx` | Many, including PDF, Office, images, audio and HTML |
| Output | Plain text | AST, Markdown, HTML, CSV, text, RAG chunks and more | HTML, or raw text with `extractRawText` | Markdown |
| Command line | `extract <file> [--json]` | Yes, many output formats | Yes, HTML to stdout | Yes, `markitdown file > out.md` |
| Limits on hostile archives | Entry count and inflated size, counted while inflating (16 MiB default) | `decompressionLimits` (512 MB uncompressed, 10,000 ZIP entries, and limits on cells, XML elements and repeated content) | Not documented in its README | README says it enforces some resource limits and callers should add process or sandbox limits |
| Hostile-input proof published | Benchmark and hostile-input suite in this repository: 22 of 22 cases, 30,000 mutations, 0 exceptions | Write-up on decompression bombs and SSRF | Not published in its README | Not published in its README |
| Coverage gate | 100% lines, branches, functions, statements, enforced in CI | Not stated in its README | Not stated in its README | Not stated in its README |

Use officeParser when you need other formats, structure or conversion; mammoth when you need Word formatting as HTML; MarkItDown when you work in Python or need Markdown from many file types.

## Prior art and credits

This package does one narrow thing: dependency-free text from `.docx`, `.xlsx` and `.pptx`, with limits. Others do more, or do it differently, and you should reach for them when you need what they offer:

- [officeParser](https://github.com/harshankur/officeParser) parses Office and several other formats into a document tree and converts between formats, including password-protected files. Its [write-up on decompression bombs](https://officeparser.harshankur.com/blog/security-war-stories-zip-bombs-and-ssrf.html) explains why the size in a ZIP header cannot be trusted; that lesson is why `maxXmlBytes` is checked against inflated output here.
- [mammoth.js](https://github.com/mwilliamson/mammoth.js) converts `.docx` to HTML (and can extract raw text), with style mapping. Use it when you need structure or formatting.
- [SheetJS](https://github.com/SheetJS/sheetjs) reads and writes spreadsheets in many formats. Use it when you need cell types, formulas, dates or styles.
- [office-text-extractor](https://github.com/gamemaker1/office-text-extractor) extracts text from `.docx`, `.pptx`, `.xlsx` and PDF by combining other libraries, and picks the extractor from the MIME type.
- [textract](https://github.com/dbashford/textract) extracts text from many file types; some of them (PDF, legacy `.doc`) rely on external programs being installed.
- David Fifield's [A better zip bomb](https://www.bamsoftware.com/hacks/zipbomb/) (USENIX WOOT 2019) is good background on why entry counts and inflated sizes both need limits.
- The file layout follows [ECMA-376 / ISO/IEC 29500](https://www.ecma-international.org/publications-and-standards/standards/ecma-376/) (Office Open XML).

## Conformance

Versioned cross-language JSON conformance vectors live in [`conformance/`](conformance/README.md) and are verified in CI via `test/conformance.test.ts`.

## License

MIT. Copyright (c) 2026 Infinite Systems LLC. See [LICENSE](LICENSE).

### Updating (zero telemetry)

- **Manual check**: `check-update [--changelog <file>] [--manifest <file>] [--json]` compares this version with the local changelog when you run it. Nothing checks in the background or at startup, and `check-update` makes no network request.
- **What's New**: `whats-new --state <file> [--dismiss] [--json]` prints dismissible first-launch notes and stores the last seen version in the path you choose.
- **Explicit opt-in upgrade**: `update [--dry-run] [--json]` queries the npm registry once because you ran it, then detects global npm/pnpm/yarn/bun installs and upgrades via direct argument list (no shell). Local `node_modules`, `npx` caches, and source checkouts are never modified; the exact upgrade command is printed instead.
- **Offline build-age hint**: when a build is more than 90 days past its release date, interactive terminals receive one neutral stderr line suggesting `check-update`. Zero network calls, zero state files, and strictly suppressed in CI, non-TTY pipes, `--json`, `--format=json`, `--quiet`, or when `NO_UPDATE_NOTIFIER=1` is set.

## More from Tyler

Other open-source projects by [Tyler Tolbert](https://github.com/ShatteredSovereign):

- [sovereign-llm-stream-parsers](https://github.com/ShatteredSovereign/sovereign-llm-stream-parsers): SSE stream parsers for OpenAI-compatible and Anthropic APIs, with tool-call accumulation and a partial-JSON reader.
- [sovereign-pdf-extract](https://github.com/ShatteredSovereign/sovereign-pdf-extract): local-first PDF and offline OCR text extraction with deterministic review flags.
- [sovereign-repo-guardrails](https://github.com/ShatteredSovereign/sovereign-repo-guardrails): secret scan, dead exports, dependency audit and code-smell ratchets for a repository.
- [sovereign-accounting](https://github.com/ShatteredSovereign/sovereign-accounting): local-first double-entry bookkeeping CLI where agents propose, code checks, and only people sign.
- [sovereign-mcp-auditor](https://github.com/ShatteredSovereign/sovereign-mcp-auditor): MCP traffic logging, latency and error reporting per server, and pattern scanning of local MCP server source.
