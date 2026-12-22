# Roadmap

A map of what is in the tree, what is deliberately unfinished, and what is worth doing next. The package is published on npm; the latest release is `0.1.6` ([v0.1.6](https://github.com/ShatteredSovereign/sovereign-ooxml-text-extract/releases/tag/v0.1.6)).

## Architecture

`sovereign-ooxml-text-extract` is a small TypeScript library (ESM only, Node 22.12+, zero runtime dependencies) that pulls plain text from `.docx`, `.xlsx` and `.pptx`. The public surface is two functions and a handful of types, all exported from `src/index.ts`. Callers pass bytes and a format name; the library never touches the filesystem.

| Module | Role |
| --- | --- |
| `src/index.ts` | The only public entry point. |
| `src/types.ts` | Public types: format, limits, the `Extraction` result, skip reasons, and `ExtractTextOptions`. |
| `src/extract.ts` | Selects parts, applies limits, strips comments, assembles the result, and fires `onIncomplete` when the text is partial. |
| `src/formats.ts` | Which archive parts hold text, and how each part's XML becomes text. Word tracked deletions (`w:del`, `w:moveFrom`) are dropped here. |
| `src/sheet.ts` | Worksheet text: cells stay in their grid columns, skipped rows become a blank line, and padding is capped. |
| `src/output.ts` | Joins part text, tidies blank lines, and applies `maxOutputChars` without splitting a surrogate pair. |
| `src/xml.ts` | Linear element scan, entity decoding, attribute reading (double-quoted, single-quoted, or bare), comment stripping, and block extraction. |
| `src/zip.ts` | Bounds-checked ZIP reader (central directory with a local-header fallback) and size-limited inflate. Nothing is written to disk; entry names are matched exactly. |

Hostile input is treated as a normal case. Inflated size is measured from the decompressor, not trusted from the ZIP header. DTDs and entities are not processed. A 256 MiB zip bomb, XXE and billion-laughs payloads, zip-slip names and ReDoS-shaped tags are covered by tests and by the smoke suite. Extraction is synchronous and holds the archive in memory: at the 16 MiB XML budget, plan on roughly 60 MiB of heap and a blocked event loop for a few hundred milliseconds. For untrusted uploads, run it in a worker.

Default limits: 1,024 XML parts, 16 MiB of uncompressed XML, and no output-length cap unless the caller sets `maxOutputChars` (counted in UTF-16 code units).

## What is covered

- Linear XML scanning, so unclosed start tags cannot freeze the event loop.
- Attribute reading for `t='s'`, bare `t=s` and `t = "s"`, and `<w:br w:type="page"/>` splits the text on either side of a page break.
- Spreadsheet cells keep their grid columns, with padding capped so a hostile `XFD1` cannot multiply the output.
- `maxEntries` defaults to 1,024, and `extractOoxmlText` takes `onIncomplete` so a cap is never silent.
- `maxOutputChars` never splits an emoji or other astral character; a negative limit counts as zero.
- XML comments are stripped in every format. Word tracked changes read as if accepted (`w:del` and `w:moveFrom` dropped, insertions kept).
- A fresh-install smoke test against the packed package, covering real Office files and hostile archives.
- CI runs typecheck, lint, tests with a 100% coverage threshold, build and smoke on Ubuntu, macOS and Windows with Node 22 and 24.

## Known gaps (present on purpose, or still open)

These are documented in the README or were found during review.

- **Tab stop definitions are not tabs.** `<w:tab/>` in a run is a tab character; `<w:tab w:val="left" w:pos="720"/>` inside paragraph properties is ignored. That is intentional.
- **Nested or unclosed `w:del`.** A deletion whose end tag is missing, or one nested inside another `w:del`, cannot be located, so its text is read. Word does not write nested deletions; hostile files can.
- **An unterminated `<!--` removes the rest of that part.** Comment stripping is linear and does not try to recover.
- **A comment that splits an element name** (for example `<w:t<!-- -->ext>`) is simply removed, which can glue the name back together. Office does not write this.
- **`NaN` for `maxOutputChars` still means "no limit",** because the check is `typeof === "number"` followed by a comparison. Callers should pass a finite integer.
- **Slides are ordered by file name** (`slideN.xml`), not by `presentation.xml`. Sheets follow `workbook.xml` (unreleased). Hidden sheets are read.
- **Duplicate part names.** Only the first copy is read; later copies are reported as `duplicate` (done).
- **Formulas, dates and booleans.** Cached formula results are read; formulas are not evaluated. Dates appear as the stored serial, booleans as `1` or `0`.
- **Encoding.** UTF-8 and UTF-16 are decoded; UTF-32 parts are skipped as `unsupported-encoding`.
- **Not a general XML parser.** CDATA and unusual namespace prefixes are not handled.
- **A genuinely empty document is still not distinguished from a document whose text is all in unread parts** (headers, footers). Both return `text: ""` with no `emptyReason`. Inputs that cannot be read are now distinguished by `emptyReason`.

## Deferred work

Effort is a rough S / M / L for one focused branch and pull request.

1. **Distinguish "not a ZIP", "empty document" and "wrong format" on `Extraction`** (S). Done: `emptyReason` reports `not-a-zip`, `encrypted` and `no-text-parts`.
2. **Read `workbook.xml` / `presentation.xml` for order, and accept `.docm` / `.xlsm` / `.pptm` as aliases** (M). Macro-enabled containers use the same parts. Workbook sheet order: done (unreleased). Slide order from `presentation.xml` is still open. The `extract` command accepts the macro-enabled extensions; the library takes the format as an argument, so aliases do not apply there.
3. **Optional headers, footers, footnotes, endnotes, comments and alt text, off by default** (M). Useful for LLM ingestion; must stay opt-in so existing output does not change.
4. **Optional date and boolean formatting** (M). A flag to emit ISO dates and `TRUE`/`FALSE`.
5. **Avoid copying the input `Buffer`** (S). Done.
6. **Cap the central-directory walk, and skip duplicate part names** (S). Duplicates: done. The central-directory walk is already bounded: the entry count is a 16-bit field (at most 65,535), and each step advances at least 46 bytes.
7. **Bump devDependencies so `npm audit` is clean** (S). Done: vitest 5 on Node 22.12+, and CI runs `npm audit` on the full tree.
8. **Async or chunked inflate and scan** (L). Only needed on a shared event loop with untrusted uploads at the full XML budget. Until then, a worker is the right answer.
9. **Format auto-detection from `[Content_Types].xml` or the main part path** (M). The caller must pass `"docx"` today.
10. **Version bump, tag, release and npm publish**, when a release is decided.

## Suggested order

Do the small, user-visible correctness items before anything that changes the API more:

1. `emptyReason` (item 1), so empty text is diagnosable. It pairs naturally with auto-detection (item 9), but they can ship separately.
2. Workbook and presentation order, and macro-enabled aliases (item 2).
3. Duplicate-part and central-directory bounds (item 6), then the `Buffer` copy (item 5).
4. Opt-in headers, footers, comments, and date/boolean formatting (items 3 and 4) once the default output is stable.

CI should stay green on Ubuntu, macOS and Windows with Node 22 and 24 before any release step.
