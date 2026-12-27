# Contributing

## Setup

```sh
npm install
npm run verify
```

Working on this repository needs Node.js 22.22.2 or newer on the 22 line, or 24.15 or newer on the 24 line, because `eslint-plugin-jsdoc` 65 requires it (`^22.22.2 || >=24.15.0`; ESLint 10 alone needs 22.13). Node 23 and 24.0 to 24.14 are not supported for development. The published package has no runtime dependencies and depends on neither tool, so it still supports Node 22.12 (`engines.node`).

`verify` runs typecheck, lint (zero warnings allowed), tests with a 100% coverage threshold, and the build. All four must pass before a change is merged. CI runs the same steps, plus the smoke test, on Ubuntu, macOS and Windows with Node 22 and 24.

## CI platforms

Ubuntu and Windows are the required CI platforms: a pull request can merge only when `verify` passes on both, with Node 22 and 24. The macOS jobs run in the same matrix but are optional. GitHub's macOS runners often sit in a queue for a long time, so a pending or slow macOS job does not block a merge. A macOS failure is still looked at and fixed; it is not ignored. If macOS runs keep queueing, they can move to a scheduled run instead of every pull request.

## Module layout

| File | Responsibility |
| --- | --- |
| `src/index.ts` | The only public entry point. |
| `src/feedback.ts` | Redaction, report building and the pre-filled issue link. Pure; no network. Its field ids must match `.github/ISSUE_TEMPLATE/*.yml` (a test checks this). |
| `src/feedbackCli.ts`, `src/feedbackSystem.ts`, `src/feedbackBin.ts` | The `feedback` command: flags and questions, then browser, `gh` and terminal glue. `feedbackBin.ts` is only the entry point. |
| `src/cliMain.ts` | Dispatches the executable's commands: `extract`, `feedback`, `check-update`, `whats-new`, `update`, help and version. `check-update` is offline and handled by `checkUpdate.ts`. `update` is the only command that calls `fetch`, through `registryCheck.ts`. `feedbackBin.ts` calls `cliMain`. |
| `src/cliArgs.ts`, `src/extractCli.ts` | The `extract` command: argument parsing, then a size-bounded file read, extraction and output. |
| `src/checkUpdate.ts`, `src/changelogParse.ts`, `src/changelogDelta.ts`, `src/changelogLoad.ts`, `src/changelogFormat.ts`, `src/semver.ts` | Offline `check-update`: parse local CHANGELOG.md or a user-specified file and print a grouped multi-version delta. |
| `src/whatsNewCli.ts`, `src/whatsNewState.ts`, `src/safeStatePath.ts` | Dismissible `whats-new` notes and fail-closed state-path checks. |
| `src/registryCheck.ts`, `src/updateCommand.ts` | Opt-in `update`: the only command that queries the npm registry. |
| `src/types.ts` | Public types: `OoxmlFormat`, `ExtractOptions`, `ExtractTextOptions`, `Extraction`, `SkippedEntry`, `EntrySkipReason`. |
| `src/extract.ts` | `extractOoxml` and `extractOoxmlText`: selects parts, applies limits, assembles the result. |
| `src/formats.ts` | Per-format knowledge: which archive parts hold text, and how each part's XML becomes text. |
| `src/sheet.ts` | Worksheet text: cells in their grid columns, skipped rows, and the cap on padding. Internal. |
| `src/workbook.ts` | Workbook sheet order: `xl/workbook.xml` sheet entries resolved through `xl/_rels/workbook.xml.rels`. Internal. |
| `src/xml.ts` | Regex-based helpers for Office XML: entity decoding, attribute reading, paragraph tokens, block extraction. Internal. |
| `src/zip.ts` | Bounds-checked ZIP reader (central directory with local-header fallback) and size-limited inflate. Internal. |
| `src/zipSafety.ts` | Fail-closed checks for unsafe ZIP entry names and non-regular Unix file modes. Internal. |
| `src/output.ts` | Joining part text, tidying blank lines and applying the output limit without splitting a surrogate pair. Internal. |

Tests are in `test/`. `test/helpers/zip.ts` builds archives in memory, so most tests need no binary files. `test/fixtures/` holds small files written by real Office libraries; regenerate them with `python3 test/fixtures/generate.py` (needs python-docx, openpyxl and python-pptx). Fixture content is synthetic.

## Standards

- **Pure modules.** No I/O, globals or module-level mutable state. The public API takes bytes and returns data.
- **Strict types.** TypeScript `strict` plus extra flags (see `tsconfig.json`). No `any`, explicit return types, `import type` for types. Type assertions need a comment explaining the invariant that makes them safe.
- **Documentation.** Every exported symbol has a TSDoc description (enforced by lint). Comments explain contracts and rationale, not history. No ticket IDs or dates in comments.
- **No silent failures.** Anything skipped for a reason must be observable (see `skippedEntries`). Every `catch` states why it is safe.
- **Complexity.** ESLint caps cyclomatic complexity at 12 and function length at 60 lines.
- **Tests.** Every behaviour change comes with a test that fails on the old code. Cover each limit, each skip reason and each malformed-input path. Coverage must stay at 100% for lines, functions, branches and statements. Assert on output, not on internal calls.
- **Mechanical changes** (moves, renames, refactors) must not change any test expectation. Keep them separate from behaviour changes.
- **Formatting.** See `.editorconfig`: 2 spaces, LF, UTF-8, final newline.

## Adding a format or part type

1. Teach `classifyPart` in `src/formats.ts` which part names hold text, and give each a `toText` function.
2. Add the format to `OoxmlFormat` in `src/types.ts` and to the `FORMATS` list in `src/extract.ts`.
3. Add tests in a new `test/<format>.test.ts`, plus a fixture generated with a real library if one exists.
4. Document the output in the README table and in `CHANGELOG.md`.

## Dependency updates

Dependabot (`.github/dependabot.yml`) opens weekly pull requests for npm development dependencies, grouped into one, and for GitHub Actions. CI checks them like any other change; nothing merges automatically. It skips major versions of `typescript` (typescript-eslint has to support a TypeScript major first) and `@types/node` (the types follow Node 22, the oldest supported version). Those move by hand, in a pull request of their own.

## Test-runner versions

vitest 5 needs Node 22.12 or later and takes `vite` as a peer dependency. `vite` is listed as a direct development dependency (`^8.4.1`), so the version the suite runs on is chosen here rather than by vitest; a Vite major moves in its own tested pull request.
