# Architecture

`sovereign-ooxml-text-extract` is a zero-dependency Office Open XML (DOCX, XLSX, PPTX) text extractor and deterministic review-flag engine.

## Layers

1. **Public Library Entrypoint (`src/index.ts`)**: Exports `extractOoxml`, `extractOoxmlText`, review types, and feedback helpers.
2. **ZIP & XML Core**: `src/zip.ts`, `src/zipSafety.ts`, `src/xml.ts`, `src/namespaces.ts`, `src/formats.ts`, `src/types.ts`.
3. **Format Extractors**: `src/wordml.ts` (DOCX), `src/workbook.ts` + `src/sheet.ts` (XLSX), orchestrated by `src/extract.ts`.
4. **Deterministic Review Engine**: `src/review.ts`, `src/reviewCatalog.ts`, `src/reviewDocx.ts`, `src/reviewXlsx.ts`, `src/reviewPptx.ts`, `src/reviewTypes.ts`.
5. **CLI & Feedback Shell**: `src/feedbackBin.ts`, `src/cliMain.ts`, `src/cliArgs.ts`, `src/extractCli.ts`, `src/crossHint.ts`, `src/checkUpdate.ts`, `src/changelogParse.ts`, `src/changelogDelta.ts`, `src/changelogLoad.ts`, `src/changelogFormat.ts`, `src/whatsNewCli.ts`, `src/whatsNewState.ts`, `src/safeStatePath.ts`, `src/semver.ts`, `src/registryCheck.ts`, `src/feedback.ts`, `src/feedbackRedact.ts`, `src/feedbackCli.ts`, `src/feedbackSystem.ts`, `src/cliStarLinks.ts`, `src/updateCommand.ts`.
