# Examples

These examples import the built package from `../dist/index.js`, so they run from a checkout without installing anything else. They are not part of the npm package.

```sh
npm ci
npm run build
node examples/extract-text.mjs
```

- [`extract-text.mjs`](extract-text.mjs) extracts plain text from the sample `.docx`, `.xlsx` and `.pptx` files in `test/fixtures/`, or from files you pass on the command line, and prints the diagnostics and review tier.
