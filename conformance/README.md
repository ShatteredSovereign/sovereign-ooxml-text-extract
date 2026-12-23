# Conformance Suite

Versioned, cross-language JSON conformance vectors for `sovereign-ooxml-text-extract`.

Each case commits a tiny, deterministic, zero-timestamp binary input (`.docx`, `.xlsx`, or `.pptx`) alongside its canonical `expected.json` output so any implementation in TypeScript, Python, Rust, or Go can validate parity directly without JS tooling.

## Layout

- `manifest.json`: suite metadata (`conformanceVersion: "1.0"`) and ordered list of cases (`happy`, `edge`, `hostile`) with `format` and optional `options`.
- `cases/<id>/input.<ext>`: deterministic synthetic OOXML (or malformed) binary fixture.
- `cases/<id>/expected.json`: canonical expected `Extraction` JSON output.

## Canonical JSON Rules

- UTF-8 encoded, 2-space indentation, trailing newline.
- No wall-clock timestamps, random IDs, or machine-specific paths.
- Omit `undefined` optional fields rather than serializing `null`.
