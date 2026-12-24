# Benchmarks

Reproducible throughput, memory, and hostile-input benchmarks live in `scripts/benchmark.mjs` with full results in `docs/benchmarks/2026-12-21-ooxml-benchmark/report.md`.

## Measured Throughput (Node v24.24.0, 8-core Xeon)

- **DOCX:** small 0.43 ms p50 (2,223.8 docs/s), medium 17.33 ms p50 (53.3 docs/s), large 133.31 ms p50 (59.6 MiB/s XML).
- **XLSX:** small 0.57 ms p50 (1,564.0 docs/s), medium 29.23 ms p50 (33.0 docs/s), large 244.51 ms p50 (36.9 MiB/s XML).
- **PPTX:** small 0.48 ms p50 (1,609.4 docs/s), medium 22.52 ms p50 (40.0 docs/s), large 179.52 ms p50 (44.0 MiB/s XML).

Reproduce with `npm ci && npm run build && npm run benchmark`.
