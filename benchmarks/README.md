# Agentic Office UI — Open-Source Benchmark Hub

[English](README.md) | [简体中文](README.zh-CN.md)

A reproducible, non-sensitive, Apache-2.0 benchmark suite for evaluating **document rendering fidelity**, **agentic editing & multimodal tool calling**, **legacy/WPS/OFD compatibility**, **UI parity & accessibility**, and **browser performance budgets** across DOCX, XLSX/XLSM, PPTX, OFD, PDF, and legacy/ODF/iWork formats.

All benchmark tracks reference frozen corpora **in-place** (zero copied binaries) and pair machine-readable manifests with deterministic verification CLIs so third-party engines, renderers, and AI agent harnesses can adopt the exact same evaluation protocol and compare results apples-to-apples.

- **Catalog:** [catalog.json](catalog.json) (`schemaVersion: "1.0.0"`, `releaseLine: "1.0.0-rc.1"`)
- **Tool & RPC Schema:** [schemas/office-agent-tools.schema.json](schemas/office-agent-tools.schema.json) (`schemaVersion: "2.0.0"`, MCP `2025-03-26`)
- **Evaluation Methodology:** [METHODOLOGY.md](METHODOLOGY.md)
- **Unified Runner:** [run.mjs](run.mjs)
- **Schema Exporter:** [scripts/export-agent-tool-schema.mjs](scripts/export-agent-tool-schema.mjs)
- **License:** [Apache-2.0](../LICENSE) (`containsSensitiveData: false`)

---

## Evaluation Matrix (7 Tracks + UX Rubric)

| Track ID | Scope & Oracle | Frozen Assets | Key Thresholds / Gates | Runner Suite(s) |
| :--- | :--- | :--- | :--- | :--- |
| `docx-fidelity` | DOCX layout vs. Microsoft Word 16.0 COM ([word-oracle.json](../tests/fidelity-corpus/word-oracle.json), [eval.md](../eval.md), [ACCEPTANCE.md](../tests/fidelity-corpus/ACCEPTANCE.md), [BASELINE.md](../tests/fidelity-corpus/BASELINE.md)) | 40 cases (rev `2026-12-09`) | Page Δ = `0`, paragraph Δ = `0`, page-hit ≥ `98%`, `dy` P95 ≤ `2 px`, max ≤ `8 px`, `dx` P95 ≤ `4 px` | `fidelity` |
| `editing-v1` | Agentic editing v1 `C×M×P` ([manifest](../tests/editing-benchmark-corpus/manifest.json), [capabilities](../tests/editing-benchmark-corpus/capabilities.json), [tasks](../tests/editing-benchmark-corpus/tasks.json)) | 4 synthetic + 10 fault-injected (F01–F10) + 22 referenced, 29 caps, 36 tasks | `C ≥ 92%`, `M ≥ 95%`, `P ≥ 98%`, blast-radius `100%`, fault recall ≥ `95%`, `0` COM repair dialogs | `editing-v1`, `editing-browser-v1` |
| `editing-v2` | Multimodal, canonical-handle, AV & script governance `C2×M2×P2` ([manifest](../tests/editing-benchmark-corpus-v2/manifest.json), [capabilities](../tests/editing-benchmark-corpus-v2/capabilities.json), [tasks](../tests/editing-benchmark-corpus-v2/tasks.json)) | 4 synthetic + 3 referenced, 16 caps, 24 tasks (`fixedZipTimestamp: 2026-01-01T00:00:00.000Z`) | `C2 ≥ 95%`, `M2 ≥ 95%`, `P2 ≥ 98%`, VBA pass-through `100%`, native multimodal `100%`, `zeroEvalVerified: true` | `editing-v2`, `editing-browser-v2` |
| `wps-ofd` | WPS, legacy Office, RTF/ERP/MHTML, ODF, iWork & GB/T 33190 `.ofd` ([manifest](../tests/wps-ofd-corpus/manifest.json), [spec](../docs/testing/wps-ofd-evaluation-spec.md)) | 34 files + 34 oracles (22 positive, 8 disguised, 4 negative, seed `20261226`) | Non-blended `G0–G5`: detection `34/34`, text recall `100%`, sniff ≤ `200 ms`, FAT loop ≤ `50 ms`, OFD box P95 ≤ `1.0 px` | `wps-ofd`, `wps-ofd-verify` |
| `core-fixtures` | Core multi-format fixture integrity ([manifest](../test-data/manifest.json), [coverage](../test-data/corpus-coverage.json), [docs](../docs/fixture-corpus.md)) | 38 baseline fixtures, 30 coverage rows | SHA-256 digest & feature traceability pass | `fixtures` |
| `ui-parity-a11y` | Visual parity, route parity, icons, stylelint & WCAG a11y ([pixel-parity](../scripts/ci/pixel-parity.mjs), [route-parity](../scripts/ci/route-parity.mjs), [a11y-check](../scripts/ci/a11y-check.mjs)) | `tests/visual/` (899 files), `tests/baseline/` (542 files) | Zero unintended pixel/route regressions & zero axe-core violations | `a11y`, `ui-parity`, `ui-parity-routes` |
| `performance-playback` | Chromium 149 performance budgets & PPTX playback ([win baseline](../tests/blackbox/performance-baseline.json), [linux baseline](../tests/blackbox/performance-baseline-linux-x64.json), [perf doc](../docs/testing/performance-baseline.md), [playback doc](../docs/pptx-playback-compatibility-and-acceptance.md)) | 11 fixtures, 3 rounds × 10 s scroll | Max regression ≤ `10%` (min `10 ms`), CSS floor `500,000` bytes, zero retained Worker/URL leaks | `performance` |
| `ux-graphical-verification` | Human-like long-journey graphical rubric ([plan](../docs/testing/full-ux-graphical-verification-plan.md)) | 11 chapters (Ch01–Ch11), 68 fixtures, 26 demo routes + 1 lab app | Recorded video, contact sheets & telemetry across Bare and `?demo=1` modes | Manual rubric |

---

## Quickstart

All commands run from the repository root with zero extra dependencies for the CLI and schema exporter:

```powershell
# List all registered tracks (human table or raw catalog JSON)
node benchmarks/run.mjs --list
node benchmarks/run.mjs --list --json

# Verify catalog paths, JSON manifests, Markdown links, and schema parity
node benchmarks/run.mjs --check-integrity

# Regenerate or verify the live @arcships/office-agent tool & RPC schema
node benchmarks/scripts/export-agent-tool-schema.mjs
node benchmarks/scripts/export-agent-tool-schema.mjs --check

# Run individual benchmark suites (forward extra flags after --)
node benchmarks/run.mjs --suite wps-ofd-verify
node benchmarks/run.mjs --suite fixtures
node benchmarks/run.mjs --suite editing-v1 -- --mode baseline
node benchmarks/run.mjs --suite editing-v2 -- --mode gate --office-com
node benchmarks/run.mjs --suite fidelity
node benchmarks/run.mjs --suite performance
node benchmarks/run.mjs --suite a11y
node benchmarks/run.mjs --suite ui-parity
```

Windows PowerShell 5.1 note: chain commands with `;` rather than `&&`.

---

## Machine-Readable Artifacts

- **[benchmarks/catalog.json](catalog.json)** — Canonical registry of all 7 evaluation tracks + `ux-graphical-verification`, exact corpus counts, thresholds, manifest paths, and suite dispatch IDs.
- **[benchmarks/schemas/office-agent-tools.schema.json](schemas/office-agent-tools.schema.json)** — Deterministic export from compiled workspace `dist/` bundles containing:
  - **42** JSON-RPC methods (`OFFICE_AGENT_RPC_METHODS`) mapped to categories and built-in MCP tool names.
  - **27** built-in MCP tools (`office_*`) returned directly by `createMcpHandler(bridge, { includeBuiltInTools: true }).listTools()`.
  - **91** format-specific agent tools (`docx`: 23, `xlsx`: 21, `pptx`: 22, `ofd`: 10, `pdf`: 15) with exact JSON Schema `parameters`.
  - **21** error code entries (**20** distinct numeric codes across `JSON_RPC_ERROR_CODES` and `OFFICE_AGENT_RPC_ERROR_CODES`).
  - Canonical handle regex grammar, Draft 2020-12 `DualCoordinates` schema, and multimodal out-of-band contract (`maxInlineTextBase64Chars: 4096`).

---

## Adopting These Benchmarks in Third-Party Engines

1. **Pin the exact denominator.** Read the frozen manifests (`word-oracle.json`, `editing-benchmark-corpus/manifest.json`, `editing-benchmark-corpus-v2/manifest.json`, `wps-ofd-corpus/manifest.json`) and verify SHA-256 digests before scoring. Never drop failing cases or move the denominator.
2. **Preserve non-blended gates.** Report every track and gate (`L0–L4`, `G0–G5`, `C/M/P`, `C2/M2/P2`) separately. A lower-priority optimization must never mask a higher-priority regression. See [METHODOLOGY.md](METHODOLOGY.md) for the exact equations.
3. **Reuse the tool & handle contract.** Align external MCP or agent runtimes against [schemas/office-agent-tools.schema.json](schemas/office-agent-tools.schema.json) so canonical handles (`docx:n3`, `xlsx:Summary!B2:B5`, `pptx:s0:el3`, `ofd:p0:obj3`, `pdf:p0:annot2`), dual coordinates, and native multimodal blocks compare directly.
4. **Separate self-checks from authoritative oracles.** Record Word/Excel/PowerPoint 16.0 COM builds, Chromium version, viewport (`1440×900`, DSF `1`), locale (`zh-CN`), and font sets alongside every published run.

---

## License & Data Governance

- All scripts, schemas, manifests, and synthetic/reference fixtures referenced here are released under the [Apache License 2.0](../LICENSE).
- `containsSensitiveData: false` — zero customer documents, credentials, or personal data are included in these benchmark corpora.
