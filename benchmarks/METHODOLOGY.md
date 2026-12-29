# Evaluation Methodology

This document defines the scoring equations, non-blended gate discipline, oracle protocols, deterministic fixture regeneration rules, and performance/UX rubrics indexed by [catalog.json](catalog.json).

For the hub overview and quickstart commands, see [README.md](README.md) ([简体中文](README.zh-CN.md)).

---

## 1. Non-Blended Gate Discipline

All tracks inherit the strict acceptance discipline documented in [ACCEPTANCE.md](../tests/fidelity-corpus/ACCEPTANCE.md) and [wps-ofd-evaluation-spec.md](../docs/testing/wps-ofd-evaluation-spec.md):

1. **No blended overall score.** Do not collapse heterogeneous dimensions (e.g., missing text vs. 2 px alignment drift vs. runtime speed) into one weighted average.
2. **Strict priority ordering.** A gain at a lower-priority gate never offsets a regression at a higher-priority gate.
3. **Fixed denominators.** Every run reports exact counts against frozen manifests and SHA-256 hashes. Deleting failing cases or changing thresholds without versioning a new corpus revision is prohibited.
4. **Four explicit statuses.** Every `(case, gate)` cell is recorded as `PASS`, `FAIL`, `UNVERIFIED`, or `N/A`. Missing tools or missing oracles are always `UNVERIFIED` — never `PASS` and never treated as zero error.

---

## 2. DOCX Word-Oracle Fidelity (`L0–L4`)

Reference docs: [eval.md](../eval.md), [ACCEPTANCE.md](../tests/fidelity-corpus/ACCEPTANCE.md), [BASELINE.md](../tests/fidelity-corpus/BASELINE.md), [word-oracle.json](../tests/fidelity-corpus/word-oracle.json) (40 frozen cases, rev `2026-12-09`).

### Layered Measurement Model

| Layer | Subject | Primary Oracle | Primary Failure Class |
| :--- | :--- | :--- | :--- |
| **L0** | Semantic model (`DocModel` vs. OOXML) | OOXML spec & structural tests | Parse/model drops, tables, fields, revisions |
| **L1** | Geometry (page count, page size, paragraph `(page, x, y)`) | Microsoft Word 16.0 COM | Pagination drift, page splits, margins, spacing |
| **L2** | Line layout (lines/paragraph, line breaks, table row heights) | Microsoft Word 16.0 COM | Wrapping rules, font metrics, tabs/numbering |
| **L3** | Rasterized pixels | Word PDF / LibreOffice PDF (cross-check) | Borders, fills, images, underlines |
| **L4** | Interactive anchors (selection rects, comments, search) | Derived from L1 coordinates | Anchor drift |

### Priority Gates & Equations

Conflict order is fixed: **Content & Bounds → Exact Page Count → Vertical Alignment → Engineering & Regression**.

For each case $i$ with $N_i$ Word oracle anchor paragraphs and $M_i$ paired anchors:

- **Paragraph Count Delta:** $\Delta P_i = P_{\text{viewer}, i} - P_{\text{word}, i}$ (threshold: `0`).
- **Page Count Delta:** $\Delta \text{pages}_i = \text{pages}_{\text{viewer}, i} - \text{pages}_{\text{word}, i}$ (threshold: `0`).
- **Pairing Coverage:** $\text{coverage}_i = \frac{M_i}{N_i}$ (acceptance floor: `≥ 90%`).
- **Page Hit Ratio:** $\text{pageHit}_i = \frac{|\{k \in M_i : \text{page}_{\text{viewer}}(k) = \text{page}_{\text{word}}(k)\}|}{M_i}$ (threshold: `≥ 0.98`).
- **Same-Page Vertical Drift:** $\text{dy}_k = |y_{\text{viewer}}(k) - y_{\text{word}}(k)|$ in CSS px on matched same-page anchors:
  - `dy P95 ≤ 2 px`
  - `dy max ≤ 8 px`
- **Horizontal Drift:** `dx P95 ≤ 4 px`.

Cross-page mismatches must **not** be mixed into same-page `dy` distributions or omitted from reports.

---

## 3. Agentic Editing Benchmarks (`v1` & `v2`)

### 3.1 v1: `C × M × P`

Evaluator: [evaluate-editing-benchmark.mjs](../scripts/ci/evaluate-editing-benchmark.mjs) | Corpus: [manifest.json](../tests/editing-benchmark-corpus/manifest.json) (4 synthetic + 10 fault-injected `F01–F10` + 22 referenced), [capabilities.json](../tests/editing-benchmark-corpus/capabilities.json) (29 items), [tasks.json](../tests/editing-benchmark-corpus/tasks.json) (36 tasks).

- **Capability Coverage ($C$):** Weighted probe score across categories `C1` (20), `C2` (50), `C3` (18), `C4` (12). Each item scores `0`, `0.5`, or `1.0`.
- **Task Completion ($M$):**
  $$M = \frac{100}{T} \sum_{t=1}^{T} m_t$$
  where $T = 36$ tasks and $m_t \in [0, 1]$.
- **Precision ($P$):** Mean of available precision components:
  $$P = \text{mean}\left(\frac{100}{T} \sum_{t=1}^{T} p_t,\ \text{faultRecallPct},\ \text{blastRadiusPct}\right)$$
  where:
  - $\text{blastRadiusPct} = 100 \times \frac{\text{preservedUntouchedParts}}{\text{checkedUntouchedParts}}$ (SHA-256 byte identity for untouched ZIP entries / signed OFD parts).
  - $\text{faultRecallPct}$ evaluates recall across fault-injected fixtures `F01–F10` with **0** false positives allowed on clean fixtures.

**v1 GO Gates:**

| Metric / Guard | Threshold |
| :--- | :--- |
| `C` (Coverage) | `≥ 92%` |
| `M` (Completion) | `≥ 95%` |
| `P` (Precision) | `≥ 98%` |
| Blast-radius untouched SHA-256 | `100%` |
| Fault recall (`F01–F10`) | `≥ 95%` (with `cleanFalsePositives == 0`) |
| OFD seal tamper blocked | `100%` |
| MS Office 16.0 COM repair dialogs | `0` |
| Security guards (traversal, origin, read-only) | All `true` |

### 3.2 v2: `C2 × M2 × P2`

Evaluator: [evaluate-editing-benchmark-v2.mjs](../scripts/ci/evaluate-editing-benchmark-v2.mjs) | Corpus: [manifest.json](../tests/editing-benchmark-corpus-v2/manifest.json) (4 synthetic + 3 referenced), [capabilities.json](../tests/editing-benchmark-corpus-v2/capabilities.json) (16 items), [tasks.json](../tests/editing-benchmark-corpus-v2/tasks.json) (24 tasks).

- **Capability Coverage ($C_2$):** Weighted probe score across four equal categories (`25` each): `V2.A` (Read-Write Isomorphism & Dual Coordinates), `V2.V` (Out-of-Band Multimodal & Native Content Blocks), `V2.AV` (Video & Audio Lifecycle & Timeline), and `V2.S` (4-Class Embedded Script & Macro Governance).
- **Task Completion ($M_2$):**
  $$M_2 = \frac{100}{T_2} \sum_{t=1}^{T_2} m_t, \quad T_2 = 24$$
- **Precision ($P_2$):** Mean of available v2 precision components:
  $$P_2 = \text{mean}\left(\text{taskPrecisionPct},\ \text{blastRadiusPct},\ \text{vbaPassthroughPct},\ \text{nativeMultimodalPct}\right)$$
  where:
  - `nativeMultimodalPct`: 100% of preview/media outputs use native `{ type: "image" | "audio" }` MCP blocks with zero inline text base64 exceeding `4096` chars.
  - `vbaPassthroughPct`: 100% SHA-256 preservation of `xl/vbaProject.bin` when scripts are not stripped.
  - `zeroEvalVerified`: static dist scan across `@arcships/office-agent` and all 5 format agent entry points confirms zero dynamic `eval` / `Function` usage in the declarative batch DSL.

**v2 GO Gates:**

| Metric / Guard | Threshold |
| :--- | :--- |
| `C2` | `≥ 95%` |
| `M2` | `≥ 95%` |
| `P2` | `≥ 98%` |
| Blast-radius untouched SHA-256 | `100%` |
| VBA pass-through SHA-256 | `100%` |
| Native multimodal compliance | `100%` |
| `zeroEvalVerified` | `true` |
| MS Office 16.0 COM repair dialogs | `0` |

---

## 4. WPS, Legacy Office & GB/T 33190 OFD Ladder (`G0–G5`)

Spec: [wps-ofd-evaluation-spec.md](../docs/testing/wps-ofd-evaluation-spec.md) | Corpus: [manifest.json](../tests/wps-ofd-corpus/manifest.json) (34 binaries + 34 structured oracles: 22 positive, 8 disguised extensions, 4 negative security boundaries, seed `20261226`).

Evaluators: [verify-wps-ofd-corpus.mjs](../scripts/fixtures/verify-wps-ofd-corpus.mjs) (structural/digest) and [evaluate-wps-ofd-corpus.mjs](../scripts/ci/evaluate-wps-ofd-corpus.mjs) (headless `G0–G5`).

Strict priority ladder (a failure at gate $k$ fails the sample overall):

$$\text{G0} \rightarrow \text{G1} \rightarrow \text{G2} \rightarrow \text{G3} \rightarrow \text{G4} \rightarrow \text{G5}$$

| Gate | Focus | Hard Threshold |
| :--- | :--- | :--- |
| **G0** | Container sniffing & safety | `34/34` `{ family, format }` detection; all 8 disguised files routed by container magic; all 4 negatives emit exact typed error codes (`WPS_CLOUD_POINTER`, `PASSWORD_REQUIRED`, `CORRUPT_CFB`, `IWORK_PREVIEW_PDF_MISSING`); sniff ≤ `200 ms`; malicious FAT loop exits ≤ `50 ms`. |
| **G1** | Content & asset completeness | `100%` text recall & reading order across 30 positive/disguised samples; `100%` `=DISPIMG` & OFD `ImageObject`/`Seal.esl` binding; `0` script execution / `0` external network calls. |
| **G2** | Layout geometry & formulas | `.ofd`: page Δ `0`, size Δ `0.0 mm`, box Δ P95 ≤ `1.0 CSS px`; Excel/ET/HTML/2003-XML/ODS formulas `100%` exact; PPT/DPS/ODP shape IoU ≥ `0.85`; zero `oscillating` pagination. |
| **G3** | Human editing & L1 Agent | Valid `OfficeEditableSession` metadata, compliant `OfficeObjectReference`, `0` full reloads on review proposal diff, `100%` rollback on reject, mixed Undo/Redo. |
| **G4** | Standard export & signed round-trip | Valid `PK\x03\x04` OOXML re-opening cleanly in an isolated runtime; OFD incremental annotations leave `OFD.xml`, `Document.xml`, `Pages/**`, `Signs/**` SHA-256 `100%` unchanged; `exportOfdAsPdf()` yields valid `%PDF-` openable by PDFium. |
| **G5** | Engineering purity & CI | Purity, stylelint, public-API, and attribution checks exit `0`; zero new lockfile deps; zero Worker / `console.error` / `pageerror` leaks. |

---

## 5. Deterministic Fixture Regeneration

To ensure cross-platform reproducibility and minimal binary diffs:

- **Editing v1:** [generate-editing-benchmark-corpus.mjs](../scripts/fixtures/generate-editing-benchmark-corpus.mjs) generates the 4 synthetic fixtures and 10 fault-injected fixtures (`F01–F10`).
- **Editing v2:** [generate-editing-benchmark-corpus-v2.mjs](../scripts/fixtures/generate-editing-benchmark-corpus-v2.mjs) pins `fixedZipTimestamp: "2026-01-01T00:00:00.000Z"` so ZIP headers and SHA-256 digests are reproducible across machines and dates.
- **WPS/OFD:** [generate-wps-ofd-corpus.py](../scripts/fixtures/generate-wps-ofd-corpus.py) uses fixed `seed: 20261226` and emits both binary fixtures and structured ground-truth JSON oracles.
- **Core fixtures:** [verify-fixtures.mjs](../scripts/ci/verify-fixtures.mjs) checks all 38 entries and SHA-256 digests in [test-data/manifest.json](../test-data/manifest.json) against [corpus-coverage.json](../test-data/corpus-coverage.json).

---

## 6. Windows Microsoft Office 16.0 COM Oracle Protocol

Script: [verify-office-com-roundtrip.ps1](../scripts/ci/verify-office-com-roundtrip.ps1).

1. **Snapshot PIDs** of existing `WINWORD`, `EXCEL`, and `POWERPNT` processes before launch.
2. **Open read-only with alerts disabled** inside real Microsoft Office 16.0 COM under a bounded timeout (`-TimeoutSeconds`, default `120` s).
3. **Recalculate Excel formulas** (`FullRebuild`) and record exact cell values, formulas, and `CVErr` error flags (compare numeric `value` + `formula`, not narrow-column `"#######"` display strings).
4. **Record structured JSON** (`openOk`, exact COM error strings, metadata) and exit `0` so the calling Node harness scores failures explicitly.
5. **Release COM objects and clean up** only newly spawned Office PIDs so zero orphaned processes remain.

Macro-enabled files (`.xlsm`, `.docm`, `.pptm`) are mapped to `xlsx`, `docx`, and `pptx` for the PowerShell dispatcher while keeping their original file extensions on disk.

---

## 7. Performance & Memory Budget Rules

Docs: [performance-baseline.md](../docs/testing/performance-baseline.md) | Baselines: [performance-baseline.json](../tests/blackbox/performance-baseline.json) (macOS arm64), [performance-baseline-linux-x64.json](../tests/blackbox/performance-baseline-linux-x64.json) (Linux x64).

- **Fixed environment:** Production preview build (`pnpm build` + `preview`, never dev server), Chromium `149.0.7827.55`, viewport `1440×900`, `deviceScaleFactor: 1`, locale `zh-CN`, timezone `Asia/Shanghai`.
- **Sampling protocol:** 3 consecutive rounds in fresh browser contexts, 10-second vertical + horizontal scroll window on `large-grid.xlsx`, 11 SHA-256-pinned XLSX/PDF fixtures.
- **Approved budget thresholds:**
  - `maxRegressionPercent: 10` (each metric must stay within `110%` of its approved median).
  - `maxRegressionAbsoluteMs: 10` (scheduling jitter floor for non-zero millisecond metrics; zero baselines such as long tasks must remain `0`).
  - `cssRelativeBudgetFloorBytes: 500000` (CSS growth below 500 KB absolute does not fail relative percentage checks).
  - **PDF independence:** `pdfBaseline` is gated independently from bundle sizes; `largePageCount` uses a `min` floor (≥ 200 pages).
  - **Leak guards:** Returning to `/` and waiting 2 seconds must return active Workers and Object URLs to `0` with bounded live DOM/listener growth.

Supporting microbenchmarks and probes: [docx-edit-history.mjs](../scripts/bench/docx-edit-history.mjs), [memory-probe.mjs](../scripts/ci/memory-probe.mjs), and PPTX playback acceptance rules in [pptx-playback-compatibility-and-acceptance.md](../docs/pptx-playback-compatibility-and-acceptance.md).

---

## 8. UX Graphical Verification Rubric (`Ch01–Ch11`)

Plan: [full-ux-graphical-verification-plan.md](../docs/testing/full-ux-graphical-verification-plan.md).

Covers 9 public packages, 26 demo routes (testing both Bare and `?demo=1` modes where applicable), `apps/pptx-playback-lab`, and 68 fixtures across 11 long-journey chapters (`Ch01–Ch11`):

- **No shallow smoke hops:** Each chapter executes a continuous 1–3+ minute workflow with smoothed pointer motion (`steps: 12..30`), progressive wheel scrolling, character-by-character CJK/Latin typing, and `600–1500 ms` visual holds.
- **Non-invasive visual overlay:** Recording contexts inject a `pointer-events: none` cursor/ripple/drag trail layer without altering DOM layout or hit testing.
- **Evidence bundle:** Every chapter produces an `.mp4` video, step screenshots, FFmpeg contact sheets, and `console.json` / `page-errors.json` / `network.json` / `timeline.json` telemetry. Defects are judged by inspecting actual rendered frames and telemetry, not exit codes alone.
