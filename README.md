<div align="center">

<img src="docs/assets/banner-agent-collaboration.png" alt="Agentic Office UI — make Office documents visible to people and addressable by agents" width="100%">

<br/>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/hex-prism-app-icon-dark.svg">
  <img src="docs/assets/brand/hex-prism-app-icon-light.svg" alt="Agentic Office UI — Hex Prism logo" width="76" height="76">
</picture>

# Agentic Office UI

**Vue 3 components for human–agent collaboration on Office documents.**

See the document. Point to the right thing. Give the agent a reference it can actually resolve.

English · [简体中文](README.zh-CN.md)

[![npm stable](https://img.shields.io/npm/v/@arcships/vue-docx?label=npm%20stable&color=cb3837)](https://www.npmjs.com/org/arcships)
[![CI](https://github.com/arcships/agentic-office-ui/actions/workflows/ci.yml/badge.svg)](https://github.com/arcships/agentic-office-ui/actions/workflows/ci.yml)
[![Release](https://github.com/arcships/agentic-office-ui/actions/workflows/release.yml/badge.svg)](https://github.com/arcships/agentic-office-ui/actions/workflows/release.yml)
[![Vue](https://img.shields.io/badge/Vue-%3E%3D3.2.25%20%3C4-42b883)](https://vuejs.org/)
[![License](https://img.shields.io/badge/license-Apache--2.0-blue)](LICENSE)
[![GitHub stars](https://img.shields.io/github/stars/arcships/agentic-office-ui?style=flat)](https://github.com/arcships/agentic-office-ui/stargazers)

[Get started](docs/guide/getting-started.md) · [Reference selection](docs/guide/reference-selection.md) · [Benchmarks](benchmarks/README.md) · [Components](docs/components/README.md) · [API](docs/api/README.md) · [All docs](docs/INDEX.md)

</div>

Agentic Office UI is an open-source Vue 3 component library for viewing and editing **DOCX, XLSX, PPTX, PDF, and OFD** files in the browser, and converting visual selections into structured, resolvable Office references.

It provides a layered architecture between people and agents: core Vue surfaces deliver high-fidelity rendering, editing Chrome, and visual reference selection; the optional `@arcships/office-agent` runtime adds headless multimodal sessions, screenshot capture, Proposal diff review, and JSON-RPC/MCP orchestration; your host application connects its own conversation UI, LLM provider, and storage workflow.

> **Release status (`v0.11.0`):** All twelve public packages share the `0.11.0` release line. This release ships five-format viewing and editing (DOCX, XLSX, PPTX, PDF, OFD) with 51-format magic-first routing, visual reference selection, Design System v2 with single-track Kubai Icons, and the optional `@arcships/office-agent` multimodal runtime—bringing unified screenshot capture (`office/capturePreview` with dual coordinates and Set-of-Mark annotations), Proposal diff review (`review` / `immediate` modes), and six browser transports.

## Why this exists

Agents usually edit Office files through code. People, however, think in paragraphs, cells, charts, slide objects, and visible regions.

That creates two recurring failures:

1. A person cannot see enough of the file while the agent is working to verify what is being changed.
2. Language such as “the table in the lower-right corner of page two” is intuitive for a person but unreliable as an execution target.

Agentic Office UI closes that gap:

```mermaid
flowchart LR
  A["Preview the Office file"] --> B["Select text, cells, objects, or a region"]
  B --> C["Emit a precise Office reference"]
  C --> D["Host sends the instruction and reference to an agent"]
  D --> E["Review proposals or reload and resolve the reference again"]
  E --> B
```

The reference says **what the user means**. Natural language says **what the user wants done**.

## What the library gives you

- **Five-format Office Surfaces** — browser-based viewers, editors, and embeddable rendering surfaces for DOCX, XLSX, PPTX, PDF, and OFD.
- **Precise references** — document revision, semantic locator, content evidence, normalized geometry, and reliability metadata without dumping raw DOM state into a prompt.
- **User-native selection** — text selection, spreadsheet ranges, visible objects, rows and columns, pages, slides, and region boxes.
- **Resolution after change** — describe, resolve, and scroll back to a reference after applying edits or reloading a modified file.
- **Optional multimodal Agent runtime** — `@arcships/office-agent` unifies 91 per-format tools, Proposal diff review, live/headless PNG screenshot capture, dual coordinates (`px` / `norm` / native), and JSON-RPC/MCP/WebMCP transports.
- **Design System v2 & controlled primitives** — scoped `[data-office-theme]` / `[data-office-app]` tokens, hairline chrome, single-track Kubai Icons, and composable selection primitives that integrate cleanly with your product UI.
- **Framework-neutral core** — shared contracts and pure utilities live in `@arcships/office-interaction`; format adapters live alongside their document models.

## Supported formats

All five core formats share a unified 51-format **magic-first container router** covering modern OOXML (15), legacy OLE2/CFBF and WPS (`.wps`, `.et`, `.dps`, `.doc`, `.xls`, `.ppt`), text/markup tables (`.csv`, `.tsv`, `.rtf`, HTML/MHTML/XML), OpenDocument (`.odt` family read-only, `.ods`, `.odp`), GB/T 33190-2016 OFD, and Apple iWork (`.pages`, `.numbers`, `.key` via embedded preview extraction).

| Format | Viewer & editor capabilities | Reference targets |
|---|---|---|
| DOCX | View, edit, deterministic pagination, search, thumbnails, comments, tracked changes (`<w:ins>`/`<w:del>`), form fields, import/export; OpenDocument text (`.odt` family) read-only routing | Exact text, page, and page region |
| XLSX | Sheets, live WASM formulas, WPS `DISPIMG` cell images, charts (incl. chartEx), pivot/slicers, range selection, editing, comments, hyperlinks, tables, conditional formatting, data validation, freeze panes, undo/redo | Worksheet, cell, range, row, column, chart, and sheet region |
| PPTX | Continuous preview, thumbnails, search, object events, timeline playback, `morph`/transitions, media, laser/ink presenter HUD, fullscreen, editing | Slide, exact object text, visible object, group hierarchy, and slide region |
| PDF | PDFium WASM rendering, page navigation, zoom, rotation, thumbnails, search, glyph selection, CJK recovery, AcroForm fill, annotations, true redaction, incremental save, download | Exact character range, page, and page region |
| OFD | GB/T 33190-2016 rendering, GB/T 38540-2020 electronic seal metadata & structural verification, `CGTransform` glyphs, outlines, custom XML tags, annotations, seal-safe incremental save, PDF export | Document outlines, custom tags, pages, and annotations |

Each format ships structured, verifiable locators matched to its underlying document model—ready for both interactive selection and programmatic Agent transactions.

## Quick start

Install only the packages you use:

```bash
pnpm add @arcships/vue-docx @arcships/docx-core
pnpm add @arcships/vue-xlsx @arcships/xlsx-core
pnpm add @arcships/vue-pdf
pnpm add @arcships/vue-pptx @arcships/pptx-core
pnpm add @arcships/vue-ofd @arcships/ofd-core
pnpm add @arcships/office-agent
```

Render a complete viewer and import its public stylesheet:

```vue
<script setup lang="ts">
import { PptxViewer } from "@arcships/vue-pptx"
import "@arcships/vue-pptx/style.css"

defineProps<{ file: File | null }>()
</script>

<template>
  <PptxViewer :source="file" mode="browse" height="720px" />
</template>
```

Equivalent high-level entries are available as `DocxViewer`, `XlsxViewer`, `PdfViewer`, `OfdViewer`, and `CsvViewer`.

## Turn a selection into a reference

The unified reference API is available across the `0.11.0` line. Applications that import shared types or utilities directly declare `@arcships/office-interaction` as a direct dependency.

```vue
<script setup lang="ts">
import { shallowRef } from "vue"
import type { OfficeReferenceConfirmEvent } from "@arcships/office-interaction"
import { XlsxSheetSurface, useXlsxViewerController } from "@arcships/vue-xlsx"

const props = defineProps<{ file: ArrayBuffer }>()
const controller = useXlsxViewerController({
  file: props.file,
  fileName: "budget-2026.xlsx",
})
const selectedReference = shallowRef<OfficeReferenceConfirmEvent["reference"]>()

function onReferenceConfirm(event: OfficeReferenceConfirmEvent) {
  selectedReference.value = event.reference
}
</script>

<template>
  <XlsxSheetSurface
    :controller="controller"
    document-id="budget-2026.xlsx"
    selection-mode="content"
    @reference-confirm="onReferenceConfirm"
  />
</template>
```

The Surface emits the reference so your application can place it in a chat composer, a command palette, a multi-reference tray, or a structured tool call.

See the [reference selection guide](docs/guide/reference-selection.md) for `content`, `object`, and `region` modes, shared events, exposed methods, and state ownership.

## Common usage scenarios

- **AI Document Review Copilot** — pair `DocxEditor` / `XlsxViewer` with `@arcships/office-agent` in `review` mode so agents propose tracked changes, cell diffs, or annotations while users inspect, accept, or reject each proposal inline.
- **Multi-Format Enterprise Workbench** — route OOXML, WPS (`.wps`/`.et`/`.dps`), ODF, legacy OLE2, PDF, OFD, and iWork previews through one magic-first entry point under a unified Design System v2 shell (Desktop, Tablet, and Mobile).
- **Custom Headless Surface & Player** — embed `DocxDocumentSurface`, `XlsxSheetSurface`, `PdfSurface`, or `usePptxDocument` + `usePptxPlayback` + `PptxStage` inside your own toolbar, annotation rail, or presenter experience.
- **Seal-Safe OFD & PDF Redaction** — inspect GB/T 38540-2020 electronic seals and save incremental OFD annotations with signed page bytes intact, or run reversible `mark_redaction` → permanent `apply_redactions` workflows on PDF content streams.

## Choose your integration level

| Goal | Recommended entry |
|---|---|
| Display a file quickly | `DocxViewer`, `XlsxViewer`, `PdfViewer`, `PptxViewer`, `OfdViewer`, `CsvViewer` |
| Build your own toolbar around the document | `DocxDocumentSurface`, `XlsxSheetSurface`, `PdfSurface`, `PptxStage` |
| Build a custom DOCX editor | `DocxEditor` or `useDocxEditor` |
| Build a custom PPTX player | `usePptxDocument` + `usePptxPlayback` + `PptxStage` |
| Run multimodal Agent sessions & MCP/RPC | `@arcships/office-agent` (`openOfficeSession`, `createOfficeAgentRuntime`, `createMcpHandler`) |
| Work with document models outside Vue | `@arcships/docx-core`, `@arcships/xlsx-core`, `@arcships/pptx-core`, `@arcships/ofd-core` |
| Use shared reference types and pure selection logic | `@arcships/office-interaction` |
| Compose your own selection UI | `OfficeObjectOutlineLayer`, `OfficeRegionSelector` from `@arcships/vue-ui` |

## Packages

| Package | Purpose |
|---|---|
| [`@arcships/office-interaction`](packages/office-interaction/README.md) | Cross-format references, runtime validation, candidate navigation, geometry, and transient selection state |
| [`@arcships/docx-core`](packages/docx-core/README.md) | DOCX model, deterministic layout, editing commands, reference adapter, and Runtime |
| [`@arcships/vue-docx`](packages/vue-docx/README.md) | DOCX Surface, Viewer, Editor, and composables |
| [`@arcships/xlsx-core`](packages/xlsx-core/README.md) | XLSX model, WASM formulas, charts, reference adapter, and Runtime |
| [`@arcships/vue-xlsx`](packages/vue-xlsx/README.md) | XLSX Surface, Viewer, and viewer controller |
| [`@arcships/vue-pdf`](packages/vue-pdf/README.md) | PDFium Surface, Viewer, reference adapter, and rendering Runtime |
| [`@arcships/pptx-core`](packages/pptx-core/README.md) | PPTX preview/playback model, object identity, reference adapter, and browser controller |
| [`@arcships/vue-pptx`](packages/vue-pptx/README.md) | PPTX Stage, Viewer, thumbnails, Surface events, and playback composables |
| [`@arcships/vue-ui`](packages/vue-ui/README.md) | Office selection primitives, Kubai Icon bridge, upload, signature, thumbnail, citation, layout, and CSV viewer components |
| [`@arcships/ofd-core`](packages/ofd-core/README.md) | GB/T 33190-2016 OFD & GB/T 38540-2020 seal parser, editing model, incremental saver, and PDF exporter |
| [`@arcships/vue-ofd`](packages/vue-ofd/README.md) | Vue 3 OFD viewer, editor, page canvas, and Agent session composables |
| [`@arcships/office-agent`](packages/office-agent/README.md) | Headless browser/Node Office Agent runtime, JSON-RPC/MCP bridge, LLM adapters, and 6 browser transports |

The twelve public packages share one release train aligned at `0.11.0`. PPTX packages became public in `0.3.0`, and `0.4.0` added their minimal composable interface. OFD packages joined the public release set in `0.10.0`, and `@arcships/office-agent` joined in `0.11.0`.

`@arcships/xlsx-core` bundles the patched `duke-sheets 0.1.24` WASM as a private asset so applications install a single cohesive dependency.

## Scope and boundaries

Agentic Office UI uses a clean, composable three-layer architecture so every team can adopt exactly the capabilities it needs and plug in custom product workflows through explicit extension points:

| Layer | What it provides | Key extension hook / contract |
|---|---|---|
| **Core Vue Surfaces** (`@arcships/vue-*`, `@arcships/*-core`, `@arcships/office-interaction`, `@arcships/vue-ui`) | Five-format rendering & editing, Design System v2 Chrome, Kubai Icons, reference selection, resolution, navigation, capability reports, structured errors, and bundled Worker/WASM assets | `@reference-confirm`, `selection-mode`, `resolve` / `describe`, `captureReferencePreview()` (explicit `CAPTURE_UNSUPPORTED` when no surface capture hook is mounted), PDF public size limit `50 MiB` (`PDF_TOO_LARGE`) |
| **Optional Agent Runtime** (`@arcships/office-agent`) | Headless browser/Node sessions, 42 JSON-RPC 2.0 methods, MCP (`2025-03-26`) & WebMCP, 6 browser transports, 91 per-format tools, Proposal diff review (`review` / `immediate`), `office/capturePreview` PNG + dual coordinates + Set-of-Mark, zero-`eval` Batch DSL v2.0 | `runtime.attach(session, { capturePreview })`, `policy` (`readOnly`, `deniedTools`, `onBeforeMutate`), `toOpenAITools` / `toAnthropicTools` / `toGeminiTools`, `sampleMedia` frame/ASR hooks |
| **Host Extension: AI Chat & LLM Orchestration** | Conversation UI, prompt design, confirmed reference trays, model routing, and agent loops | Consumes `OfficeReferenceConfirmEvent`, MCP resources (`office://sessions/{id}/*`), and `dispatchLlmToolCall()` |
| **Host Extension: Storage & Sync** | Authentication, cloud persistence, version history, conflict resolution, and collaborative editing sync | `openOfficeSession(bytes)` / `office/exportBytes` / optimistic locking via `expectedRevision` (`REVISION_CONFLICT`) |
| **Host Extension: OCR & Visual Providers** | Scanned PDF OCR, vision-language understanding, audio transcription (ASR), and custom thumbnail pipelines | `office/capturePreview`, `office/extractMedia`, `office/sampleMedia` hooks |
| **Host Extension: CA Seal Verification** | Cryptographic PKI certificate chains, timestamp authority checks, and OCSP/CRL revocation lookups | Complements built-in GB/T 38540-2020 structural verification (`verify_ofd_seals`) and signed-byte integrity preservation |

For PDF inputs, the explicit public file-size threshold is `50 MiB`; oversized payloads return the structured `PDF_TOO_LARGE` error code.

## Open-Source Benchmarks & Standards

To make rendering fidelity, editing precision, and agent tool contracts independently verifiable, the repository publishes a standalone benchmark suite and normative specifications:

- **[`benchmarks/`](benchmarks/README.md)** — 7 open-source evaluation tracks plus the UX rubric, runnable via `node benchmarks/run.mjs`, indexed in [`benchmarks/catalog.json`](benchmarks/catalog.json), with machine-readable tool schemas in [`benchmarks/schemas/office-agent-tools.schema.json`](benchmarks/schemas/office-agent-tools.schema.json).
- **[Rendering & Operations Standard (`v0.11.0`)](docs/standards/rendering-and-operations-standard.md)** — five-format rendering contracts, 51-format magic-first routing, Design System v2 & single-track Kubai Icons, dual-mode editing, byte-preserving round-trip guarantees, and quality gates.
- **[Office Agent Tool & Protocol Schema (`v0.11.0`)](docs/api/office-agent-tool-schema.md)** — complete live-extracted reference for all 42 JSON-RPC 2.0 methods (27 built-in MCP `office_*` tools), 91 per-format session tools (DOCX 23 / XLSX 21 / PPTX 22 / OFD 10 / PDF 15), zero-`eval` Batch DSL v2.0, and 20 distinct error codes.

## Documentation

- [Getting started](docs/guide/getting-started.md)
- [Reference selection guide](docs/guide/reference-selection.md)
- [DOCX guide](docs/guide/docx.md)
- [XLSX guide](docs/guide/xlsx.md)
- [PDF guide](docs/guide/pdf.md)
- [PPTX guide](docs/guide/pptx.md)
- [Component handbook](docs/components/README.md)
- [Public API contract](docs/api/public-api-contract.md)
- [Open-source benchmark suite](benchmarks/README.md)
- [Rendering & operations standard (v0.11.0)](docs/standards/rendering-and-operations-standard.md)
- [Office Agent tool & protocol schema (v0.11.0)](docs/api/office-agent-tool-schema.md)
- [Object semantics and selection design](docs/product/object-semantics-and-selection.md)
- [Technical design](docs/product/object-reference-and-selection-technical-design.md)
- [Full documentation index](docs/INDEX.md)

## Quality and release discipline

Every release candidate is verified across the public package boundary:

- TypeScript and Vue type checking;
- production builds for all workspaces;
- unit and component behavior tests;
- real-browser black-box and stress workflows;
- deterministic builds in two isolated copies;
- twelve real npm archives installed in an external consumer;
- Vue and browser compatibility matrices;
- documentation contracts, icon policy, and release-readiness checks.

See [VERIFICATION.md](VERIFICATION.md) for the verification model and [RELEASE_NOTES.md](RELEASE_NOTES.md) for published changes.

## Local development

The verified repository baseline is Node.js `22.13.0` with pnpm `9.0.6`. Browser workflows also use the Python dependencies from `requirements-ci.txt`.

```bash
pnpm install --frozen-lockfile
pnpm dev
pnpm typecheck
pnpm build
pnpm test
```

Builds use Turborepo's local cache (`.turbo/`). The first run builds every package; later runs skip unchanged packages:

```bash
pnpm build           # typecheck + build, cached
pnpm build:changed   # only packages changed since origin/master
pnpm build --force   # bypass the cache
```

Run the full release gate with:

```bash
pnpm test:release
```

## Contributing

Issues and focused pull requests are welcome. Before opening a PR:

1. describe the user-visible Office scenario and the format involved;
2. keep product workflow state in the host layer so core selectors remain reusable;
3. add coverage at the lowest useful layer and at the package boundary when public API changes;
4. run `pnpm check` and update the relevant guide or API contract.

Use [GitHub Issues](https://github.com/arcships/agentic-office-ui/issues) for bugs, compatibility gaps, and feature proposals. Use minimal, synthetic fixtures for reproducible reports.

## Acknowledgements

The DOCX and XLSX work was informed by the public Extend UI / Extend AI React packages. Upstream ownership, fixed comparison commits, and attribution are documented in [docs/upstream-extend-ui.md](docs/upstream-extend-ui.md). This project is an independent Vue 3 implementation and preserves applicable license notices in each package.

## Open-source attribution

This project is licensed under Apache-2.0 and includes or references third-party work. Extend UI (`extend-hq/ui`, MIT) is the visual, token, and interaction baseline for the Office UI work, pinned at commit `70fe70c6f1e1eee53954c6923f3d9f583557a57e`. Icons are unified through Kubai Icons (`kubai-icons-vue`) with `<OfficeIcon />`.

Full license texts, copyright holders, usage scope, and the per-file upstream index are in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) and [docs/upstream/extend-ui.md](docs/upstream/extend-ui.md). Files adapted or copied from Extend UI carry a file-level MIT header that names the pinned commit and the CrowdView Inc / shadcn copyright; `node scripts/ci/verify-attribution.mjs` enforces that.

## License

[Apache License 2.0](LICENSE)
