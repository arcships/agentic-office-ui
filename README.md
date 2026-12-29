<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/hex-prism-app-icon-dark.svg">
  <img src="docs/assets/brand/hex-prism-app-icon-light.svg" alt="Agentic Office UI — Hex Prism logo" width="80" height="80">
</picture>

# Agentic Office UI

**Vue 3 components for human–agent collaboration on Office documents.**

See the document. Point to the right thing. Give the agent a reference it can actually resolve.

English · [简体中文](README.zh-CN.md)

[![Docs & Demo](https://img.shields.io/badge/Docs%20%26%20Demo-pages.dev-09090b?logo=cloudflarepages&logoColor=F38020)](https://agentic-office-ui.pages.dev)
[![npm rc](https://img.shields.io/npm/v/@arcships/vue-docx/rc?label=npm%20rc&color=2563eb)](https://www.npmjs.com/org/arcships)
[![npm stable](https://img.shields.io/npm/v/@arcships/vue-docx?label=npm%20stable&color=cb3837)](https://www.npmjs.com/org/arcships)
[![CI](https://img.shields.io/github/actions/workflow/status/arcships/agentic-office-ui/ci.yml?branch=master&event=push&label=CI)](https://github.com/arcships/agentic-office-ui/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/actions/workflow/status/arcships/agentic-office-ui/release.yml?event=push&label=Release)](https://github.com/arcships/agentic-office-ui/actions/workflows/release.yml)
[![Vue](https://img.shields.io/badge/Vue-%3E%3D3.2.25%20%3C4-42b883)](https://vuejs.org/)
[![License](https://img.shields.io/badge/license-Apache--2.0-blue)](LICENSE)
[![GitHub stars](https://img.shields.io/github/stars/arcships/agentic-office-ui?style=flat)](https://github.com/arcships/agentic-office-ui/stargazers)

[Live Demo & Docs](https://agentic-office-ui.pages.dev) · [Get started](docs/guide/getting-started.md) · [Reference selection](docs/guide/reference-selection.md) · [Agent tools & MCP](docs/api/office-agent-tool-schema.md) · [Benchmarks](benchmarks/README.md) · [Components](docs/components/README.md) · [All docs](docs/INDEX.md)

<br/>

<img src="docs/assets/brand/github-social-preview.png" alt="Agentic Office UI — Word, Excel, PPT, PDF & OFD editable in the browser, ready for AI agents" width="100%">

</div>

> **v1.0.0-rc.1 release candidate (`@rc`):** 12 public packages sharing one version train — five-format viewing and editing (**Word, Excel, PPT, PDF, OFD**), 51-format content-based routing, Design System v2 with single-track Kubai Icons, and the optional `@arcships/office-agent` multimodal MCP runtime. (Stable `@latest` remains `0.11.0`.)

## Live product showcase

<table>
  <tr>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/agent-workspace.png" alt="Agent Workspace with pinned paragraph reference and pending proposal diff review" width="100%">
      <br/><sub><strong>Agent Workspace</strong> — Pinned reference &amp; pending Proposal Diff review (Accept / Reject)</sub>
    </td>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/docx-editor.png" alt="Word DOCX Editor with Kubai Icons ribbon, ruler, outline sidebar, and paginated contract" width="100%">
      <br/><sub><strong>Word / DOCX Editor</strong> — Deterministic pagination, ruler, inline revisions &amp; inspector</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/xlsx-editor.png" alt="Excel XLSX Editor with formulas, conditional formatting, column chart, and embedded image" width="100%">
      <br/><sub><strong>Excel / XLSX Editor</strong> — Live WASM formulas, data bars, charts &amp; embedded images</sub>
    </td>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/pptx-editor.png" alt="PPT PPTX Editor with slide thumbnails, alignment snap guides, presenter notes, and inspector" width="100%">
      <br/><sub><strong>PPT / PPTX Editor</strong> — Slide stage, snap guides, presenter notes &amp; timeline playback</sub>
    </td>
  </tr>
</table>

<details>
<summary><strong>More screenshots: PDF Editor &amp; OFD Editor</strong></summary>

<table>
  <tr>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/pdf-editor.png" alt="PDF Editor showing AcroForm fields, checkbox, free-text annotation, and incremental save status" width="100%">
      <br/><sub><strong>PDF Editor</strong> — PDFium WASM rendering, AcroForm filling, annotations &amp; redaction</sub>
    </td>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/ofd-editor.png" alt="OFD Editor showing GB/T 33190-2016 layout page, verification rail, and compliance inspector" width="100%">
      <br/><sub><strong>OFD Editor</strong> — GB/T 33190-2016 layout editing, e-seal verification &amp; PDF export</sub>
    </td>
  </tr>
</table>

</details>

## Why this exists

Agents usually edit Office files through code, while people think in paragraphs, cells, charts, shapes, and visible page regions. That mismatch creates two recurring failures: people cannot inspect what the agent is changing, and vague phrases like "the table in the lower-right corner of page two" break down as execution targets.

Agentic Office UI closes that gap with structured, resolvable references shared across the UI and agent runtime:

```mermaid
flowchart LR
  A["Preview the Office file"] --> B["Select text, cells, objects, or a region"]
  B --> C["Emit a precise Office reference"]
  C --> D["Host sends instruction + reference to an agent"]
  D --> E["Review proposals or reload and resolve again"]
  E --> B
```

- **Five-format browser surfaces** — viewers, editors, and headless rendering canvases for Word, Excel, PPT, PDF, and OFD with zero server round-trips.
- **Exact, resolvable references** — document revision, semantic locator, content evidence, normalized coordinates, and reliability metadata instead of raw DOM dumps.
- **Optional multimodal Agent runtime** — `@arcships/office-agent` pairs 91 per-format tools with Proposal diff review, PNG preview capture, dual coordinates, and MCP orchestration.
- **Design System v2 & framework-neutral core** — scoped `[data-office-theme]` / `[data-office-app]` tokens, hairline chrome, single-track Kubai Icons, and reusable contracts in `@arcships/office-interaction`.

## Supported formats

All five core formats sit behind a unified **51-format magic-first router** covering modern OOXML (15), WPS & legacy OLE2/CFBF (`.wps`, `.et`, `.dps`, `.doc`, `.xls`, `.ppt`), text and markup tables (`.csv`, `.tsv`, `.rtf`, HTML/MHTML/XML), OpenDocument (`.odt` family read-only, `.ods`, `.odp`), GB/T 33190-2016 OFD, and Apple iWork (`.pages`, `.numbers`, `.key` embedded preview extraction).

| Format | Ecosystem | Key capabilities | Reference targets |
|---|---|---|---|
| **Word** | Office · WPS · ODT | View, edit, deterministic pagination, search, thumbnails, comments, inline & balloon tracked changes, form fields, import/export | Exact text, page, page region |
| **Excel** | Office · WPS · CSV | Sheets, live WASM formulas, WPS `DISPIMG` images, charts (incl. chartEx), pivots/slicers, tables, conditional formatting, validation, freeze panes, undo/redo | Worksheet, cell, range, row, column, chart, region |
| **PPT** | Office · WPS · ODP | Continuous preview, thumbnails, search, object events, timeline playback, `morph`/transitions, media, laser/ink presenter HUD, fullscreen, editing | Slide, object text, visible object, group hierarchy, region |
| **PDF** | View · Annotate · Edit | PDFium WASM rendering, paging, zoom, rotation, thumbnails, search, glyph selection, CJK recovery, AcroForm fill, annotations, true redaction, incremental save, download | Exact character range, page, page region |
| **OFD** | GB/T 33190 · e-Seal | GB/T 33190-2016 parsing & rendering, GB/T 38540-2020 electronic seal metadata & structural verification, `CGTransform`, outlines, custom XML tags, seal-safe incremental save, PDF export | Outlines, custom tags, pages, annotations |

## Quick start

Install only the packages your app needs:

```bash
pnpm add @arcships/vue-docx @arcships/docx-core
pnpm add @arcships/vue-xlsx @arcships/xlsx-core
pnpm add @arcships/vue-pptx @arcships/pptx-core
pnpm add @arcships/vue-pdf
pnpm add @arcships/vue-ofd @arcships/ofd-core
pnpm add @arcships/office-agent
```

**1. Mount a viewer or editor** (with its public stylesheet):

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

Drop-in equivalents: `DocxViewer`, `DocxEditor`, `XlsxViewer`, `PdfViewer`, `OfdViewer`, and `CsvViewer`.

**2. Turn a visual selection into a resolvable reference:**

```vue
<script setup lang="ts">
import { shallowRef } from "vue"
import type { OfficeReferenceConfirmEvent } from "@arcships/office-interaction"
import { XlsxSheetSurface, useXlsxViewerController } from "@arcships/vue-xlsx"

const props = defineProps<{ file: ArrayBuffer }>()
const controller = useXlsxViewerController({ file: props.file, fileName: "budget-2026.xlsx" })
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

See the [reference selection guide](docs/guide/reference-selection.md) for `content`, `object`, and `region` modes, events, exposed methods, and state ownership.

## Agentic runtime & MCP

`@arcships/office-agent` runs headlessly in the browser or Node.js and connects any Office surface to LLM agents:

- **91 per-format tools** — DOCX (`23`), XLSX (`21`), PPTX (`22`), PDF (`15`), OFD (`10`) backed by live canonical handles (`docx:n3`, `xlsx:Model!B2:B5`, `pptx:s0:el5`, `pdf:p0:annot2`, `ofd:p0:obj3`).
- **42 JSON-RPC 2.0 methods & 27 built-in MCP tools** — MCP (`2025-03-26`) resources, zero-`eval` Batch DSL v2.0, and Proposal diff review (`review` / `immediate` modes).
- **Multimodal & dual coordinates** — `office/capturePreview` returns PNG images with `px` / `norm` / native units (`emu`, `mm`, `pt`, `twips`) and Set-of-Mark (`[#k]`) annotations.
- **6 browser transports & LLM adapters** — MCP, WebMCP, WebSocket, `postMessage`/`MessagePort`, `BroadcastChannel`, and GlobalHandle, plus OpenAI, Anthropic, and Gemini tool adapters.

```ts
import { createOfficeAgentBridge, createOfficeAgentRuntime } from "@arcships/office-agent"
import { createMcpHandler } from "@arcships/office-agent/transports"

const runtime = createOfficeAgentRuntime({ defaultMode: "review" })
const session = await runtime.open(fileBytes, { fileName: "contract.docx" })

const bridge = createOfficeAgentBridge(runtime)
const mcp = createMcpHandler(bridge, { includeBuiltInTools: true })

// Expose MCP resources (office://sessions/{id}/*) and all 27 built-in + session tools
const tools = await mcp.listTools()
console.log(session.sessionId, tools.length)
```

Full live-extracted protocol spec: [Office Agent tool & protocol schema (`v1.0.0-rc.1`)](docs/api/office-agent-tool-schema.md).

## Scope and boundaries

The library separates rendering, optional agent orchestration, and host product concerns into three clean layers:

| Layer | Included capabilities | Extension hooks & limits |
|---|---|---|
| **Core Vue Surfaces** (`@arcships/vue-*`, `@arcships/*-core`, `@arcships/office-interaction`, `@arcships/vue-ui`) | Five-format rendering & editing, Design System v2 chrome, Kubai Icons, reference selection, resolution, structured errors, bundled Worker/WASM assets | `@reference-confirm`, `selection-mode`, `resolve` / `describe`, `captureReferencePreview()` (`CAPTURE_UNSUPPORTED` when unmounted), PDF public limit `50 MiB` (`PDF_TOO_LARGE`) |
| **Optional Agent Runtime** (`@arcships/office-agent`) | Headless browser/Node sessions, 42 JSON-RPC 2.0 methods, MCP (`2025-03-26`) & WebMCP, 6 transports, 91 format tools, Proposal diff review, `capturePreview` + dual coordinates + Set-of-Mark, zero-`eval` Batch DSL v2.0 | `runtime.attach(session, { capturePreview })`, `policy` (`readOnly`, `deniedTools`, `onBeforeMutate`), `toOpenAITools` / `toAnthropicTools` / `toGeminiTools`, `sampleMedia` hooks |
| **Host Application Extensions** | Chat UI & prompt orchestration, cloud storage & multiplayer sync, scanned OCR / VLM / ASR providers, and cryptographic PKI / CA seal verification | `OfficeReferenceConfirmEvent`, MCP resources (`office://sessions/{id}/*`), `openOfficeSession` / `office/exportBytes` + `expectedRevision` (`REVISION_CONFLICT`), `verify_ofd_seals` |

<details>
<summary><strong>Choose your integration level</strong></summary>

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

</details>

<details>
<summary><strong>All 12 public packages (<code>v1.0.0-rc.1</code>) &amp; release history</strong></summary>

| Package | Purpose |
|---|---|
| [`@arcships/office-interaction`](packages/office-interaction/README.md) | Cross-format references, validation, candidate navigation, geometry, and selection state |
| [`@arcships/docx-core`](packages/docx-core/README.md) | DOCX model, deterministic layout, editing commands, reference adapter, and Runtime |
| [`@arcships/vue-docx`](packages/vue-docx/README.md) | DOCX Surface, Viewer, Editor, and composables |
| [`@arcships/xlsx-core`](packages/xlsx-core/README.md) | XLSX model, WASM formulas, charts, reference adapter, and Runtime |
| [`@arcships/vue-xlsx`](packages/vue-xlsx/README.md) | XLSX Surface, Viewer, and viewer controller |
| [`@arcships/vue-pdf`](packages/vue-pdf/README.md) | PDFium Surface, Viewer, reference adapter, and rendering Runtime |
| [`@arcships/pptx-core`](packages/pptx-core/README.md) | PPTX preview/playback model, object identity, reference adapter, and browser controller |
| [`@arcships/vue-pptx`](packages/vue-pptx/README.md) | PPTX Stage, Viewer, thumbnails, Surface events, and playback composables |
| [`@arcships/vue-ui`](packages/vue-ui/README.md) | Selection primitives, Kubai Icon bridge, upload, signature, thumbnail, citation, layout, and CSV viewer |
| [`@arcships/ofd-core`](packages/ofd-core/README.md) | GB/T 33190-2016 OFD & GB/T 38540-2020 seal parser, editing model, incremental saver, and PDF exporter |
| [`@arcships/vue-ofd`](packages/vue-ofd/README.md) | Vue 3 OFD viewer, editor, page canvas, and Agent session composables |
| [`@arcships/office-agent`](packages/office-agent/README.md) | Headless browser/Node Office Agent runtime, JSON-RPC/MCP bridge, LLM adapters, and 6 browser transports |

All twelve public packages share one release train aligned at `1.0.0-rc.1` (npm dist-tag `rc`; stable `latest` is `0.11.0`). PPTX packages became public in `0.3.0`, and `0.4.0` added their minimal composable interface. OFD packages joined the public release set in `0.10.0`, and `@arcships/office-agent` joined in `0.11.0`.

`@arcships/xlsx-core` bundles the patched `duke-sheets 0.1.24` WASM as a private asset so applications install a single cohesive dependency.

</details>

<details>
<summary><strong>Common scenarios &amp; host extension contracts</strong></summary>

- **AI Document Review Copilot** — pair `DocxEditor` / `XlsxViewer` with `@arcships/office-agent` in `review` mode so agents propose tracked changes, cell diffs, or annotations while users accept or reject each change inline.
- **Multi-Format Enterprise Workbench** — route OOXML, WPS (`.wps`/`.et`/`.dps`), ODF, OLE2, PDF, OFD, and iWork previews through one entry point under a unified responsive shell (Desktop, Tablet, Mobile).
- **Custom Headless Surface & Player** — embed `DocxDocumentSurface`, `XlsxSheetSurface`, `PdfSurface`, or `usePptxDocument` + `usePptxPlayback` + `PptxStage` inside your own toolbar and presenter HUD.
- **Seal-Safe OFD & PDF Redaction** — verify GB/T 38540-2020 seal structure and append OFD annotations without altering signed page bytes; run `mark_redaction` → permanent `apply_redactions` workflows on PDF streams.
- **Host Integration Contracts** — AI chat consumes `OfficeReferenceConfirmEvent` & `dispatchLlmToolCall()`; storage uses `openOfficeSession(bytes)` / `office/exportBytes` with `expectedRevision` optimistic locking (`REVISION_CONFLICT`); OCR/vision/ASR plugs into `office/capturePreview`, `office/extractMedia`, and `office/sampleMedia`; CA PKI verification extends built-in `verify_ofd_seals`.

</details>

## Open-source benchmarks & standards

- **[`benchmarks/`](benchmarks/README.md)** — 7 reproducible evaluation tracks plus the UX rubric, runnable via `node benchmarks/run.mjs`, indexed in [`benchmarks/catalog.json`](benchmarks/catalog.json), with machine-readable schemas in [`benchmarks/schemas/office-agent-tools.schema.json`](benchmarks/schemas/office-agent-tools.schema.json).
- **[Rendering & operations standard (`v1.0.0-rc.1`)](docs/standards/rendering-and-operations-standard.md)** — five-format rendering contracts, 51-format routing, Design System v2 & Kubai Icons, dual-mode editing, byte-preserving round-trips, and quality gates.
- **[Office Agent tool & protocol schema (`v1.0.0-rc.1`)](docs/api/office-agent-tool-schema.md)** — live-extracted reference for all 42 JSON-RPC 2.0 methods, 27 built-in MCP `office_*` tools, 91 per-format session tools, zero-`eval` Batch DSL v2.0, and 20 distinct error codes.

## Documentation

| Guides & formats | Architecture, components & API |
|---|---|
| [Getting started](docs/guide/getting-started.md) · [Reference selection](docs/guide/reference-selection.md) | [Component handbook](docs/components/README.md) · [Public API contract](docs/api/public-api-contract.md) |
| [DOCX guide](docs/guide/docx.md) · [XLSX guide](docs/guide/xlsx.md) | [Object semantics & selection](docs/product/object-semantics-and-selection.md) |
| [PDF guide](docs/guide/pdf.md) · [PPTX guide](docs/guide/pptx.md) | [Technical design](docs/product/object-reference-and-selection-technical-design.md) · [Full docs index](docs/INDEX.md) |

<details>
<summary><strong>Local development &amp; release quality gates</strong></summary>

Verified baseline: Node.js `22.13.0`, pnpm `9.0.6`, plus Python dependencies from `requirements-ci.txt` for browser workflows.

```bash
pnpm install --frozen-lockfile
pnpm dev
pnpm typecheck
pnpm build           # typecheck + build, Turborepo cached (.turbo/)
pnpm build:changed   # only packages changed since origin/master
pnpm test
pnpm test:release    # full release verification gate
```

Every release candidate is verified across the real public package boundary: TypeScript/Vue type checking, full workspace builds, unit/component/browser black-box & stress tests, deterministic dual-copy builds, external consumer installation of all twelve npm tarballs, compatibility matrices, docs contracts, icon policy, and release-readiness checks. See [VERIFICATION.md](VERIFICATION.md) and [RELEASE_NOTES.md](RELEASE_NOTES.md).

</details>

## Contributing

Issues and focused pull requests are welcome. Before opening a PR:

1. describe the user-visible Office scenario and format involved;
2. keep product workflow state in the host layer so core selectors stay reusable;
3. add tests at the lowest useful layer and at the package boundary when public API changes;
4. run `pnpm check` and update the relevant guide or API contract.

Report bugs, compatibility gaps, or feature proposals in [GitHub Issues](https://github.com/arcships/agentic-office-ui/issues) using minimal, synthetic fixtures.

## Open-source attribution

This project is licensed under Apache-2.0 and includes or references third-party work. Extend UI (`extend-hq/ui`, MIT) is the visual, token, and interaction baseline for the Office UI work, pinned at commit `70fe70c6f1e1eee53954c6923f3d9f583557a57e`. Icons are unified through Kubai Icons (`kubai-icons-vue`) with `<OfficeIcon />`.

Upstream ownership and comparison commits are documented in [docs/upstream-extend-ui.md](docs/upstream-extend-ui.md). Full license texts, copyright holders, usage scope, and the per-file upstream index are in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) and [docs/upstream/extend-ui.md](docs/upstream/extend-ui.md). Files adapted or copied from Extend UI carry a file-level MIT header naming the pinned commit and the CrowdView Inc / shadcn copyright; `node scripts/ci/verify-attribution.mjs` enforces that.

## License

[Apache License 2.0](LICENSE)
