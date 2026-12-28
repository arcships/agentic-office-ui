<div align="center">

<img src="docs/assets/banner-agent-collaboration.png" alt="Agentic Office UI — make Office documents visible to people and addressable by agents" width="100%">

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

[Get started](docs/guide/getting-started.md) · [Reference selection](docs/guide/reference-selection.md) · [Components](docs/components/README.md) · [API](docs/api/README.md) · [All docs](docs/INDEX.md)

</div>

Agentic Office UI is an open-source component library for displaying DOCX, XLSX, PPTX, and PDF files in the browser and turning a user's visual selection into a precise Office reference.

It sits between a person and an agent. The library owns preview and selection; your application owns the conversation, the agent, the document tool, and the product workflow.

> **Release status:** `0.11.0` is the current release line. It aligns all twelve public packages (adding `@arcships/office-agent`), ships the Design System v2 refinement with single-track Kubai Icons, XLSX and DOCX editing overhauls, PPTX/PDF/OFD polish, and unified multimodal Office Agent runtime support. Screenshot capture and automatic diff review remain outside the core preview surface.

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
  D --> E["Reload the result and resolve the reference again"]
  E --> B
```

The reference says **what the user means**. Natural language says **what the user wants done**.

## What the library gives you

- **Real Office Surfaces** — browser-based viewers and minimal embeddable rendering surfaces for DOCX, XLSX, PPTX, and PDF.
- **Precise references** — document revision, semantic locator, content evidence, normalized geometry, and reliability metadata without dumping the whole UI state into a prompt.
- **User-native selection** — text selection, spreadsheet ranges, visible objects, rows and columns, pages, slides, and fallback regions.
- **Resolution after change** — describe, resolve, and scroll back to a reference after the host reloads a modified file.
- **Controlled primitives** — optional object outlines and region selection, while the host remains free to design its own toolbar, reference tray, chat, or command UI.
- **Framework-neutral core** — shared contracts and pure utilities live in `@arcships/office-interaction`; format adapters live next to their document models.

## Supported formats

| Format | Viewer capabilities | Current references |
|---|---|---|
| DOCX | View, edit, paginate, search, thumbnails, comments, tracked changes, import/export; OpenDocument text (.odt family) view-only | Exact text, page, and page region |
| XLSX | Sheets, formulas, charts, images, range selection, editing, comments, hyperlinks, tables, conditional formatting, data validation, freeze panes, undo/redo | Worksheet, cell, range, row, column, chart, and sheet region |
| PPTX | Continuous preview, thumbnails, search, object events, playback, transitions, media, fullscreen | Slide, exact object text, visible object, group hierarchy, and slide region |
| PDF | PDFium rendering, page navigation, zoom, rotation, thumbnails, search, glyph selection, download | Exact character range, page, and page region |
| OFD | GB/T 33190-2016 parsing, GB/T 38540-2020 electronic seal metadata, annotations, in-place editing, incremental/rewrite export, PDF export | Document outlines, custom tags, pages, and annotations |

Stage one deliberately starts with targets that can be located and validated reliably. Paragraph objects, chart internals, richer document layers, and invisible behaviors such as animations are later selection layers—not claims made by the current release.

## Quick start

Install only the formats you use:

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

Equivalent high-level entries are available as `DocxViewer`, `XlsxViewer`, and `PdfViewer`.

## Turn a selection into a reference

The unified reference API below is available in `0.11.0`. Applications that import shared types or utilities directly should declare `@arcships/office-interaction` as a direct dependency.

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

The Surface emits the reference. Your application decides whether to place it in a chat composer, a command palette, a multi-reference collection, or a structured tool call.

See the [reference selection guide](docs/guide/reference-selection.md) for `content`, `object`, and `region` modes, shared events, exposed methods, and state ownership.

## Choose your integration level

| Goal | Recommended entry |
|---|---|
| Display a file quickly | `DocxViewer`, `XlsxViewer`, `PdfViewer`, `PptxViewer`, `CsvViewer` |
| Build your own toolbar around the document | `DocxDocumentSurface`, `XlsxSheetSurface`, `PdfSurface`, `PptxStage` |
| Build a custom DOCX editor | `DocxEditor` or `useDocxEditor` |
| Build a custom PPTX player | `usePptxDocument` + `usePptxPlayback` + `PptxStage` |
| Work with document models outside Vue | `@arcships/docx-core`, `@arcships/xlsx-core`, `@arcships/pptx-core` |
| Use shared reference types and pure selection logic | `@arcships/office-interaction` |
| Compose your own selection UI | `OfficeObjectOutlineLayer`, `OfficeRegionSelector` from `@arcships/vue-ui` |

## Packages

| Package | Purpose |
|---|---|
| [`@arcships/office-interaction`](packages/office-interaction/README.md) | Cross-format references, runtime validation, candidate navigation, geometry, and transient selection state |
| [`@arcships/docx-core`](packages/docx-core/README.md) | DOCX model, layout, editing commands, reference adapter, and Runtime |
| [`@arcships/vue-docx`](packages/vue-docx/README.md) | DOCX Surface, Viewer, Editor, and composables |
| [`@arcships/xlsx-core`](packages/xlsx-core/README.md) | XLSX model, formulas, charts, reference adapter, and Runtime |
| [`@arcships/vue-xlsx`](packages/vue-xlsx/README.md) | XLSX Surface, Viewer, and viewer controller |
| [`@arcships/vue-pdf`](packages/vue-pdf/README.md) | PDFium Surface, Viewer, reference adapter, and rendering Runtime |
| [`@arcships/pptx-core`](packages/pptx-core/README.md) | PPTX preview/playback model, object identity, reference adapter, and browser controller |
| [`@arcships/vue-pptx`](packages/vue-pptx/README.md) | PPTX Stage, Viewer, thumbnails, Surface events, and playback composables |
| [`@arcships/vue-ui`](packages/vue-ui/README.md) | Office selection primitives plus upload, signature, thumbnail, citation, layout, and CSV viewer components |
| [`@arcships/ofd-core`](packages/ofd-core/README.md) | GB/T 33190-2016 OFD & GB/T 38540-2020 seal parser, editing model, incremental saver, and PDF exporter |
| [`@arcships/vue-ofd`](packages/vue-ofd/README.md) | Vue 3 OFD viewer, editor, page canvas, and Agent session composables |
| [`@arcships/office-agent`](packages/office-agent/README.md) | Headless browser/Node Office Agent runtime, JSON-RPC/MCP bridge, LLM adapters, and 6 browser transports |

The twelve public packages share one release train. The current source and release line are `0.11.0`. PPTX packages became public in `0.3.0`, and `0.4.0` added their minimal composable interface. OFD packages joined the public release set in `0.10.0`, and `@arcships/office-agent` joined in `0.11.0`.

`@arcships/xlsx-core` bundles the patched duke-sheets 0.1.24 WASM as a private asset; there is no separate public `@arcships/duke-sheets-wasm` package.

## Scope and boundaries

This project **does**:

- preview Office files in browser-based Vue components;
- expose format-aware selection and stable reference events;
- provide resolution, navigation, capability reports, and structured errors;
- package required Worker and WASM resources with the npm packages.

This project **does not**:

- call a model or choose an agent framework;
- prescribe prompts, tool schemas, MCP resources, or RPC protocols;
- choose `python-docx`, `openpyxl`, LibreOffice, or another mutation tool for you;
- own the host's confirmed reference collection or intent UI;
- promise complete Microsoft Office behavior or pixel-perfect rendering;
- fabricate screenshots when capture is unavailable—`captureReferencePreview()` rejects with `CAPTURE_UNSUPPORTED`.

For PDF, the public file-size limit is `50 MiB`; oversized inputs fail with the structured `PDF_TOO_LARGE` code. Page count, total pixels, and memory are not presented as hidden public rejection limits.

## Documentation

- [Getting started](docs/guide/getting-started.md)
- [Reference selection guide](docs/guide/reference-selection.md)
- [DOCX guide](docs/guide/docx.md)
- [XLSX guide](docs/guide/xlsx.md)
- [PDF guide](docs/guide/pdf.md)
- [PPTX guide](docs/guide/pptx.md)
- [Component handbook](docs/components/README.md)
- [Public API contract](docs/api/public-api-contract.md)
- [Object semantics and selection design](docs/product/object-semantics-and-selection.md)
- [Technical design](docs/product/object-reference-and-selection-technical-design.md)
- [Full documentation index](docs/INDEX.md)

## Quality and release discipline

Every release candidate is checked through the public package boundary—not only inside the monorepo. The release gate covers:

- TypeScript and Vue type checking;
- production builds for all workspaces;
- unit and component behavior;
- real-browser black-box and stress workflows;
- deterministic builds in two isolated copies;
- twelve real npm archives installed in an external consumer;
- Vue and browser compatibility matrices;
- documentation contracts and release-readiness checks.

See [VERIFICATION.md](VERIFICATION.md) for the verification model and [RELEASE_NOTES.md](RELEASE_NOTES.md) for published changes.

## Local development

The verified repository baseline is Node.js `22.13.0` with pnpm `9.0.6`; the public packages do not yet declare a broader Node `engines` range. Browser workflows also need the Python dependencies from `requirements-ci.txt`.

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
2. keep product workflow state in the host unless it is a reusable selector concern;
3. add coverage at the lowest useful layer and at the package boundary when public API changes;
4. run `pnpm check` and update the relevant guide or API contract.

Use [GitHub Issues](https://github.com/arcships/agentic-office-ui/issues) for bugs, compatibility gaps, and feature proposals. Please avoid real confidential Office files; use minimal, synthetic fixtures.

## Acknowledgements

The DOCX and XLSX work was informed by the public Extend UI / Extend AI React packages. Upstream ownership, fixed comparison commits, and attribution are documented in [docs/upstream-extend-ui.md](docs/upstream-extend-ui.md). This project is an independent Vue 3 implementation and preserves applicable license notices in each package.

## Open-source attribution

This project is licensed under Apache-2.0 and includes or references third-party work. Extend UI (`extend-hq/ui`, MIT) is the visual, token, and interaction baseline for the 0.8 Office UI work, pinned at commit `70fe70c6f1e1eee53954c6923f3d9f583557a57e`. The planned Vue primitive layer uses reka-ui (MIT), icons use Lucide (ISC), and the default fonts use Geist (SIL OFL 1.1).

Full license texts, copyright holders, usage scope, and the per-file upstream index are in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) and [docs/upstream/extend-ui.md](docs/upstream/extend-ui.md). Files adapted or copied from Extend UI carry a file-level MIT header that names the pinned commit and the CrowdView Inc / shadcn copyright; `node scripts/ci/verify-attribution.mjs` enforces that.

## License

[Apache License 2.0](LICENSE)
