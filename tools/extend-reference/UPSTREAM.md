# Upstream snapshot

| Field | Value |
|---|---|
| Repository | https://github.com/extend-hq/ui |
| Commit | `70fe70c6f1e1eee53954c6923f3d9f583557a57e` |
| Commit date | 2026-11-17 |
| License | MIT (Copyright (c) 2026 CrowdView Inc, dba Extend; Portions Copyright (c) 2023 shadcn) |
| License copy | [`docs/upstream/licenses/extend-ui-MIT.txt`](../../../docs/upstream/licenses/extend-ui-MIT.txt) |
| Copied on | 2026-11-20 (last added #170, 2026-11-21) |
| Local tool versions | react 19.2.7, vite 6.4.3, tailwindcss 4.2.4, @tailwindcss/vite 4.2.4, @hugeicons/react 1.1.10, @hugeicons/core-free-icons 4.4.0, react-resizable-panels 4.27.0 |

## Copied files

| Local path | Upstream path | Mode |
|---|---|---|
| `src/vendor/ui/button.tsx` | `apps/v4/components/ui/button.tsx` | adapted |
| `src/vendor/ui/spinner.tsx` | `apps/v4/registry/new-york-v4/ui/spinner.tsx` | adapted |
| `src/vendor/ui/card.tsx` | `apps/v4/registry/new-york-v4/ui/card.tsx` | adapted |
| `src/vendor/ui/separator.tsx` | `apps/v4/registry/new-york-v4/ui/separator.tsx` | adapted |
| `src/vendor/ui/select.tsx` | `apps/v4/registry/new-york-v4/ui/select.tsx` | adapted |
| `src/vendor/ui/toggle.tsx` | `apps/v4/components/ui/toggle.tsx` | adapted (#170) |
| `src/vendor/ui/group.tsx` | `apps/v4/components/ui/group.tsx` | adapted (#170) |
| `src/vendor/ui/color-picker.tsx` | `apps/v4/components/ui/color-picker.tsx` | adapted, swatch trigger only (#170) |
| `src/vendor/ui/registry-icon-props.ts` | `apps/v4/lib/registry-icon-props.ts` | copied (#170) |
| `src/vendor/extend/file-thumbnail.tsx` | `apps/v4/components/extend/file-thumbnail.tsx` | copied |
| `src/vendor/extend/file-upload.tsx` | `apps/v4/components/extend/file-upload.tsx` | adapted |
| `src/vendor/extend/document-viewer-sidebar.tsx` | `apps/v4/components/extend/document-viewer-sidebar.tsx` | copied |
| `src/vendor/extend/pdf-toolbar.tsx` | `apps/v4/components/extend/pdf-viewer.tsx` | adapted |
| `src/vendor/extend/pptx-toolbar.tsx` | `apps/v4/components/extend/pptx-viewer.tsx` | adapted (#161) |
| `src/vendor/extend/pptx-slide-card.tsx` | `apps/v4/components/extend/pptx-viewer.tsx` + `file-thumbnail.tsx` | adapted (#161) |
| `src/vendor/extend/bounding-box-citations.tsx` | `apps/v4/components/extend/bounding-box-citations.tsx` | adapted (#164) |
| `src/vendor/extend/layout-blocks-panel.tsx` | `apps/v4/components/extend/layout-blocks-panel.tsx` | adapted (#164) |
| `src/vendor/extend/signature-fields.tsx` | `apps/v4/registry/new-york-v4/blocks/e-signature.tsx` | adapted (#164) |
| `src/vendor/extend/document-splits.tsx` | `apps/v4/components/extend/document-splits.tsx` | adapted (#164) |
| `src/vendor/extend/xlsx-toolbar.tsx` | `apps/v4/components/extend/xlsx-viewer.tsx` | adapted (#160) |
| `src/vendor/extend/xlsx-sheet-tabs.tsx` | `apps/v4/components/extend/xlsx-viewer.tsx` (+ registry `tabs.tsx`) | adapted (#160) |
| `src/vendor/extend/xlsx-status-bar.tsx` | `apps/v4/components/extend/file-system.tsx` | adapted (#160) |
| `src/vendor/extend/xlsx-ribbon.tsx` | `apps/v4/components/extend/xlsx-editor.tsx` (`EditorToolbar` format row) | adapted (#170) |
| `src/upstream/components/extend/pdf-editor.tsx` | `apps/v4/components/extend/pdf-editor.tsx` | copied (#250) |
| `src/upstream/components/extend/pdf-editor-panels.tsx` | `apps/v4/components/extend/pdf-editor-panels.tsx` | copied (#250) |
| `src/upstream/components/extend/pdf-editor-dialogs.tsx` | `apps/v4/components/extend/pdf-editor-dialogs.tsx` | copied (#250) |
| `src/upstream/components/extend/pdf-editor-properties.tsx` | `apps/v4/components/extend/pdf-editor-properties.tsx` | copied (#250) |
| `src/upstream/components/extend/pdf-editor-shared.tsx` | `apps/v4/components/extend/pdf-editor-shared.tsx` | copied (#250) |
| `src/upstream/components/extend/pdf-editor-workspace.tsx` | `apps/v4/components/extend/pdf-editor-workspace.tsx` | copied (#250) |
| `src/upstream/components/ui/kbd.tsx` | `apps/v4/components/ui/kbd.tsx` | copied (#250) |
| `src/upstream/components/ui/resizable.tsx` | `apps/v4/components/ui/resizable.tsx` | copied (#250) |
| `src/upstream/components/ui/switch.tsx` | `apps/v4/components/ui/switch.tsx` | copied (#250) |
| `src/upstream/components/ui/toast.tsx` | `apps/v4/components/ui/toast.tsx` | copied (#250) |
| `src/upstream/registry/new-york-v4/ui/kbd.tsx` | `apps/v4/registry/new-york-v4/ui/kbd.tsx` | copied (#250) |
| `src/upstream/registry/new-york-v4/ui/switch.tsx` | `apps/v4/registry/new-york-v4/ui/switch.tsx` | copied (#250) |
| `src/upstream/registry/new-york-v4/ui/toast.tsx` | `apps/v4/registry/new-york-v4/ui/toast.tsx` | copied (#250) |
| `src/upstream/components/extend/docx-viewer.tsx` | `apps/v4/components/extend/docx-viewer.tsx` | copied (#215) |
| `src/upstream/components/extend/docx-annotation-card.tsx` | `apps/v4/components/extend/docx-annotation-card.tsx` | copied (#215) |
| `src/upstream/components/extend/pptx-viewer.tsx` | `apps/v4/components/extend/pptx-viewer.tsx` | copied (#215) |
| `src/upstream/components/extend/csv-viewer.tsx` | `apps/v4/components/extend/csv-viewer.tsx` | copied (#215) |
| `src/upstream/components/extend/xlsx-editor.tsx` | `apps/v4/components/extend/xlsx-editor.tsx` | copied (#220) |
| `src/upstream/components/extend/xlsx-viewer.tsx` | `apps/v4/components/extend/xlsx-viewer.tsx` | copied (#215) |
| `src/upstream/components/extend/xlsx-controls.tsx` | `apps/v4/components/extend/xlsx-controls.tsx` | copied (#215) |
| `src/upstream/components/extend/xlsx-pivot-controls.tsx` | `apps/v4/components/extend/xlsx-pivot-controls.tsx` | copied (#215) |
| `src/upstream/components/extend/xlsx-pivot-header.tsx` | `apps/v4/components/extend/xlsx-pivot-header.tsx` | copied (#215) |
| `src/upstream/components/extend/workbook-select.tsx` | `apps/v4/components/extend/workbook-select.tsx` | copied (#215) |
| `src/upstream/components/ui/badge.tsx` | `apps/v4/components/ui/badge.tsx` | copied (#215) |
| `src/upstream/components/ui/context-menu.tsx` | `apps/v4/components/ui/context-menu.tsx` | copied (#215) |
| `src/upstream/components/ui/tabs.tsx` | `apps/v4/components/ui/tabs.tsx` | copied (#215) |
| `src/upstream/registry/new-york-v4/ui/badge.tsx` | `apps/v4/registry/new-york-v4/ui/badge.tsx` | copied (#215) |
| `src/upstream/registry/new-york-v4/ui/context-menu.tsx` | `apps/v4/registry/new-york-v4/ui/context-menu.tsx` | copied (#215) |
| `src/upstream/registry/new-york-v4/ui/tabs.tsx` | `apps/v4/registry/new-york-v4/ui/tabs.tsx` | copied (#215) |
| `src/upstream/components/extend/file-system.tsx` | `apps/v4/components/extend/file-system.tsx` | copied (#215) |
| `src/upstream/components/extend/schema-builder.tsx` | `apps/v4/components/extend/schema-builder.tsx` | copied (#215) |
| `src/upstream/components/extend/document-scroll-content.tsx` | `apps/v4/components/extend/document-scroll-content.tsx` | copied (#215) |
| `src/upstream/components/ui/command.tsx` | `apps/v4/components/ui/command.tsx` | copied (#215) |
| `src/upstream/components/ui/dialog.tsx` | `apps/v4/components/ui/dialog.tsx` | copied (#215) |
| `src/upstream/registry/new-york-v4/ui/collapsible.tsx` | `apps/v4/registry/new-york-v4/ui/collapsible.tsx` | copied (#215) |
| `src/upstream/components/ui/collapsible.tsx` | `apps/v4/components/ui/collapsible.tsx` | copied (#215) |
| `src/upstream/registry/new-york-v4/ui/command.tsx` | `apps/v4/registry/new-york-v4/ui/command.tsx` | copied (#215) |
| `src/upstream/registry/new-york-v4/ui/dialog.tsx` | `apps/v4/registry/new-york-v4/ui/dialog.tsx` | copied (#215) |
| `src/upstream/components/extend/docx-editor.tsx` | `apps/v4/components/extend/docx-editor.tsx` | copied (#215) |
| `src/upstream/components/extend/document-preview-card.tsx` | `apps/v4/components/extend/document-preview-card.tsx` | copied (#215) |
| `src/upstream/components/ui/color-picker.tsx` | `apps/v4/components/ui/color-picker.tsx` | copied (#215) |
| `src/upstream/components/ui/toggle.tsx` | `apps/v4/components/ui/toggle.tsx` | copied (#215) |
| `src/upstream/components/ui/group.tsx` | `apps/v4/components/ui/group.tsx` | copied (#215) |
| `src/upstream/lib/color-picker-utils.ts` | `apps/v4/lib/color-picker-utils.ts` | copied (#215) |
| `src/styles/extend-globals.css` | `apps/v4/app/globals.css` | adapted (import graph only) |
| `src/styles/extend-shadcn-tailwind.css` | `apps/v4/app/shadcn-tailwind.css` | copied (provenance header added) |
| `src/lib/cn.ts` | `apps/v4/lib/utils.ts` | adapted |

Integrity: `scripts/ci/extract-extend-tokens.mjs` recomputes the sha256 of
`extend-globals.css` from `@custom-variant style-vega` to EOF and compares it
with the pinned upstream body hash
(`44bf6997bde067b701806833e88db08cfa75ae62b1805b63ee9b382107b44eca`). Passing
`--extend-dir <checkout>` additionally verifies the whole file against
`f929d2c1de31312f6fc53bd9a7fff9f6a3feff46d4d5fd65805fea2deddbc759`.

## Not vendored

`package.json`, lockfiles, font binaries, the Next.js app shell, the docs
registry, and every component not rendered by the parity matrix. Hugeicons and
Geist are consumed as npm dependencies instead of being copied.
