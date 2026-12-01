# ADR: FileSystem tree and viewer-preview integration (#300)

- Status: Accepted
- Date: 2026-12-01
- Reference: `extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`,
  `apps/v4/components/extend/file-system.tsx`
- Related: #179, #300, #301

## Context

Upstream renders the list view with `@pierre/trees@1.0.0-beta.4` (shadow DOM
`FileTree` + `useFileTree`) and lazy-loads four viewer previews inside the file
dialog. The Vue block already owns an explicit nested manifest and exposes
selection/open events.

## Decision

- Keep the nested manifest and render an **equivalent native Vue tree** for the
  list view (disclosure rows, ancestor indentation, shared selection). Do not add
  the pinned `@pierre/trees` beta package to `@arcships/vue-ui`.
- Render columns/gallery directly from the same index; no second tree runtime.
- Resolve open URLs through `getFileUrl(item)` and expose a scoped
  `preview({ item, url })` slot. The default dialog shows the file card; hosts
  mount PDF/DOCX/PPTX/XLSX viewers. `FileSystemPage` demonstrates the four
  viewer integration with `FileSystemPreviewHost.vue`.
- Upstream has **no rename/new/delete/drag/drop or hover preview card** (gallery/columns do have a page pager) in this
  pinned file (verified by corpus search). Those commands are not invented for
  the default surface; only the actual toolbar/view/selection/filter behavior is
  reproduced.

## Consequences

- No beta tree API or shadow-DOM styling dependency; bundle stays smaller.
- Tree visuals are Vue DOM rather than shadow DOM. The collapsed list state is
  matched pixel-wise; expanded rows use the same 28px geometry.
- Preview viewers remain host-owned, avoiding a circular dependency from
  `vue-ui` to `vue-pdf/docx/pptx/xlsx`. The slot contract is tested for all four
  MIME families.
- If a future host needs lazy folder loading or upstream tree search behavior,
  add explicit `loadChildren`/search APIs rather than adopting the beta package.
