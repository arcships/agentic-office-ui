# FileSystem full-corpus learning (#300)

Status: **implemented in #300**.

## Corpus

- `file-system.tsx` 5,382 lines: four views, toolbar, sort/filter/search,
  Pierre list tree, columns/gallery, file dialog and four lazy viewer previews.
- `@pierre/trees@1.0.0-beta.4` (`FileTree`, `useFileTree`,
  `prepareFileTreeInput`, icon resolver) — list view only.
- `document-preview-card.tsx`: exported but **never imported by FileSystem** in
  this pinned commit.
- Existing Vue `FileSystem.vue`/`file-system.ts`, tests, demo and the four
  viewer packages.
- Primitives: Dialog, DropdownMenu, Popover, Select, Tabs, ScrollArea,
  FileThumbnail.

## Findings

1. Default route is **icons**, 480px high, with a four-view toolbar. There is no
   always-on sidebar tree.
2. List view is the only `@pierre/trees` consumer; it renders a flat header with
   176px Date Modified and 80px Size columns and inline disclosure.
3. Columns is a 240px Finder trail with an optional file information pane.
4. Gallery is a 296×288 stage plus 240px info pane and an 80px strip.
5. Upstream search/filter alter the folder tree with hide-non-matches semantics.
6. No rename/new/delete/drag/drop/hover-preview-card commands exist (page pager does) in the pinned
   source despite the issue prose.
7. Four previews are lazy React viewer imports inside the dialog; product Vue
   cannot import viewer packages from `vue-ui` without a cycle.
8. Size formatting is decimal (1000), not 1024.

## Decision

- Rewrite the Vue block to the actual four-view upstream surface.
- Equivalent native Vue tree for list; no beta `@pierre/trees` dependency.
- Host `getFileUrl` + `preview` slot for PDF/DOCX/PPTX/XLSX; demo proves the four
  integrations with `FileSystemPreviewHost.vue`.
- Do not invent rename/new/delete/drag defaults; document the corpus finding.
- Dedicated reference/subject harness; manifest surface fixtures-only pending
  #301.

Risks: file-type icon sprite approximation, host-owned viewer lifecycle, no L1
baseline yet.
