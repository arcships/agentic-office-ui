# FileSystem parity implementation — #300

Branch `feat/300-file-system`, worktree `/tmp/b300`, base `40391fee`.

## Implemented

- Upstream 480px FileSystem with four view tabs and 28px aria-live footer.
- Icons grid, list disclosure tree, columns trail/detail pane, gallery
  stage/info/strip, name date size sorting, file-type/date filter branches,
  search and result counts.
- Selection, double-click navigation/open, back/forward history, roving keyboard
  arrows/Home/End, empty/loading/error, compact 390 toolbar.
- `getFileUrl` resolution and scoped `preview` slot; demo
  `FileSystemPreviewHost.vue` wires PDF/DOCX/PPTX/XLSX viewers.
- Upstream decimal size formatting and `createdAt`/preview page fields.
- Native Vue tree instead of beta `@pierre/trees`; ADR records the decision.
- One pending fixtures-only `file-system` surface for icon/style ledgers.

## Evidence

`tools/file-system-parity` captures icons/list/columns/gallery, folder
navigation, expansion, selection, gallery-folder, search, filter, sort and empty
at 1440/390/touch light/dark. All paired captures are same-size; default icons
~0.28% desktop / ~0.71% mobile, other views ~0.3–1.7%; worst paired state is
the 390 touch-dark sort popover at ~2.9%.

## Verification

- 14 component cases: index/format, four views, navigation/history, list
  expansion, columns, gallery, search/filter/sort, keyboard, states,
  getFileUrl + four viewer-kind slot routing, native-tree guard.
- `pnpm build`, `pnpm test:component`, unit/style/docs gates.
- Demo `/file-system` builds the four viewer host.

Residuals: native tree vs shadow DOM, host-owned viewers, no L1 baseline until
#301; issue-body rename/new/delete/drag/hover commands are absent upstream.
