# PPTX viewer chrome implementation — #283

Branch `feat/283-pptx-chrome`, worktree `/tmp/b283`, base `d4ac9a9f`.
Implements the #281 learning spec for the PPTX viewer chrome.

## Changes

### Touch

Coarse pointers keep the reference **89 px toolbar / 32 px controls**. The
44 px target is an invisible `::after` hit rectangle on toolbar buttons and the
zoom select; visual controls no longer grow to 44 px.

### Toolbar and page number

- Page-number button keeps the upstream intrinsic content + 9 px padding. With
  the viewer's study fixture it lands at **25 px desktop / 26 px ≤639** and the
  same font text in the L1 surface lands at 29/30, both matching their
  respective references. Next follows the same offset.
- Toolbar remains 48 px desktop / 89 px at 390.
- `showFocusTooltip` is **false** on the standalone `PptxViewerToolbar` so the
  L1 resting/focus surface is unchanged. `PptxViewer` opts in (`true`) for the
  route: keyboard focus shows the same wrapped “Toggle thumbnails” popup as the
  full upstream viewer.

### Thumbnail rail and cards

- Rail is **159×660** (159×619 at 390/touch), matching the reference.
- Cards are **143×111** with the missing **8 px inter-card gap**; the virtual
  row pitch is **119 px**, so rows land at 84/203/322 (390: 125/244/363).
- The component and demo both default the rail closed.

### Actions menu

The default actions menu is the upstream file menu: **176×66** with Download and
Upload (176×74 at ≤639). It emits `download` / `upload`; the viewer downloads the
current source and uploads a selected presentation. The previous six extensions
are host opt-ins and appear after a separator only when enabled:

`show-view-mode`, `show-present-toggle`, `show-notes-toggle`,
`show-fullscreen-control`, `show-search`.

### Host-side states

- `showViewMode`, `showPresentToggle`, `showNotesToggle`,
  `showFullscreenControl` and `showSearch` default **false**.
- `defaultSidebarOpen` defaults **false**.
- Sorter, notes and present remain available through explicit host props; the
  study route opts in per state.
- Disabled/loading and search remain explicit unknowns and are not part of the
  default chrome.

## After metrics

102 captures: 6 reference states + 9 subject states + 2 spec states ×
1440/390/touch × light/dark. Every paired state is **6/6 same size**.

| State | Before | After |
|---|---:|---:|
| default | 0.88 % (4/6) | **0.01 % (6/6)** |
| focus | 1.60 % (4/6) | **1.09 % (6/6)** |
| zoom-open | 1.30 % (4/6) | **1.23 % (6/6)** |
| slide-edit | 1.71 % (4/6) | **0.58 % (6/6)** |
| sidebar-open | 4.33 % (6/6) | **2.43 % (6/6)** |
| actions-open | size mismatch | **0.85 % (6/6)** |

Touch now pairs with the pointer captures instead of growing to 113 px. The
sidebar residual is slide-canvas rendering and header/footer pixels, not chrome
geometry. Subject-only notes/sorter/present remain 300×660 / 171×619,
1200×660 / 342×619 and present mode; they have no upstream pair.

Simplified spec remains **1.44 % default / 2.56 % focus**, within the study's
0.47–3.06 % range.

## Verification

```bash
pnpm --filter @arcships/office-interaction build
pnpm --filter @arcships/vue-ui build
pnpm --filter @arcships/pptx-core build
pnpm --filter @arcships/vue-pptx typecheck && pnpm --filter @arcships/vue-pptx build
node --test tests/component/pptx-*.test.mjs      # 52 pass
PYTHON=/tmp/audit-venv/bin/python pnpm ui:parity -- --only pptx-toolbar --gate-mode all  # 40 pass
pnpm ui:baseline:verify                          # 896 files, approval tree unchanged
```
