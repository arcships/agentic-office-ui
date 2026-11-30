# PDF editor chrome learning — #285 Phase 2

Status: **study complete for the PDF editor chrome; implemented in #287**
([implementation-287.md](pdf-editor-study/implementation-287.md)).
Worktree `/tmp/b285`, branch `study/285-pdf-chrome`, base `03bc10a4`.

Follows the #264 full-corpus/state/spec method.

| Artifact | Purpose |
|---|---|
| [pdf-editor-study/README.md](pdf-editor-study/README.md) | build/capture/compare |
| [pdf-editor-study/spec.md](pdf-editor-study/spec.md) | semantic tree, constraints, states |
| [pdf-editor-study/gap-report.md](pdf-editor-study/gap-report.md) | measured deltas, old-audit gaps |
| `tools/pdf-chrome/spec/index.html` | simplified toolbar/ribbon prototype |
| `tools/extend-reference/src/study/PdfEditorStudy.tsx` | reference route |
| `tools/vue-reference/src/study/PdfEditorStudy.vue` | subject route |
| `tools/pdf-chrome/capture.mjs` | 180-capture matrix |
| `docs/testing/pdf-editor-study/captures/` | captures, comparison, evidence |

## 1. Scope

The slice is the PDF **editor chrome**:

- 48 px toolbar: Pages sidebar, page control, undo/redo, zoom, rotate, search,
  details, download, More;
- 45 px ribbon: 5 mode buttons + annotation tool groups + tail;
- left rail (thumbnails/outline/files/pages), right rail (properties/comments);
- search popover, More menu, zoom popup;
- page-number edit;
- properties/shortcuts cards;
- View and Redact modes;
- dark/390/touch.

Excluded: PDF page raster correctness, annotation editing, form filling,
signature/print/security flows, fullscreen.

## 2. Verdict

The resting editor chrome has **0 changed pixels at the 1% fuzz threshold**:

- toolbar 1200×48 / 342×97; ribbon 1200×45 / 342×49;
- all control positions match within 1 px;
- **0 changed pixels at 1% fuzz** for default at 1440, 390 and touch, light and dark.

Near-parity states:

- focus: 0.18–0.45 % (reference adds a "Pages sidebar" tooltip);
- page edit: 0.35–0.95 %;
- view mode: 0.08–0.55 %;
- Sign mode rail: 3.81–5.73 % desktop; Forms 1.41–3.03 %; Redact 0.93–2.56 %.

The real gaps:

- **Left rail:** reference renders real thumbnails with icon tabs; subject uses
  numeric placeholders and text tabs. 2.4–2.7 % light, **22–26 % dark**.
- **Right rail:** same 336×627 box; reference empty-state card vs subject
  document-properties list. 1.5–3.1 % desktop.
- **Search and More popovers are clipped**: they live inside the horizontally
  scrolling toolbar viewport with `overflow-y:hidden`, so the popover/menu is
  invisible and the screenshot shows the ribbon. Reference portals them.
- **Dialogs:** both use a backdrop. Subject cards are 420×202 / 420×236;
  reference cards are 512×699 / 448×670. The real gap is width, height and
  field/shortcut content.
- **Zoom:** subject uses a native `<select>`; reference has a 139×390 /
  150×442 Base UI popup with Automatic mode.

The simplified spec reproduces the closed toolbar/ribbon at **1.87–3.80 %**
across all six axes.

## 3. Corpus

### 3.1 Upstream

| File | Lines | sha | Read |
|---|---:|---|---|
| `.../extend/pdf-editor.tsx` | 4315 | `201aceb97705` | Toolbar 2868–3714, shell 3318–3787, loader 3868–4090, page/zoom/search/mode 1303–1787 |
| `.../extend/pdf-editor-panels.tsx` | 2320 | `a05040653bd4` | Panel inventory |
| `.../extend/pdf-editor-shared.tsx` | 2513 | `3f4d18e2ec17` | Shared toolbar primitives |
| `.../extend/pdf-editor-dialogs.tsx` | 2006 | `d19119cb5b44` | Dialog inventory |
| `.../extend/pdf-editor-properties.tsx` | 1990 | `ac4a26879e30` | Properties panel |
| `.../extend/pdf-editor-workspace.tsx` | 126 | `4f78e05667ae` | Rail widths |
| `.../extend/pdf-viewer.tsx` | 3033 | `c08accda213d` | Viewer shell |
| `.../vendor/extend/pdf-toolbar.tsx` | 197 | `baee28ce9573` | L1 toolbar |
| `.../vendor/extend/pdf-sidebar.tsx` | 159 | `35782ae3b773` | L1 sidebar |
| `tools/vue-reference/src/surfaces/PdfToolbarSurface.vue` | 41 | `816dc5795235` | L1 |
| `tools/vue-reference/src/surfaces/PdfSidebarSurface.vue` | 76 | `b77cd6d4ae30` | L1 |

Key constants:

- `THUMBNAIL_PAGE_WIDTH = 92`, `THUMBNAIL_WIDTH = 108`, label 24, gap 12;
- `RIGHT_PANEL_INLINE_MIN_WIDTH = 1100`, `TOOLBAR_STACK_MAX_WIDTH = 640`;
- `ZOOM_PRESETS = [0.25,0.5,0.75,1,1.25,1.5,2,3,4]`;
- `PAGE_GAP = 24`, min/max zoom 0.1/8.

### 3.2 Subject

| File | Lines | sha | Read |
|---|---:|---|---|
| `packages/vue-pdf/src/components/PdfEditor.vue` | 1780 | `74070665f895` | Full template/state/CSS |
| `packages/vue-pdf/src/components/PdfViewer.vue` | 2267 | `75a677ab102b` | Shell integration |
| `packages/vue-pdf/src/components/PdfViewerToolbar.vue` | 1116 | `7087b627c27b` | Viewer row |
| `packages/vue-pdf/src/components/PdfSurface.vue` | 3742 | `18410b6b852e` | Canvas/raster |
| `packages/vue-pdf/src/components/PdfThumbnailStrip.vue` | 292 | `45ec474834a3` | Thumbnails |
| `packages/vue-pdf/src/components/PdfOutlinePanel.vue` | 321 | `302401594d19` | Outline |
| `apps/demo/src/pages/PdfEditorPage.vue` | 79 | `e4b9a3c74d1d` | Host defaults |

### 3.3 Tests/docs/evidence

| File | Lines | sha |
|---|---:|---|
| `tests/component/pdf-editor.test.mjs` | 137 | `9c5551a985de` |
| `tests/component/pdf-chrome.test.mjs` | 354 | `e35ef61140fd` |
| `tests/component/pdf-view-modes.test.mjs` | 350 | `42023a4acc70` |
| `tests/component/pdf-surface-toolbar.test.mjs` | 431 | `92d7a012f300` |
| `docs/design/pdf-editor-route-parity-250.md` | 104 | `c0ddba77417a` |
| `docs/components/pdf-chrome.md` | 204 | `0a29835745ae` |
| L1 `pdf-toolbar` | 40 PNG | 5 states × 4 × 2 |
| L1 `pdf-sidebar` | 24 PNG | 3 states × 4 × 2 |
| new chrome captures | 180 | 14 states; ref 84 / subject 78 / spec 18 |

Fixture: `sample.pdf`, 4652 bytes, sha `76e533d35599`, 4 pages.

## 4. Pass notes

### Pass 1 — structure

`PDFEditor` is a 4315-line composition of EmbedPDF plugins. Chrome is split
into page control (`1303-1385`), zoom (`1387-1454`), search (`1456-1682`), mode
switch (`1684-1729`), panel tab strip (`1735-1787`), document status
(`1832-1886`), and the main editor shell (`2001-3868`).

The toolbar (`3400-3689`) is a flex-wrap row: leading pages/page control + a
horizontal scroll area holding undo/redo, zoom, rotate, search, details,
download, More. The ribbon (`3690-3714`) holds the 5-mode switch and tool row.
Panels are left 14rem and right 21rem; both closed by default.

Subject `PdfEditor.vue` reproduces this shell: toolbar (`487-707`), ribbon
(`709-866`), workspace (`868-956`), dialogs (`958-985`).

### Pass 2 — state/events

Reference state: mode, zoom level/mode, active page, search open, panels,
dialogs, selection/annotation tools. Subject adds local panel/dialog state and
mode-driven panels. Reference dialog set: properties, print, security,
signature, capture, link, confirm, shortcuts, password. Subject implements
properties and shortcuts only.

### Pass 3 — layout

Toolbar 48/97, ribbon 45/49, controls 28/32, page button 25/26, zoom 104,
mode buttons 24/28. Left rail 224×627; right rail 336×627; page surface
fit-width. At 390 the toolbar stacks into two rows and controls overflow
horizontally (scroll area).

### Pass 4 — tests and old audits

- L1 `pdf-toolbar`: 40/40, `PdfViewerToolbar` only.
- L1 `pdf-sidebar`: 24/24, viewer thumbnail rail only.
- #250 route report: 0.010–0.028 % chrome, default state only.
- No L1 editor surface; no state matrix; no popover/dialog captures.

### Pass 5 — runtime

180 captures. Default has 0 changed pixels at 1% fuzz; focus/page-edit/view are near; panels and
dialogs diverge; search/More are clipped; zoom is native.

### Pass 6 — harness corrections

- the subject route initially applied states itself and the capture drove them
  again (double open); state driving now lives only in `capture.mjs`;
- spec capture skips the PDF ready wait;
- right panel at 390 has a 1 px clip-width difference, so only desktop pairs;
- zoom popup uses Base UI select-popup selectors.

## 5. Vocabulary

`PDFEditor`, `PDFEditorToolbar`, `PDFEditorRibbon`, `PdfEditorPageControl`,
`PdfEditorZoomControl`, `PdfEditorSearchControl`, `PdfEditorModeSwitch`,
`PanelTabStrip`, `PdfEditorWorkspace`, `PdfEditorPropertiesPanel`,
`PdfEditorThumbnailsPanel`, `PdfEditorDocumentStatus`, `PdfEditorToolButton`,
`PdfEditorToolbarSeparator`.

Not imposed: "ribbon tab", "inspector".

## 6. State graph

### 6.1 Entities

```
PDFEditor
├─ Toolbar (48 / 97)
│  ├─ Pages sidebar | Page [N] of M
│  └─ Undo Redo | Zoom − [104] + | Rotate ×2 | Search | Details | Download | More
├─ Ribbon (45 / 49)
│  ├─ View Annotate Sign Forms Redact
│  └─ mode-specific tools
├─ Workspace
│  ├─ left rail 224 (thumbnails/outline/files/pages)
│  ├─ page surface (fit-width)
│  └─ right rail 336 (properties/comments/...)
└─ Dialogs (properties/shortcuts; reference adds print/security/etc.)
```

### 6.2 States with evidence

| State | Evidence | Result |
|---|---|---|
| default | `pdf-editor.tsx:3400-3714`; `default.png` | pixel 0 on all 6 axes |
| focus | keyboard Tab; `focus.png` | 0.18–0.45 %; ref tooltip |
| left-open | `:3318-3339`, `:3720-3738`; panel | 224×627; 2.4–26.4 % |
| right-open | `:3291-3314`, `:3740-3766`; panel | 336×627; 1.5–3.1 % |
| search-open | `:1456-1682`; popover | ref 288×102; subject clipped |
| more-open | `:3523-3686`; menu | ref 240×510/614; subject clipped |
| zoom-open | `:1387-1454`; select | ref 139×390/150×442; subject native |
| page-edit | `:1303-1385`; input | 0.35–0.95 % |
| properties-dialog | `pdf-editor-dialogs.tsx`; card | ref 512×699; subject 420×202 |
| shortcuts-dialog | dialogs; card | ref 448×670; subject 420×236 |
| mode-sign | `:3084-3139`; rail | 336×627; 3.81/5.73 % |
| mode-forms | `:3140-3203`; rail | 336×627; 1.41/3.03 % |
| mode-view | `:2936-3020`; ribbon | 0.08–0.55 % |
| mode-redact | `:3204-3288`; rail | 0.93–2.56 % desktop |

Axes: 1440/390, light/dark, pointer/touch.

### 6.3 Transitions

| From | Event | To | Evidence |
|---|---|---|---|
| toolbar | Pages sidebar | left rail | `:3416-3423`, `:3724-3738` |
| toolbar | page button | page input | `:1303-1385`; subject `:504-527` |
| toolbar | zoom | select popup | `:1413-1443`; subject native `:561-579` |
| toolbar | search | search popover | `:1456-1682`; subject `:612-646` |
| toolbar | More | menu | `:3523-3686`; subject `:668-703` |
| More | properties/shortcuts | dialogs | `:3603-3611`, `:3679-3684`; subject `:692-700` |
| ribbon | mode | mode-specific ribbon | `:2934-3289`; subject `:731-864` |
| redact mode | mode | right redactions rail | subject `:337-347` |

## 7. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "L1 64/64 covers the editor." | Toolbar/sidebar are viewer surfaces; no editor rail/search/dialog. | manifests |
| "#250 chrome 0.010–0.028 % proves all states." | Default only; no panels/popovers/dialogs. | route report |
| "Panels only need width." | Same 224/336 boxes; content differs 2–26 %. | panel captures |
| "Search/More are ordinary popovers." | Both are clipped by the toolbar viewport and invisible. | screenshots + CSS |
| "Dialogs share a card layout." | Subject 420-wide cards vs 512/448; field content differs. | captures |
| "Zoom select is equivalent." | Native select; no Automatic, no popup. | source |
| "Left rail is the viewer sidebar." | Editor rail has four tabs; reference thumbnails vs subject boxes. | captures |
| "Right rail is properties." | Reference empty state vs subject document list. | captures |
| "Focus is the same." | Reference tooltip; subject ring only. | focus captures |
| "Page edit is a state change." | Subject input is always present/transparent. | source |

## 8. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| Native zoom open | `<select>` OS popup cannot be captured in-page. | explicit unknown |
| Toolbar hover/disabled | Not captured. | explicit unknown |
| Selection/annotation menus | Contextual; not in this slice. | unknown |
| Print/security/signature/capture dialogs | Reference-only; not captured. | unknown |
| Fullscreen/exit | No stable capture. | unknown |
| Disabled/loading editor | Matrix waits for ready. | explicit unknown |
| Real touch | Chromium `hasTouch` only. | partial |
| Page raster correctness | Excluded by chrome clips; #250 documents renderer delta. | out of scope |
| Independent second reader | Not performed. | **not done** |

## 9. What old route-first audits missed

1. **#250 chrome gate is one state.** 0.010–0.028 % default says nothing about
   panels, menus, dialogs, focus, page edit or modes.
2. **L1 toolbar is the viewer row**, not the editor toolbar.
3. **L1 sidebar is viewer thumbnails**, not the editor's four-tab rail.
4. **Search/More clipping** is invisible to a resting screenshot.
5. **Dialogs** are not card layouts in the subject.
6. **Dark rail** exposes placeholder thumbnails at 22–26 %.
7. **Native zoom** has no page popup or Automatic mode.
8. **Page accessible name** loses the page number.

## 10. Method assessment

**What worked**

- Starting from the real editor route exposed panels/popovers/dialogs that
  L1 cannot see.
- Exact same fixture and 1200×720 stage gave a **0-pixel default** and isolated
  every state delta.
- Split clips (popover-only, panel-only) avoided PDF raster noise.
- The static toolbar/ribbon spec validated at 1.87–3.80 % across six axes.

**Cost**

- 4315-line editor + 1780-line subject + EmbedPDF plugin graph; 25k lines read.
- PDFium loading adds ~5 s per state; 180 captures.
- Popovers inside the toolbar viewport forced a dedicated clipping finding.

**Stop condition**

- Corpus: satisfied for the chrome slice; named unknowns remain.
- Model: 14 states with runtime evidence.
- Spec: closed toolbar/ribbon 6/6 axes.
- No product code; no G3/G4.

## 11. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"

node tools/pdf-chrome/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark

node tools/pdf-chrome/compare.mjs
```

## 12. Evidence index

| Artifact | Link |
|---|---|
| reference default | [default.png](pdf-editor-study/captures/reference/1440x900/light/default.png) |
| subject default | [default.png](pdf-editor-study/captures/subject/1440x900/light/default.png) |
| spec default | [default.png](pdf-editor-study/captures/spec/1440x900/light/default.png) |
| focus | [reference](pdf-editor-study/captures/reference/1440x900/light/focus.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/focus.png) |
| left rail | [reference](pdf-editor-study/captures/reference/1440x900/light/left-open.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/left-open.png) |
| right rail | [reference](pdf-editor-study/captures/reference/1440x900/light/right-open.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/right-open.png) |
| search | [reference](pdf-editor-study/captures/reference/1440x900/light/search-open.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/search-open.png) |
| More | [reference](pdf-editor-study/captures/reference/1440x900/light/more-open.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/more-open.png) |
| properties | [reference](pdf-editor-study/captures/reference/1440x900/light/properties-dialog.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/properties-dialog.png) |
| mode sign | [reference](pdf-editor-study/captures/reference/1440x900/light/mode-sign.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/mode-sign.png) |
| mode forms | [reference](pdf-editor-study/captures/reference/1440x900/light/mode-forms.png) / [subject](pdf-editor-study/captures/subject/1440x900/light/mode-forms.png) |
| mode view | [reference](pdf-editor-study/captures/reference/1440x900/light/mode-view.png) |
| comparison | [comparison.md](pdf-editor-study/captures/comparison.md) |
| gap report | [gap-report.md](pdf-editor-study/gap-report.md) |
| spec | [spec.md](pdf-editor-study/spec.md) |
