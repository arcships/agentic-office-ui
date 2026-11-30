# DOCX editor chrome learning — #277 Phase 2

Status: **study complete for the DOCX editor chrome; implemented in #279**
([implementation-279.md](docx-editor-study/implementation-279.md)).
Worktree `/tmp/b277`, branch `study/277-docx-editor-chrome`, base `2be94d4f`.

Follows the #264 method used by the Select/XLSX/Tabs pilots.

| Artifact | Purpose |
|---|---|
| [docx-editor-study/README.md](docx-editor-study/README.md) | build/capture/compare |
| [docx-editor-study/spec.md](docx-editor-study/spec.md) | semantic tree, constraints, states |
| [docx-editor-study/gap-report.md](docx-editor-study/gap-report.md) | measured deltas, old-audit gaps |
| `tools/docx-study/spec/index.html` | simplified reference chrome |
| `tools/extend-reference/src/study/DocxEditorStudy.tsx` | reference route |
| `tools/vue-reference/src/study/DocxEditorChromeStudy.vue` | subject route |
| `tools/docx-study/capture.mjs` | 150-capture matrix |
| `docs/testing/docx-editor-study/captures/` | captures, comparison, evidence |

## 1. Scope

The chrome slice is:

- app bar: page toggle, page N of M, theme, tracked changes, comments,
  read-only, import, download;
- formatting row: undo/redo, paragraph style, font family, size, line spacing,
  bold/italic/underline/strike/super/sub, text/highlight colors, link, alignment,
  lists, borders, insert image/table, section columns, zoom;
- reference open Selects/menus/ColorPicker;
- subject page-setup dialog, find bar and style preview;
- read-only, comments/tracked, dark, 390 and touch.

Excluded: document body/paper layout, annotation gutters, thumbnail rail,
comments authoring, import/export file pickers, sheets/charts.

## 2. Verdict

The production chrome is **visually close but structurally different** from
upstream.

- Desktop bands match: 1200×125 toolbar (44 app bar + 81/80 format), paper at
  (216,165) on both.
- Desktop changed pixels are 1.55–2.37 % (light/dark, five paired states).
- The 390 boxes differ in distribution: reference app bar 44 + format 289;
  subject 85 + 248. Same 333/334 total, different rows.
- Touch: reference stays 333/32 px; subject grows to 442 with 44 px visual
  controls.
- Reference has eight open Select/menu/ColorPicker states; subject has none
  because its controls are native.
- Subject has page-setup dialog and find bar; reference has neither in the
  editor toolbar.
- 390 paper x: reference -213 (816 paper overflows 342 stage), subject +40.
- Style preview: reference Select list + 262-wide card; subject 256×352
  pointerenter popover.
- Dark: both #0a0a0a, but subject theme icon stays moon because `isDark` does
  not set the controller document theme.

Old L1 **does not test this chrome at all**: `docx-toolbar` is the viewer row
(32 captures, 4 states). The old editor story captures are subject/demo
baselines. Route audit #244 had the right action inventory and 390 observation,
but no committed open-state/dialog evidence.

The reference spec renders at **0.75–2.12 %** changed pixels and matches all six
size axes; it is a good model of the reference chrome, not of the subject.

## 3. Corpus

### 3.1 Upstream and reference

| File | Lines | sha | Read |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/components/extend/docx-editor.tsx` | 2452 | `09251df47e04` | Full |
| `tools/extend-reference/src/upstream/components/extend/docx-viewer.tsx` | 1660 | `8a0c3c1c2889` | L1/editor context only |
| `.../docx-annotation-card.tsx` | 186 | `c913fe9af59c` | Editor imports |
| `.../document-preview-card.tsx` | 72 | `e7c5e2ae29d7` | Style-preview card |
| `.../document-viewer-sidebar.tsx` | 119 | `f02dcdb08bdf` | Thumbnail rail |
| `.../file-thumbnail.tsx` | 190 | `639cd3e27cc4` | Thumbnail rail |
| `.../ui/button.tsx` | 98 | `49595ae35af6` | Button |
| `.../ui/toggle.tsx` | 111 | `3639e1a4400d` | Toggle group |
| `.../registry/new-york-v4/ui/select.tsx` | 283 | `d75041ba5a6e` | Select |
| `.../ui/color-picker.tsx` | 1206 | `e2121b467647` | Text color |
| `.../registry/new-york-v4/ui/dropdown-menu.tsx` | 347 | `083db3bef132` | Highlight/border |
| `.../registry/new-york-v4/ui/context-menu.tsx` | 355 | `0e2a9fce3c0e` | Document menu |
| `.../registry/new-york-v4/ui/popover.tsx` | 137 | `43933c7d9aec` | Color/PreviewCard |
| `.../ui/scroll-area.tsx` | 117 | `1a035c0fa627` | Thumbnail rail |
| `.../registry/new-york-v4/ui/tooltip.tsx` | 95 | `70c9ee4ada9f` | Focus tooltip |
| `.../registry/new-york-v4/ui/separator.tsx` | 25 | `08e3d9df3868` | Separators |
| `.../registry/new-york-v4/ui/input.tsx` | 70 | `ee33e867a6db` | Link editor |
| `tools/extend-reference/src/vendor/extend/docx-toolbar.tsx` | 126 | `1b3461a8b879` | L1 viewer toolbar |
| `tools/vue-reference/src/surfaces/DocxToolbarSurface.vue` | 60 | `25a7e0ede3d2` | L1 viewer subject |
| `tools/extend-reference/src/vendor/extend/docx-sidebar.tsx` | 160 | `21c3a053740c` | L1 sidebar |
| `tools/vue-reference/src/surfaces/DocxSidebarSurface.vue` | 75 | `522427eeeaac` | L1 sidebar subject |

### 3.2 Subject

| File | Lines | sha | Read |
|---|---:|---|---|
| `packages/vue-docx/src/components/DocxEditor.vue` | 1135 | `cd51f4c86ab8` | Full |
| `packages/vue-docx/src/components/DocxToolbar.vue` | 1386 | `a9ecfc50c1d8` | Full |
| `packages/vue-docx/src/components/DocxPageSetupDialog.vue` | 552 | `1eabe8ae0967` | Full |
| `packages/vue-docx/src/components/DocxStylePreviewPopover.vue` | 192 | `7abf9fdaa9b9` | Full |
| `packages/vue-docx/src/components/DocxThumbnailPanel.vue` | 1310 | `175bffa89bd2` | Thumbnail rail context |
| `packages/vue-docx/src/components/DocxViewerRoot.vue` | 1985 | `0d0ccbb1d448` | Page-body context (1–260) |
| `packages/vue-docx/src/components/DocxViewerToolbar.vue` | 1144 | `8c7d55bb8028` | L1 viewer row |
| `packages/office-interaction/src/i18n.ts` | 5425 | `61a781ea46d8` | Editor aria copy (319–361, 2187–2228, 2588) |
| `apps/demo/src/pages/DocxEditorPage.vue` | 375 | `57c1909cca9a` | Full host page |
| `tests/component/docx-toolbar-state.test.mjs` | 292 | `9bb48b1f0e25` | Full |
| `tests/component/docx-reference-surfaces.test.mjs` | 352 | `33ec8223da29` | Full |
| `docs/components/docx-ui-stories.md` | 154 | `ca72c8a3044b` | Full |
| `docs/testing/route-docx-244.md` | 100 | `699058a5fdcd` | Full |
| L1 `docx-toolbar` captures | 32 PNG | — | 4 states × 4 viewports × 2 themes |
| L1 `docx-sidebar` captures | 24 PNG | — | 3 states × 4 viewports × 2 themes |
| new chrome captures | 150 | — | 16 states × axes; ref 84 / subject 48 / spec 18 |

### 3.3 Fixtures

| File | Bytes | sha |
|---|---:|---|
| `docx-viewer.docx` | 37275 | `8f918f37b62d` |
| `review-threads.docx` | 38005 | `28c5029ab40d` |
| `review-comments.docx` | 36885 | `9e8d1852f7cd` |

## 4. Pass notes

### Pass 1 — structure

`DocxEditorPreview` → `DocxEditorContent` (`docx-editor.tsx:1944-2452`) owns
state: zoom (100, options 50…200), read-only, sidebar, link editor, page setup
none, page count/active page. `DocxEditorToolbar` (`:938-1869`) is a two-row
chrome: app bar (`:1093-1220`) and formatting row (`:1222-1865`). Controls use
Button/ToggleGroup/Select/Dropdown/ColorPicker, with a style preview card in the
style Select (`:1280-1317`).

Subject `DocxEditor.vue` composes `DocxToolbar` + `DocxDocumentSurface` +
thumbnail panel + status bar (`:1-200`). `DocxToolbar.vue` has app bar 4–107,
formatting 109–664, page-setup dialog 666–677. Most controls are native
selects/color inputs; style preview is a custom popover (`:736-804`); page setup
is a custom dialog; find is a host slot in `DocxEditor.vue:67-84`.

### Pass 2 — state and events

Reference state: active page, zoom, read-only, tracked/comments toggles, open
Selects/menus, style preview, link editor, thumbnail sidebar. Subject adds find,
page setup, comment/table actions, columns, native color pickers, and a custom
style preview.

The app bar can be operated at 44 px regardless of width; formatting controls
wrap, not scroll. Native controls remove the open-state layer entirely.

### Pass 3 — layout

Desktop: 44 app bar + 81 format = 125; 28 px controls; 8 px row/group separation
with 1×16 separators; style/font/size/spacing 136/156/86/94; border 87; zoom 84;
paper at (216,165).

390: 32 px controls; 44 app bar; format wraps seven rows to 289; paper x=-213,
y=373. Reference topbar clips Import/Download; it does not wrap.

Touch: same 32 px visual controls and 333 toolbar; `pointer-coarse:after`
expands only the hit rectangle.

Subject: desktop 44+80+1 border, controls reordered and narrower; 390 85+248; touch
109+332 with 44 px visual controls; paper x=40.

### Pass 4 — tests and old audits

`docx-toolbar-state.test.mjs` covers active toggles, alignment, zoom preserve and
viewer search; `docx-reference-surfaces.test.mjs` covers document surface
references. Neither is editor-chrome pixel evidence.

L1 `docx-toolbar` is the viewer row (32 captures, 4 states), not the editor.
`docx-sidebar` is the thumbnail rail (24 captures). The editor story baselines
are old subject/demo captures, including host controls; they do not compare the
upstream editor toolbar. `route-docx-244.md` inventories the action sets and
390 page-x gap but has no committed editor open-menu/dialog matrix.

### Pass 5 — runtime

The reference route loads the real 9-page fixture; the subject loads the same
bytes. 150 captures cover 16 states, 3 apps, 6 axes. Reference popups, subject
dialog/find and both read-only/comments/tracked states are captured. Desktop
subject diff is 1.55–2.37 %; mobile/touch captures differ in size. Reference
spec is 0.75–2.12 %.

### Pass 6 — correction

Harness mistakes fixed:
- reference toolbar selector initially matched the 720 px editor root; now
  selects the 125 px `.bg-background` wrapper;
- subject dark shell initially stayed light because `isDark` was not passed;
  the toolbar is now dark (the controller theme/icon remains a product finding);
- subject 390 controls needed the 32 px/16 px text media rule to match reference
  wrapping; spec row gap/height had to be normalized to 81/289;
- subject state names (`page-setup-dialog`, `find-open`) and the style-preview
  selector had to be aligned with the route.

## 5. Vocabulary

`DocxEditorToolbar`, `app bar`, `formatting row`, `topbar`, `Paragraph style`,
`Font family`, `Font size`, `Line spacing`, `ToggleGroup`, `Text color`,
`Highlight color`, `Borders`, `section columns`, `Zoom level`, `Switch to
read-only`, `Show tracked changes`, `Show comments`, `Import DOCX`, `Download
DOCX`, `Page N of M`, `style preview`, `Page setup`, `find bar`, `read-only`,
`pointer-coarse`.

Not imposed: "ribbon", "toolbar tab", "format painter".

## 6. State graph

### 6.1 Entities

```
DocxEditor
├─ AppBar (44)
│  ├─ page toggle + static Page label (min-w 112)
│  └─ theme | tracked | comments | read-only | import | download
├─ FormattingRow (81 / 289)
│  ├─ undo/redo
│  ├─ style / font / size / spacing
│  ├─ 6 font toggles
│  ├─ text color / highlight / link
│  ├─ 4 align / 2 lists
│  ├─ borders
│  ├─ insert image / table / section columns
│  └─ zoom cluster
├─ Reference popups: Select, Dropdown, ColorPicker, style preview
├─ Subject: page-setup dialog, find bar, comment/table extras
└─ Paper (x216/y165 desktop; x-213/y373 reference at 390)
```

### 6.2 States with evidence

| State | Evidence | Result |
|---|---|---|
| default | `docx-editor.tsx:1093-1865`; `default.png` | ref 44+81=125; subj 44+80+1=125 |
| focus | toolbar focus ring; `focus.png` | ref ring + tooltip; subj ring only |
| style-open | `:1256-1320`; `style-open.png` | Select 212×789 + 262 card |
| zoom-open | `:1802-1864`; `zoom-open.png` | Select 96×262, 9 options |
| style-preview | `:1280-1317`; `style-preview.png` | ref card 262×127–143; subj 256×352 |
| font-open | `:1322-1350`; `font-open.png` | 166×186 |
| size-open | `:1352-1381`; `size-open.png` | 93×402 |
| spacing-open | `:1383-1412`; `spacing-open.png` | 94×206 |
| highlight-open | `:1532-1578`; `highlight-open.png` | 176×215 |
| border-open | `:1714-1752`; `border-open.png` | 224×421 |
| text-color-open | `:1520-1531`; `text-color-open.png` | 554×242 |
| read-only | `:1172-1186`, `:2288`; `read-only.png` | format disabled; import still enabled |
| comments | `:1157-1171`; `comments.png` | review doc active |
| tracked | `:1142-1156`; `tracked.png` | review doc active |
| page-setup-dialog | subject `DocxPageSetupDialog.vue`; `page-setup-dialog.png` | 440×486, ref none |
| find-open | subject `DocxEditor.vue:67-84`; `find-open.png` | 698×32, ref none |

Axes: 1440/390, light/dark, pointer/touch.

### 6.3 Transitions

| From | Event | To | Evidence |
|---|---|---|---|
| app bar | theme button | light/dark document | ref `:1115-1141`; subject `:30-39` |
| app bar | tracked/comments | toggle annotations | `:1142-1171`; subject `:42-65` |
| app bar | read-only | format disabled | `:1172-1186`; subject `:66-78` |
| app bar | import/download | file picker / download | `:1188-1219`; subject `:80-104` |
| style select | open | Select popup | `:1256-1320` |
| style select | hover item | preview card | `:1280-1317` |
| font/size/spacing/zoom | open | Select popup | `:1322-1412`, `:1802-1864` |
| highlight | open | Dropdown | `:1532-1578` |
| text color | open | ColorPicker | `:1520-1531` |
| border | open | Dropdown | `:1714-1752` |
| link | click | floating URL editor | `:2253-2261`, `:2312-2344` |
| zoom | select/± | 50…200 | `:1802-1864` |
| subject style picker | pointerenter | custom preview | `DocxToolbar.vue:736-804` |
| subject page setup | click | dialog | `DocxToolbar.vue:582-595`, `:666-677` |
| subject find | host/⌘F | find bar | `DocxEditor.vue:67-84`, `:876-884` |
| subject read-only | toggle | format fieldset disabled | `DocxToolbar.vue:113`, `:1372-1385` |

## 7. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "L1 `docx-toolbar` is the editor toolbar." | It is the viewer row: pages/zoom/actions only. | manifest; `docx-toolbar.tsx` |
| "The 56/56 L1 pass covers editor chrome." | 4 viewer states × axes; no editor controls. | 32 PNG inventory |
| "The subject desktop chrome is ready because it looks close." | 1.55–2.37 % and control order/labels differ; page label is not a control. | gap report |
| "Native selects are visually equivalent." | No open Select/menu/ColorPicker state exists. | subject states |
| "App bar is 44 at 390." | Subject wraps actions: 85, 109 touch. | metrics |
| "Touch only expands hit area." | Subject sets visual 44 px, toolbar 442. | `DocxToolbar.vue:1372-1385` |
| "Page setup exists upstream." | Reference has no page-setup control. | toolbar inventory |
| "Find belongs in the editor toolbar." | Reference host owns find; subject adds a slot. | route #244 |
| "Page x is fixed at 390." | Ref -213 vs subject 40. | metrics |
| "Dark icon switches with shell." | Subject controller theme stays light; moon vs sun. | dark captures |
| "Read-only disables import upstream." | Reference import only disables while importing. | `:1188-1205` |
| "Style preview is the same state." | Select list + side card vs pointerenter popover. | state metrics |
| "Paper offset 142/141 is current." | Current 1200 stage: page offset 141 both, page x 216 both. | metrics |
| "The editor story captures are reference parity." | They include the demo header and old subject controls. | `editor-light-1440.webp` |

## 8. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| Native open select/color popups | OS-rendered, not page-rendered. | N/A |
| Real touch devices | Chromium `hasTouch` only. | partial |
| Full annotation gutter/cards | Review fixture is 1 page; clip is toolbar. | unknown |
| Link editor popup | Reference floating input; subject `window.prompt`. | not captured |
| Import picker/loading | Native file picker; no page state. | not captured |
| Export download | Browser download; no page state. | not captured |
| Dark document theme on subject | Shell `isDark` does not update controller theme. | confirmed icon gap |
| Page x at 1406/sidebar open | Old #244 setup not rebuilt. | unknown |
| Chartsheet/embedded docx sample | Not part of chrome fixture. | N/A |
| Toolbar hover (reference and subject) | Not captured; explicit unknown. | unknown |
| Independent second reader | Not performed. | **not done** |

## 9. What old route-first audits missed

1. **L1 ambiguity.** `docx-toolbar` sounds like editor chrome but is the viewer
   row; 32 captures cannot see the app bar/formatting row.
2. **Editor story baselines.** The eight `docx-stories` are demo-page subject
   baselines, not upstream comparison; they include controls the reference does
   not have (Edits, Comments, Accept all, New, Import/Export text).
3. **Open states.** No committed Select/menu/ColorPicker/style-preview capture.
4. **Dialogs.** No reference editor dialog; subject page setup/find absent from
   reference parity.
5. **390 distribution.** The old audit noticed page x; it did not measure the
   44+289 vs 85+248 band split or the touch 44 px growth.
6. **Dark/read-only/import.** No state matrix for theme icon, disabled import,
   comments/tracked active icons.
7. **Page label.** Reference page label is a 112×20 static block with `min-w-28`; subject is 72×24. Both are static; only the min-width/line-height and action gaps differ.

## 10. Method assessment

**What worked**

- Full editor source and the real 9-page fixture exposed the app bar/format
  split, Select widths, page-label sizing and 390 behavior.
- The reference route plus popup metrics captured every open state without
  rebuilding the editor.
- The subject route needed `@arcships/docx-core` source alias, extra vue-ui
  shims, and `isDark` wiring; these were real harness gaps, not product.
- The simplified spec reproduces the reference at 0.75–2.12 % on all six axes,
  which is strong enough to distinguish reference from subject.

**Cost**

- `docx-editor.tsx` 2452 + subject 1133/1386 + dialog 552 dominate the read.
- Native subject controls cap state observability: their open UI is OS chrome.
- Annotation gutter, link editor and import/export need a different harness.

**Stop condition**

- Corpus: satisfied for the chrome slice; gutter/pickers named.
- Model: 16 states with source/runtime evidence; independent reader not done.
- Spec: six-axis visual validation; subject not validated by spec.
- No product code changed; no G3/G4.

## 11. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"

node tools/docx-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark

node tools/docx-study/compare.mjs
```

## 12. Evidence index

| Artifact | Link |
|---|---|
| reference default | [default.png](docx-editor-study/captures/reference/1440x900/light/default.png) |
| subject default | [default.png](docx-editor-study/captures/subject/1440x900/light/default.png) |
| spec default | [default.png](docx-editor-study/captures/spec/1440x900/light/default.png) |
| focus | [reference](docx-editor-study/captures/reference/1440x900/light/focus.png) / [subject](docx-editor-study/captures/subject/1440x900/light/focus.png) |
| style-open | [reference](docx-editor-study/captures/reference/1440x900/light/style-open.png) |
| style-preview | [reference](docx-editor-study/captures/reference/1440x900/light/style-preview.png) / [subject](docx-editor-study/captures/subject/1440x900/light/style-preview.png) |
| font menu | [reference](docx-editor-study/captures/reference/1440x900/light/font-open.png) |
| border menu | [reference](docx-editor-study/captures/reference/1440x900/light/border-open.png) |
| text color | [reference](docx-editor-study/captures/reference/1440x900/light/text-color-open.png) |
| zoom menu | [reference](docx-editor-study/captures/reference/1440x900/light/zoom-open.png) |
| read-only | [reference](docx-editor-study/captures/reference/1440x900/light/read-only.png) / [subject](docx-editor-study/captures/subject/1440x900/light/read-only.png) |
| page setup | [subject](docx-editor-study/captures/subject/1440x900/light/page-setup-dialog.png) |
| find | [subject](docx-editor-study/captures/subject/1440x900/light/find-open.png) |
| 390 | [reference](docx-editor-study/captures/reference/390x844/light/default.png) / [subject](docx-editor-study/captures/subject/390x844/light/default.png) |
| touch | [reference](docx-editor-study/captures/reference/390x844:touch/light/default.png) / [subject](docx-editor-study/captures/subject/390x844:touch/light/default.png) |
| comparison | [comparison.md](docx-editor-study/captures/comparison.md) |
| gap report | [gap-report.md](docx-editor-study/gap-report.md) |
| spec | [spec.md](docx-editor-study/spec.md) |
