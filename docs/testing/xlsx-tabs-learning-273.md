# XLSX sheet tabs learning — #273 Phase 1, second slice

Status: **study complete for the sheet-tab strip; implementation landed in #275.**
Worktree `/tmp/b273`, branch `study/273-xlsx-tabs`, base `f9f967cd`.

Implementation follow-up: [implementation-275.md](xlsx-tabs-study/implementation-275.md)
(one-sheet null, transient scrollbar, real-workbook preview, opt-in management).

This is the corpus and model for
[#273](https://github.com/arcships/agentic-office-ui/issues/273), following the
method in [#264](https://github.com/arcships/agentic-office-ui/issues/264) and
the Select/XLSX-chrome pilots.

| Artifact | Purpose |
|---|---|
| [xlsx-tabs-study/README.md](xlsx-tabs-study/README.md) | build/capture/compare |
| [xlsx-tabs-study/spec.md](xlsx-tabs-study/spec.md) | semantic tree, constraints, states |
| [xlsx-tabs-study/gap-report.md](xlsx-tabs-study/gap-report.md) | parity, extensions, old-audit gaps |
| `tools/tabs-study/spec/index.html` | simplified strip prototype |
| `tools/extend-reference/src/study/XlsxTabsStudy.tsx` | reference route (full editor) |
| `tools/vue-reference/src/study/XlsxTabsStudy.vue` | subject route (production strip) |
| `tools/vue-reference/src/study/tabs-controller.ts` | tabs-only controller |
| `tools/tabs-study/capture.mjs` | 162-capture state matrix |
| `docs/testing/xlsx-tabs-study/captures/` | captures, comparison, evidence |

## 1. Scope

The slice is the **sheet-tab strip** at the bottom of the XLSX viewer:

- 57 px closed strip: 8/12 padding, top rule, muted/40 background;
- 40 px scroll viewport (50 px when tabs overflow);
- segmented `TabsList` with 32 px triggers (36 px below 640);
- active/hover/focus, overflow/scroll, hover preview;
- subject-only drag/reorder, add/remove, hidden/unhide, context menu, rename
  UI, read-only behavior.

Excluded: grid, toolbar, formula bar, sheet content, chartsheets, dialogs.

## 2. Verdict

The **production strip already matches upstream** in the closed core states
both sides render (default, active, hover, focus, overflow, scrolled):

- 0.00 % changed pixels for default, active, hover, focus, overflow and
  scrolled across 1440/390/touch and light/dark (the only exception is 390-touch
  hover at 0.08–0.10 %, antialiasing).
- Same 57 px / 67 px strip, 223 px / 1211 px list, 32 px / 36 px tabs.

The real findings are boundary conditions, not resting visuals:

- **S1 one sheet:** upstream renders **no strip** (`sheets.length <= 1`); the
  subject renders a 57 px strip with one tab when
  `showSheetTabs && controller.tabs.length > 0`.
- **S2 active-end:** reference shows its transient horizontal scrollbar after
  clicking an offscreen last tab (1.4 % desktop, 0.3 % mobile); the subject
  deliberately hides scrollbars (`scrollbar-width: none`).
- **S3 extensions:** drag/reorder, actions, hidden/unhide, context menu and
  read-only controls are subject-only product capabilities with no upstream
  counterpart.
- **S4 preview:** upstream's 220-wide, measured 140.72-high card after 500 ms works; the subject's
  fake-controller harness has no thumbnails, so production preview is unknown.
- **S5 active mechanism:** upstream uses an absolute indicator; subject paints
  the active trigger directly. Pixels are identical. L1's vendored reference
  also paints the trigger, so its 24/24 cannot discriminate this difference.

The old L1 **24/24** result is true but only covers closed default/hover/focus.
Its fixture is deliberately short so overflow never occurs, and the route atlas
only has default screenshots. Neither can see S1–S4.

## 3. Corpus

### 3.1 Upstream and shared primitives

| File | Lines | sha | Read |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/components/extend/xlsx-viewer.tsx` | 1845 | `109f86f37537` | Full |
| `tools/extend-reference/src/upstream/components/extend/xlsx-editor.tsx` | 2836 | `e76641b77712` | Tabs import/use; full in #269 |
| `tools/extend-reference/src/upstream/components/ui/tabs.tsx` | 11 | `34f80b2e2f68` | Full |
| `tools/extend-reference/src/upstream/registry/new-york-v4/ui/tabs.tsx` | 91 | `cdfbe792fb17` | Full |
| `tools/extend-reference/src/upstream/components/ui/scroll-area.tsx` | 117 | `1a035c0fa627` | Full |
| `tools/extend-reference/src/vendor/extend/xlsx-sheet-tabs.tsx` | 103 | `547d02522446` | Full (L1 reference) |
| `tools/vue-reference/src/surfaces/XlsxSheetTabsSurface.vue` | 30 | `0069ffd8cf51` | Full (L1 subject) |
| `packages/vue-xlsx/src/components/XlsxSheetTabs.vue` | 1478 | `6e1c13b3f349` | Full |
| `packages/vue-xlsx/src/components/XlsxViewer.vue` | 1150 | `c2eb2608f40b` | Full |
| `packages/vue-xlsx/src/composables/useXlsxViewerThumbnails.ts` | 638 | `51e8adbadc99` | Preview path 1–180, 586–638 |
| `packages/office-interaction/src/i18n.ts` | 5425 | `61a781ea46d8` | `xlsx.sheetTabs` en/zh |
| `tools/extend-reference/public/fixtures/xlsx-editor-study.xlsx` | 8206 B | `2e362ba35196` | 3-sheet reference fixture |
| `tools/extend-reference/public/fixtures/xlsx-tabs-overflow.xlsx` | 30324 B | `bf4232b2e487` | 15-sheet overflow fixture |

### 3.2 Primitive behavior

`BU` = `@base-ui/react/esm`, `RK` not used for this slice.

| File | Lines | sha | Role |
|---|---:|---|---|
| `BU/tabs/root/TabsRoot.js` | 268 | `f09b4dd8f1fa` | value/activation direction |
| `BU/tabs/list/TabsList.js` | 121 | `264eb820021c` | roving focus, Home/End |
| `BU/tabs/tab/TabsTab.js` | 181 | `d201af300d76` | click/focus/aria-selected |
| `BU/tabs/indicator/TabsIndicator.js` | 148 | `185434e81094` | active pill geometry |
| `BU/scroll-area/root/ScrollAreaRoot.js` | 260 | `f41490b6bcca` | overflow/scrollbar state |
| `BU/scroll-area/viewport/ScrollAreaViewport.js` | 374 | `233520888d5a` | `data-has-overflow-x`, scroll |

### 3.3 Tests, fixtures, old evidence

| Corpus | Count | Notes |
|---|---:|---|
| `tests/component/xlsx-sheet-tabs.test.mjs` | 574 lines | roving focus, overflow #191, scroll |
| `tests/component/xlsx-sheet-order.test.mjs` | 808 lines | reorder API + drag/drop tests |
| `tests/component/xlsx-sheet-visibility.test.mjs` | 643 lines | hidden tabs, context menu |
| `tests/component/xlsx-sheet-rename.test.mjs` | 586 lines | inline rename, validation |
| `tests/component/xlsx-viewer-tab-surface.test.mjs` | 469 lines | viewer events/controlled index |
| `tests/component/xlsx-office-chrome.test.mjs` | 661 lines | shared chrome structure |
| `tests/visual/extend/xlsx-sheet-tabs` | 24 PNG | 3 states × 4 viewports × 2 themes |
| L1 manifest entry | 1 | default/hover/focus; short fixture |
| `tools/parity-fixtures/fixtures.json` | 495 | `xlsxSheetTabs` names |
| `docs/assets/visual-audit/242/xlsx` | 31 files | 6 default full-page captures |
| new tabs captures | 162 | 14 states × axes; ref 48 / subject 78 / spec 36 |

`xlsx-editor.tsx` was read fully in the #269 worktree; this slice re-read its
`WorkbookSheetTabs` import and surface (`:65, :2541`) and did not need its
toolbar internals. `useXlsxViewerThumbnails` was read around its public
interface and prefetch entry; the full paint path is not part of this slice.

## 4. Pass notes

### Pass 1 — structure

Upstream tabs live inside `XlsxWorkbookSurface`:
`XlsxViewer` grid + `<WorkbookSheetTabs workbookIdentity>` (`:1485`).
`WorkbookSheetTabs` reads `useXlsxViewer()` and delegates to
`WorkbookSheetTabsInner` (`:1100-1120`). The inner component owns preview state,
scroll refs and thumbnail URLs (`:1122-1310`), returns `null` for <=1 sheet
(`:1297`), and renders `Tabs` → `ScrollArea` → `TabsList` → triggers
(`:1306-1340`).

L1 replaces the primitives with static markup (`xlsx-sheet-tabs.tsx:1-103`).
The subject reimplements the strip in one 1478-line SFC: template 1–290,
state/handlers 292–1119, styles 1121–1478.

### Pass 2 — state and events

Upstream state: active index (Tabs value), hover preview index/position,
thumbnail URLs, scroll viewport. Interactions: tab activation, hover 500 ms,
preview close 80 ms, focus/roving through Base UI, scroll/overflow.

Subject adds: active/focus roving, preview timers (same 500/80), rename draft,
context menu, unhide submenu, drag source/slot, overflow measurement, error
bubbles. The handlers are at `:552-835` (focus/click/rename/context/keyboard),
`:617-680` (drag), `:863-934` (visibility/add/remove), `:955-1010` (overflow).

### Pass 3 — layout

The strip is `border-t bg-muted/40 px-3 py-2`; viewport 40/50 with `pb-3.5`;
list 2 px gap/padding; triggers 36/32 with 9 px inline padding, radius 8,
max-width 192; active background + shadow; hover muted; focus ring 2.

Measured: strip 57 closed / 67 overflow; list 223 (3 tabs) / 1211 (15);
viewport 40 / 50; tab 32 desktop / 36 below 640. Both sides match.

The subject's active trigger paints its own background; upstream uses the
Base UI indicator. Pixel output is identical (S5).

### Pass 4 — tests, stories, old audits

Component tests cover roving focus, Enter/Space, Ctrl+PageUp/Down, overflow
re-measure after fonts, drag/reorder/escape, hidden/unhide, context menu, rename
and controlled index. L1 captures only default/hover/focus. The atlas only has
default route captures; tabs band residual 0.12/0.15 % is attributed to glyphs.

The fixture note is decisive: names are kept short “so the strip stays inside a
390px viewport”; overflow was never part of L1.

### Pass 5 — runtime

162 captures cover 14 states. Core states are pixel-identical; active-end
isolates the scrollbar; single-sheet exposes the null-strip branch; subject-only
states are captured for the extension model. Preview is reference-only because
the fake controller has no thumbnails.

### Pass 6 — correction

Three harness mistakes were corrected:

- The subject route initially lacked the preflight, so `box-sizing` made the
  strip 71 px instead of 57; importing the shared preflight restored exact
  parity.
- The tabs controller was wrapped in `reactive()` after creation, so its
  closure mutated the raw object and clicks did not update. The factory now
  returns a reactive controller.
- The overflow workbook and spec font path were fixed; spec text widths and
  390 stage now match.

## 5. Vocabulary

`WorkbookSheetTabs`, `WorkbookSheetTabsInner`, `Tabs`, `TabsList`,
`TabsTrigger`, `TabsIndicator`, `ScrollArea`, `scroll-area-viewport`,
`data-has-overflow-x`, `activeSheetIndex`, `activeTabIndex`, `tab`, `trigger`,
`sheet tab strip`, `segmented list`, `active pill`, `preview card`,
`sheet tabs`, `hidden tab`, `unhide`, `tab menu`, `drop indicator`.

Not imposed: "ribbon tab", "browser tab", "header".

## 6. State graph

### 6.1 Entities

```
SheetTabStrip (57 / 67)
├─ ScrollArea viewport (40 / 50, overflow-x)
│  └─ TabList (bg-muted, p2, radius10)
│     └─ Tab × n (36/32, max192)
│        └─ label
├─ Preview card (220 wide; measured 140.72 high, hover only)
└─ Subject extensions
   ├─ Nav prev/next, add/remove
   ├─ Hidden tab + eye
   ├─ Context menu + unhide submenu
   ├─ Drag wrapper + 2 px drop indicator
   └─ Inline rename input
```

### 6.2 States with evidence

| State | Evidence | Result |
|---|---|---|
| default | `xlsx-viewer.tsx:1306-1340`; `default.png` | 3 tabs, active Assumptions; 0.00 % |
| active | Base UI `TabsTab`, indicator; `active.png` | P&L active; 0.00 % |
| active-end | `:1316-1320`; `active-end.png` | last tab + scroll; ref transient scrollbar, 1.4 % |
| hover | `:1185-1230`; `hover.png` | full muted-foreground: light darkens, dark lightens; 0.00 % |
| preview | `:1148-1282`; `preview.png` | 220-wide, measured 140.72-high card after 500 ms; ref only |
| focus | `registry/new-york-v4/ui/tabs.tsx:68` + `XlsxSheetTabs.vue:1275-1278`; `focus.png` | 2 px ring; 0.00 % |
| overflow | `:1316-1320`; `overflow.png` | 15 tabs, strip 67; 0.00 % |
| scrolled | capture scrollLeft 35; `scrolled.png` | settled end; 0.00 % |
| drag | `XlsxSheetTabs.vue:629-680`; `drag.png` | subject only; indicator/drag opacity |
| actions | `:9-19,128-164`; `actions.png` | subject only; 4 controls |
| hidden | `:88-115,863-904`; `hidden.png` | subject only; italic 55 % + eye |
| single-sheet | `xlsx-viewer.tsx:1297`; `single-sheet.png` | ref none, subject one tab |
| context-menu | `XlsxSheetTabs.vue:771-782,192-287`; `context-menu.png` | subject only; 5 items |
| read-only | `:325-331`; `read-only.png` | subject only; default visuals |

Axes: 1440/390, light/dark, pointer/touch. Dark and mobile are not states.

### 6.3 Transitions

| From | Event | To | Evidence |
|---|---|---|---|
| tab | click | active tab | Base UI `TabsTab`; subject `:572` |
| tab | hover | hover + preview timer | `:1185-1230`; subject `:469-498` |
| tab | hover leave | preview closes after 80 ms | `:1218-1234` |
| tab | focus | roving tabstop | Base UI list; subject `:513-550` |
| tab | Arrow/Home/End | move focus only | subject `:784-835` |
| tab | Enter/Space | activate | subject `:819-827` |
| strip | overflow | viewport 40→50 | L1 `:36-54`; subject `:961-1010` |
| strip | active tab changes | scroll into view | subject `:1083-1088` |
| tab | context menu | menu at pointer | subject `:771-782` |
| menu | Hide/Unhide | visibility | subject `:863-904` |
| tab | dragstart/dragover/drop | reorder | subject `:629-680` |
| tab | drag + Escape | cancel | subject `:610-621` |
| menu | Rename | inline input | subject `:718-757` |
| viewer | Ctrl+PageUp/Down | tab switch | `XlsxViewer.vue:816-827` |
| workbook | one sheet | no strip | `xlsx-viewer.tsx:1297` |

## 7. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "L1 tabs covers the strip state model." | 3 closed states, short fixture, no overflow/preview/active-end. | manifest; `fixtures.json` note |
| "24/24 means all tab states pass." | It means three closed states. | 24 PNG inventory |
| "The strip is static markup." | Hover preview, overflow measurement, roving focus all stateful. | `xlsx-viewer.tsx:1148-1367` |
| "The active tab uses a background in upstream." | Upstream is transparent + absolute indicator; subject uses background. Pixels identical. | `tabs.tsx:49-57`; metrics |
| "Overflow changes tab size." | Only viewport/list height changes 40→50 and strip 57→67. | metrics |
| "A one-sheet workbook shows one tab." | Upstream returns `null`. | `xlsx-viewer.tsx:1297` |
| "Scrollbars look the same." | Subject hides them; active-end exposes reference transient bar. | `XlsxSheetTabs.vue:1138-1163`; S2 |
| "Touch makes tabs larger." | 390 mouse/touch both 36 px; no coarse rule. | metrics |
| "The subject preview is broken." | Harness controller has no thumbnails; production path not exercised. | S4 |
| "Drag is upstream behavior." | Upstream has no drag; subject adds it. | `xlsx-viewer.tsx:1306-1340`; subject `:629-680` |
| "Dark/390/touch are states." | They are capture axes. | harness |

## 8. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| Subject preview with real workbook | Fake controller has no thumbnails. | unknown |
| Chartsheet tab | Modelled in source/tests; reference fixture used here has worksheets only. | unknown |
| Inline rename/error | Modelled in source/tests; not captured visually. | unknown |
| Unhide submenu | Modelled in source/tests; not captured. | unknown |
| Menu keyboard/typeahead | Behavior tested, no screenshots. | partial |
| Real pointer drag | Synthetic DragEvent. | partial |
| Reference read-only | No reference state. | N/A |
| Transient scrollbar timing | `active-end` captures one moment. | partial |
| 390 touch hover 0.1 % | Antialiasing, not localized further. | accepted |
| Independent second reader | Not performed. | **not done** |

## 9. What old L1/atlas missed

1. **Overflow.** L1 fixture tabs are short enough to fit 390; the 50 px
   viewport and 67 px strip never appear.
2. **Active switch / active-end.** L1 default always has the first tab active;
   it never clicks a tab or scrolls to an offscreen last tab.
3. **Preview.** Hover L1 captures immediately; the 500 ms card is absent.
4. **One-sheet null.** No one-sheet fixture/state.
5. **Extensions.** Drag, actions, hidden, context menu and read-only have no
   reference or L1 surface.
6. **Transient scrollbar.** The route residual 0.12/0.15 % in the tabs band was
   treated as glyph AA; it cannot capture an interaction scrollbar.
7. **Active indicator mechanism.** Pixel parity hides the subject's direct
   background vs upstream indicator, which matters to implementers.

## 10. Method assessment

**What worked**

- Module-graph reading found the one-sheet null branch and the preview timers,
  not just the visible strip.
- The full-editor reference route made overflow, preview and scroll behavior
  observable without rebuilding a fake upstream.
- The subject route needed the shared preflight and a reactive tabs controller;
  both mistakes surfaced as immediate geometry/click failures.
- The core subject strip is pixel-identical, so the spec can focus on the
  actual boundary conditions (S1/S2) instead of chasing resting CSS.

**Cost**

- `xlsx-viewer.tsx` (1845) + `XlsxSheetTabs.vue` (1478) + tests (3000+ lines)
  dominate the read.
- Reference preview required a real workbook and a 500 ms wait; subject preview
  remains unverifiable with a fake controller.
- The active-end scrollbar is timing-sensitive; the settled state is the stable
  acceptance target.

**Stop condition**

- G0 corpus: satisfied for the tab strip; chartsheet/rename visuals named.
- G1 model: all captured states have source + runtime evidence; independent
  reader not done.
- G2 spec: 0.05–0.33 % changed pixels across six settled states; preview and
  extensions are outside the prototype.
- G3/G4 not attempted. No product code changed.

## 11. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"

node tools/tabs-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark

node tools/tabs-study/compare.mjs
```

## 12. Evidence index

| Artifact | Link |
|---|---|
| reference default | [default.png](xlsx-tabs-study/captures/reference/1440x900/light/default.png) |
| subject default | [default.png](xlsx-tabs-study/captures/subject/1440x900/light/default.png) |
| spec default | [default.png](xlsx-tabs-study/captures/spec/1440x900/light/default.png) |
| preview | [preview.png](xlsx-tabs-study/captures/reference/1440x900/light/preview.png) |
| overflow | [reference](xlsx-tabs-study/captures/reference/1440x900/light/overflow.png) / [subject](xlsx-tabs-study/captures/subject/1440x900/light/overflow.png) |
| active-end | [reference](xlsx-tabs-study/captures/reference/1440x900/light/active-end.png) / [subject](xlsx-tabs-study/captures/subject/1440x900/light/active-end.png) |
| drag | [subject](xlsx-tabs-study/captures/subject/1440x900/light/drag.png) |
| actions | [subject](xlsx-tabs-study/captures/subject/1440x900/light/actions.png) |
| hidden | [subject](xlsx-tabs-study/captures/subject/1440x900/light/hidden.png) |
| single-sheet | [subject](xlsx-tabs-study/captures/subject/1440x900/light/single-sheet.png) |
| context menu | [subject](xlsx-tabs-study/captures/subject/1440x900/light/context-menu.png) |
| comparison | [comparison.md](xlsx-tabs-study/captures/comparison.md) |
| gap report | [gap-report.md](xlsx-tabs-study/gap-report.md) |
| spec | [spec.md](xlsx-tabs-study/spec.md) |
