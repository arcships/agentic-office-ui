# PPTX viewer chrome learning — #281 Phase 2

Status: **study complete for the PPTX viewer chrome; implemented in #283**
([implementation-283.md](pptx-chrome-study/implementation-283.md)).
Worktree `/tmp/b281`, branch `study/281-pptx-chrome`, base `8953833e`.

Follows the #264 full-corpus/state/spec method.

| Artifact | Purpose |
|---|---|
| [pptx-chrome-study/README.md](pptx-chrome-study/README.md) | build/capture/compare |
| [pptx-chrome-study/spec.md](pptx-chrome-study/spec.md) | semantic tree, constraints, states |
| [pptx-chrome-study/gap-report.md](pptx-chrome-study/gap-report.md) | measured deltas, old-audit gaps |
| `tools/pptx-chrome/spec/index.html` | simplified toolbar prototype |
| `tools/extend-reference/src/study/PptxViewerStudy.tsx` | reference route |
| `tools/vue-reference/src/study/PptxViewerStudy.vue` | subject route |
| `tools/pptx-chrome/capture.mjs` | 102-capture matrix |
| `docs/testing/pptx-chrome-study/captures/` | captures, comparison, evidence |

## 1. Scope

The slice is the PPTX **viewer chrome**:

- 48 px toolbar: thumbnail toggle, previous, Slide N of M, next; zoom out /
  104 px zoom select / zoom in; actions trigger;
- zoom Select open state;
- actions menu (reference Download/Upload; subject six commands);
- thumbnail rail open/closed, cards, active row;
- slide-number edit state;
- subject notes/presenter, sorter and present entry;
- dark, 390 and touch.

Excluded: slide rendering correctness, playback animation/transition content,
file pickers, link-menu actions, full annotation surfaces.

## 2. Verdict

The resting toolbar is **near parity**:

- 1200×48 at 1440; 342×89 at 390; exact control positions within 1–2 px.
- Default changed pixels: 0.36 / 0.39 % desktop, 0.88 / 0.95 % at 390.
- Zoom popup: same 123×374 / 134×426 geometry and 13 options; the whole `zoom-open` clip is 1.30 % because the popup sits over slide body content. No isolated popup diff is recorded.
- Focus: ring on both; reference adds a tooltip (0.54–1.80 % vs default).
- Slide-number edit: 0.72–1.86 %.

The real deltas are outside the resting row:

- **Touch:** reference 89 px toolbar/32 px controls; subject 113 px/44 px visual
  controls. The subject's coarse CSS changes layout; upstream only expands an
  invisible hit target.
- **Thumbnail rail:** reference 159-wide rail with 143×111 cards; subject
  160-wide with 143×119 cards. The 8 px card delta accumulates; sidebar diff is
  1.53–1.56 % desktop, 2.57–5.83 % at 390, 4.33–16.75 % touch.
- **Actions menu:** reference 176×66 with Download/Upload; subject 176×196 with
  six commands. This is a deliberate extension, not a parity failure.
- **Notes/sorter/present:** no upstream layout; subject-only, 300×660 presenter
  rail, 1200×660 sorter, full-stage present mode.

L1 `pptx-toolbar` (40/40) and `pptx-sorter` (24/24) are valid closed surfaces,
but neither opens the zoom/actions menu nor measures the viewer sidebar.
`pptx-presenter` is unreachable. The old route audit had no committed state
matrix. The simplified toolbar spec renders at **0.47–3.06 %** on all six axes.

## 3. Corpus

### 3.1 Upstream and L1

| File | Lines | sha | Read |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/components/extend/pptx-viewer.tsx` | 1420 | `20716f470e2b` | Full |
| `tools/extend-reference/src/vendor/extend/pptx-toolbar.tsx` | 196 | `47b4ae76822d` | Full (L1 reference) |
| `tools/extend-reference/src/vendor/extend/pptx-slide-card.tsx` | 75 | `cab412599de9` | Full (L1 card) |
| `tools/vue-reference/src/surfaces/PptxToolbarSurface.vue` | 53 | `55a3f9513084` | Full |
| `tools/vue-reference/src/surfaces/PptxSorterSurface.vue` | 97 | `bc243843ac05` | Full |
| `.../upstream/components/ui/button.tsx` | 98 | `49595ae35af6` | Button |
| `.../upstream/registry/new-york-v4/ui/select.tsx` | 283 | `d75041ba5a6e` | Select |
| `.../upstream/registry/new-york-v4/ui/dropdown-menu.tsx` | 347 | `083db3bef132` | Actions menu |

### 3.2 Subject

| File | Lines | sha | Read |
|---|---:|---|---|
| `packages/vue-pptx/src/PptxViewer.vue` | 1870 | `1c32eaf32ca4` | Full template/state; styles via style.css |
| `packages/vue-pptx/src/PptxViewerToolbar.vue` | 963 | `5769d541d8a2` | Full |
| `packages/vue-pptx/src/PptxStage.vue` | 915 | `2c94998f809e` | Stage/zoom context |
| `packages/vue-pptx/src/PptxThumbnail.vue` | 165 | `24c68d9a17bd` | Full |
| `packages/vue-pptx/src/PptxSlideCard.vue` | 172 | `e27a96bbf046` | Full |
| `packages/vue-pptx/src/PptxPresenterPanel.vue` | 91 | `35f37747586d` | Full |
| `packages/vue-pptx/src/PptxLinkMenu.vue` | 68 | `627591f8d2ab` | Full |
| `packages/vue-pptx/src/style.css` | 515 | `d19f8d0351ec` | Full |
| `packages/vue-pptx/src/i18n.ts` | 34 | `fd0955bb436c` | Full |
| `apps/demo/src/pages/PptxViewerPage.vue` | 121 | `deb1d2b9c926` | Full |
| `packages/vue-ui/src/components/ui/OfficeIconButton.vue` | 75 | `ad64926aa4b9` | Controls |
| `packages/vue-ui/src/components/ui/OfficeSelect.vue` | 461 | `4ba538bf7cc4` | Zoom menu |
| `packages/vue-ui/src/components/ui/OfficeDropdownMenu.vue` | 160 | `e43c866d00ce` | Actions/link menu |
| `packages/vue-ui/src/components/ui/OfficeCard.vue` | 52 | `30169f405d60` | Presenter |
| `packages/vue-ui/src/components/ui/OfficeScrollArea.vue` | 73 | `e983f9764f18` | Presenter |
| `packages/vue-ui/src/components/ui/OfficeSkeleton.vue` | 33 | `6a95359ec91c` | Thumbnail loading |
| `packages/vue-ui/src/components/ui/OfficeBadge.vue` | 46 | `21cab779d1bf` | Hidden badge |

### 3.3 Tests/docs/evidence

| File | Lines | sha |
|---|---:|---|
| `tests/component/pptx-preview.test.mjs` | 1385 | `fe72889f1973` |
| `tests/component/pptx-slide-sorter.test.mjs` | 245 | `613f212dbf4e` |
| `tests/component/pptx-presenter-view.test.mjs` | 431 | `f278d6fbe261` |
| `tests/component/pptx-context-menu.test.mjs` | 137 | `2d633878d425` |
| `tests/component/pptx-hyperlinks.test.mjs` | 525 | `9f7d392caaca` |
| `docs/components/pptx-chrome.md` | 265 | `d3390d9e5d4b` |
| `docs/testing/route-references-215.md` | 53 | `1871b79c49bc` |
| L1 `pptx-toolbar` | 40 PNG | 5 states × 4 viewports × 2 themes |
| L1 `pptx-sorter` | 24 PNG | 3 states × 4 viewports × 2 themes |
| new chrome captures | 102 | 9 states; ref 36 / subject 54 / spec 12 |

Fixture: `pptx-viewer.pptx`, 15533 bytes, sha `09f1dfebf704`, 3 slides.

## 4. Pass notes

### Pass 1 — structure

`PptxViewerPreview` (`pptx-viewer.tsx:941-1420`) owns toolbar, sidebar state,
active slide, zoom, loading/error, and renders `ReactPptxViewer` with its toolbar
disabled. `PptxToolbar` (`:386-599`) is one flex-wrap row: leading toggle,
previous, slide-number control, next; trailing zoom cluster + optional toolbar
actions + Download/Upload dropdown. The sidebar rail (`:601-926`) virtualizes
source-estimated 112 px thumbnails (measured card 143×111; subject 143×119) and follows active slide after a 250 ms debounce.

Subject `PptxViewer.vue` composes toolbar, optional search bar, sidebar, stage,
sorter, presenter rail, link menu and playback footer. `PptxViewerToolbar.vue`
implements the same row plus a six-command actions menu. `PptxThumbnail.vue` and
`PptxSlideCard.vue` implement the rail and sorter cards.

### Pass 2 — state and events

Reference state: active slide, zoom level/resolved zoom, sidebar open, slide
count/loading, download preparing. Controls: toggle sidebar, previous/next,
slide-number edit, zoom select/±, download/upload. No notes/sorter/present.

Subject adds `viewMode` single/sorter, presentation mode, notes/presenter rail,
fullscreen, search bar and link context menu. The actions menu is the single
entry point for those extras. Read-only is inherent (viewer).

### Pass 3 — layout

Toolbar 48 px desktop, 89 px at 390; padding 8/12, gap 8, group gap 4,
separators 1×16 with 4 px margins, controls 28/32. Leading page-number control
is 25/26 px; zoom select 104; actions 28/32.

Rail 160 px (159 content + border), 660/619 high; card 143×111 reference
(143×119 subject), active row accent. At 390 the toolbar wraps to two rows; the
rail remains vertical.

Touch reference keeps 32 px controls; subject uses 44 px visual controls and a
113 px toolbar.

### Pass 4 — tests and old audits

L1 toolbar: 40 cases, default/hover/focus/active/disabled, closed actions menu.
L1 sorter: 24 cases, card anatomy only. `pptx-presenter` unreachable. Component
tests cover preview, sorter, presenter, context menu and hyperlinks, but not
viewer chrome pixels. `pptx-chrome.md` is the product contract; route #215 has
no committed state matrix.

### Pass 5 — runtime

102 captures cover 9 states. Resting toolbar/zoom are near/exact; actions menu,
rail/card, touch and subject-only states diverge. The spec reproduces the
closed toolbar at 0.47–3.06 %.

### Pass 6 — correction

Harness corrections:
- imported `packages/vue-pptx/src/style.css` (missing CSS initially produced a
  horizontal rail and blank stage);
- aliased `@arcships/pptx-core` and `/browser` to source; added
  `OfficeSpinner` / `isInteractiveViewerTarget` shims;
- drove subject zoom/actions with Playwright pointer events (programmatic click
  did not open the Reka Select);
- focused via keyboard Tab: reference once, subject twice (the viewer root is
  focusable first);
- split spec scoring to the closed toolbar/focus because open popups overlay
  slide content.

## 5. Vocabulary

`PptxToolbar`, `PptxSlideNumberControl`, `PptxFileActionsMenu`,
`PptxViewerToolbar`, `PptxViewer`, `PptxStage`, `PptxThumbnail`,
`PptxSlideCard`, `PptxPresenterPanel`, `thumbnail rail`, `slide card`,
`slide number`, `zoom select`, `actions menu`, `sorter`, `presenter`, `notes`,
`search bar`, `link menu`.

Not imposed: "ribbon", "deck browser", "filmstrip".

## 6. State graph

### 6.1 Entities

```
PptxViewer
├─ Toolbar (48 / 89)
│  ├─ Toggle | Prev | Slide [N] of M | Next
│  └─ Zoom − [104] + | Actions (28) → menu
├─ Thumbnail rail (160×660; cards 143×111)
├─ Stage / sorter / presenter rail
└─ Present mode (toolbar hidden; playback footer)
```

### 6.2 States with evidence

| State | Evidence | Result |
|---|---|---|
| default | `pptx-viewer.tsx:386-599`; `default.png` | ref/subject 48/89; 0.36–0.95 % |
| focus | keyboard Tab; `focus.png` | ref ring + tooltip; subject ring only |
| zoom-open | `:522-550`; `zoom-open.png` | 123×374 / 134×426; whole clip 1.30 % |
| actions-open | `:231-303`; `actions-open.png` | ref 176×66 (2); subj 176×196 (6) |
| sidebar-open | `:601-926`; `sidebar-open.png` | ref 159×660/card111; subj 160/card119 |
| slide-edit | `:305-383`; `slide-edit.png` | inline input; 0.72–1.86 % |
| notes | subject `PptxPresenterPanel.vue`; `notes.png` | 300×660 / 171×619; no ref |
| sorter | subject `PptxViewer.vue` sorter; `sorter.png` | 1200×660 / 342×619; no ref |
| present | subject actions → present; `present.png` | toolbar hidden; 1200×708; no ref |

Axes: 1440/390, light/dark, pointer/touch.

### 6.3 Transitions

| From | Event | To | Evidence |
|---|---|---|---|
| toolbar | toggle | sidebar open/closed | `:436-454`, `:1294-1331` |
| toolbar | prev/next | active slide | `:456-499` |
| toolbar | page number | edit input | `:305-383` |
| toolbar | zoom select | modes/25–400% | `:522-550` |
| toolbar | actions | Download/Upload | `:231-303`; subject `PptxViewerToolbar.vue:499-660` |
| subject actions | sorter | viewMode sorter | `PptxViewer.vue:238-286` |
| subject actions | notes | presenter rail | `:288-295`, `PptxPresenterPanel.vue` |
| subject actions | present | present mode | `PptxViewer.vue:587`, `:310-345` |
| stage | right click | link menu | `PptxLinkMenu.vue`; not captured |

## 7. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "L1 64/64 covers PPTX chrome." | Toolbar/sorter only; no open menu/sidebar/notes/present. | manifests/captures |
| "Toolbar is identical at all widths." | Page-number width 25 vs 28/26 vs 29; Next +2 px. | metrics |
| "Touch only expands hit area." | Subject visual 44 px; toolbar 113 vs 89. | metrics |
| "The thumbnail rail is identical." | 1 px width + 8 px card height. | rail metrics |
| "The actions menu is the same surface." | 2 items 66 px vs 6 items 196 px. | captures |
| "Zoom popup differs." | Same 123×374 box and 13 options; the 1.30 % whole clip includes slide body behind it. No isolated popup diff is recorded. | geometry + whole clip |
| "Sorter/presenter are upstream." | Upstream has no sorter/presenter layout. | `pptx-viewer.tsx` |
| "Default sidebar is closed everywhere." | Component default true; demo host passes false. | `PptxViewer.vue:500` |
| "Focus is identical." | Ref tooltip; subject ring only. | focus captures |
| "Dark chrome is one color." | Touch rail/card shift yields 16.75 % in dark. | dark sidebar |
| "Route #215 has state evidence." | It defines URLs; no committed matrix. | doc |

## 8. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| Toolbar hover | Not captured. | explicit unknown |
| Link context menu open | Not captured; stage right-click path. | unknown |
| Fullscreen/exit transitions | No stable capture. | unknown |
| Real touch devices | Chromium `hasTouch` only. | partial |
| Tooltip timing | Focus capture one moment. | partial |
| 12-slide rail scroll | Study fixture is 3 slides. | unknown |
| Search-open | Subject-only find bar below the toolbar; no upstream search surface; not captured. | explicit unknown |
| Disabled/loading viewer | Matrix waits for ready; L1 toolbar covers disabled only; loading surfaces are pre-chrome and timing-dependent. | explicit unknown |
| Thumbnail loading/error/hidden | L1 sorter covers card states; not viewer rail. | partial |
| Present playback content | Entry capture only; animations out of scope. | unknown |
| Independent second reader | Not performed. | **not done** |

## 9. What old route-first audits missed

1. **L1 toolbar is a closed row.** 40/40 never opens zoom Select/actions.
2. **No sidebar rail L1.** 159/160 width and 111/119 card height invisible.
3. **Sorter is a harness grid**, not a viewer surface; 24/24 does not cover
   sorter entry/virtualization.
4. **Presenter unreachable**; no reference layout.
5. **No touch visual-size audit**; docs note 113 px, but the reference stays 89.
6. **No L1 open zoom/actions captures**; the zoom popup appears only in the vendored trigger/source, not in the 40-case matrix.
7. **Default rail host ambiguity**: component true vs demo false.
8. **Focus tooltip** absent from subject, invisible to a resting screenshot.

## 10. Method assessment

**What worked**

- The full viewer route exposed the rail, sorter/presenter and actions menu that
  L1 cannot see.
- Real fixture bytes made sidebar card heights and zoom menu geometry measurable.
- Keyboard Tab gave a real focus ring; programmatic focus would have hidden it.
- The simplified toolbar spec proves the closed row is renderable at 0.47–3.06 %.

**Cost**

- 1870-line viewer + 963 toolbar + 515 CSS; PPX depends on the renderer package.
- Native touch CSS and Reka Select needed pointer-driven state setup.
- Present/sorter/notes have no reference; they are product evidence, not parity.

**Stop condition**

- Corpus: satisfied for the chrome slice; link menu/fullscreen named.
- Model: 9 states with runtime evidence; independent reader not done.
- Spec: closed toolbar 6/6 axes; open/sidebar explicitly outside the prototype.
- No product code changed; no G3/G4.

## 11. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"

node tools/pptx-chrome/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark

node tools/pptx-chrome/compare.mjs
```

## 12. Evidence index

| Artifact | Link |
|---|---|
| reference default | [default.png](pptx-chrome-study/captures/reference/1440x900/light/default.png) |
| subject default | [default.png](pptx-chrome-study/captures/subject/1440x900/light/default.png) |
| spec default | [default.png](pptx-chrome-study/captures/spec/1440x900/light/default.png) |
| focus | [reference](pptx-chrome-study/captures/reference/1440x900/light/focus.png) / [subject](pptx-chrome-study/captures/subject/1440x900/light/focus.png) |
| zoom-open | [reference](pptx-chrome-study/captures/reference/1440x900/light/zoom-open.png) |
| actions-open | [reference](pptx-chrome-study/captures/reference/1440x900/light/actions-open.png) / [subject](pptx-chrome-study/captures/subject/1440x900/light/actions-open.png) |
| sidebar-open | [reference](pptx-chrome-study/captures/reference/1440x900/light/sidebar-open.png) / [subject](pptx-chrome-study/captures/subject/1440x900/light/sidebar-open.png) |
| notes | [subject](pptx-chrome-study/captures/subject/1440x900/light/notes.png) |
| sorter | [subject](pptx-chrome-study/captures/subject/1440x900/light/sorter.png) |
| present | [subject](pptx-chrome-study/captures/subject/1440x900/light/present.png) |
| comparison | [comparison.md](pptx-chrome-study/captures/comparison.md) |
| gap report | [gap-report.md](pptx-chrome-study/gap-report.md) |
| spec | [spec.md](pptx-chrome-study/spec.md) |
