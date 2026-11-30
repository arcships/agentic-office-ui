# PPTX viewer chrome — subject gap report (issue #281)

> Historical study baseline. The #283 implementation supersedes the subject
> deltas below; see [implementation-283.md](implementation-283.md).

Reference: upstream `PptxViewerPreview` / `PptxToolbar` in
`tools/extend-reference/src/upstream/components/extend/pptx-viewer.tsx:386-1420`.

Subject: `PptxViewer.vue`, `PptxViewerToolbar.vue`, `PptxThumbnail.vue`,
`PptxStage.vue`, `PptxPresenterPanel.vue`.

Stage 1200 px at 1440, 342 px at 390; DPR 2. All sizes are CSS px.

## 1. Core parity

| State | Cases paired | Same size | Median changed px |
|---|---:|---:|---:|
| default | 6 | 4/6 | **0.88 %** |
| focus | 6 | 4/6 | **1.60 %** |
| zoom-open | 6 | 4/6 | **1.30 %** |
| slide-edit | 6 | 4/6 | **1.71 %** |
| sidebar-open | 6 | 6/6 | **4.33 %** |
| actions-open | 6 | 0/6 | menu size differs |

Desktop default is 0.36 % light / 0.39 % dark. 390 default is 0.88 / 0.95 %.
Touch default/focus/zoom/slide-edit do not pair by size; touch sidebar does
(4.33 % light / 16.75 % dark).

The resting toolbar is very close. The mismatches are localized:

- page-number button is 25 px in the reference and 28 px in the subject
  (26 vs 29 at 390), moving Next by 2 px;
- focus ring is present on both, but the reference also shows its
  "Toggle thumbnails" tooltip; the subject has no tooltip on focus;
- sidebar/card and actions-menu dimensions are not.

## 2. Measured deltas

### D1. Toolbar is nearly exact except page-number width

Reference desktop: 1200×48, controls 28, page control 25, next x201, zoom x1031,
actions x1184. Subject: same 1200×48/28, page control 28, next x199 (desktop)
and x208 vs 210 at 390. The difference is the page-number button's horizontal
padding; the rest of the leading cluster matches.

At 390 both toolbars wrap to **89 px**, rows at y32 and y72. Positions are within
1–2 px. This is the strongest parity state in the slice.

### D2. Touch changes visual size only in the subject

Reference 390 touch: toolbar **89**, controls **32**, rows y32/y72, identical to
pointer 390. Subject touch: toolbar **113**, controls **44**, rows y32/y84, zoom
row at y90. The subject's coarse-pointer rule sets visual `min-height: 44px` on
buttons/inputs/selects; upstream expands only an invisible `pointer-coarse:after`
hit target.

Consequences: sidebar starts at y137 instead of 113, stage is 595 instead of 619
high, and touch zoom/actions popups sit 24–30 px lower. Touch sidebar diff rises
to 16.75 % in dark.

### D3. Thumbnail rail: 1 px wider, cards 8 px taller

Reference rail: 159 content + 1 border at y72, 660 high (619 at 390).
Subject rail: 160 outer, 660 high. Reference slide card is 143×111; subject
143×119. The 8 px height delta accumulates down the rail (rows at 84/203/322
reference vs 84/203/323 subject; active backgrounds extend lower).

At 1440 the rail diff is 1.53 % light / 1.56 % dark. At 390 it is 2.57 / 5.83 %;
touch is 4.33 / 16.75 %. The stage behind the rail also shifts because the rail
is a flex sibling; this is a content-layout consequence, not just card chrome.

### D4. Actions menu is a subject extension

Reference `Open PowerPoint actions` menu: **176×66** with two items
(Download, Upload). Subject: **176×196** with six items:

- Single slide view (checked)
- Slide sorter
- Present
- Speaker notes
- Fullscreen
- Search slides

The menu geometry, 176 width and 28 px items match; the content is intentionally
different. There is no reference sorter/notes/present/fullscreen/search surface
in the pinned viewer; the subject must be accepted as an extension.

### D5. Zoom menu is the same surface

Reference and subject zoom Select are both **123×374** at 1440 and **134×426**
at 390, with the same 3 modes + 10 percentages. The whole `zoom-open` capture is
1.29 % because the popup sits over slide body pixels. No isolated popup pixel
comparison is recorded; the conclusion rests on the box, the 13 options and the
whole-clip 1.29–1.30 % result.

### D6. Slide-number editing state

Both open an inline input. Desktop diff 0.72 / 0.79 %; 390 1.71 / 1.86 %
(light/dark). The subject input is slightly wider at 390 (29 vs 26 px control).
Touch pairs fail by size because the subject control is 44 px.

### D7. Subject-only notes/sorter/present

The upstream viewer has no presenter, sorter or notes layout.

- **notes**: presenter rail 300×660 at 1440, 171×619 at 390; card, notes and
  timer. No upstream counterpart.
- **sorter**: 1200×660 grid (3 columns at 1440; 342×619 at 390). No upstream
  sorter grid; only the sidebar card anatomy is upstream.
- **present**: toolbar hidden, stage fills 1200×708, playback controls at the
  bottom. No upstream presentation chrome.

These are product extensions, not parity failures. They need their own reference
spec (#183) and visual acceptance.

### D8. Default sidebar state

Production `PptxViewer` defaults `defaultSidebarOpen: true`; the demo host passes
`false`, matching the reference route. The study therefore uses the closed
default. If a host omits the prop, the subject opens a rail the reference does
not show.

### D9. Focus tooltip

Reference focus on the toggle shows a tooltip ("Toggle thumbnails") beneath the
button, clipped by the 64 px capture. Subject focus shows the ring only; its
`OfficeIconButton` has no tooltip. This accounts for most of the focus residual
(0.54–1.80 % vs default 0.36–0.95 %).

### D10. Dark

Resting toolbar dark diff is 0.39 % desktop / 0.95 % at 390. Dark sidebar is
1.56 % desktop, 5.83 % at 390, 16.75 % touch. The rail/card height and touch
offset dominate; popup body contrast is the second factor.

## 3. What old audits missed

### L1 toolbar/sorter are closed surfaces

`pptx-toolbar` has **40/40** cases across default/hover/focus/active/disabled,
and `pptx-sorter` has **24/24**. Both are real and valuable, but:

- the toolbar matrix never opens the zoom Select or the actions menu;
- `pptx-sorter` is a harness grid built from upstream thumbnail-card anatomy;
  it is not a viewer sorter surface;
- there is **no L1 sidebar rail** state; the 159/160 rail and 111/119 card
  difference is invisible to the 64/64 pass;
- `pptx-presenter` is `unreachable` and no L1 capture exists.

The L1 toolbar's 64 state captures also do not cover the viewer body, notes or
present mode.

### `docs/components/pptx-chrome.md` documents extensions but not as gap evidence

The doc describes the 48 px row, 89 px 390 wrap, 113 px coarse state, actions
menu, sorter, presenter and link menu. It is a product contract, not a
reference-parity report. It does not record:

- the 8 px thumbnail-card height delta;
- the 1 px rail width;
- the actions menu 66 vs 196 height (because the reference menu was not built);
- the touch visual growth vs upstream's invisible hit target.

### Route audit #215

`route-references-215.md` defines the PPTX route and flags the subject thumbnail
rail default, slide canvas margins/scale and toolbar overflow. It has no
committed matrix for zoom-open, actions-open, sidebar-open, notes, sorter or
present. The current demo passes `default-sidebar-open=false`, so the “subject
rail default” warning depends on the host prop; the component default remains
open.

### Story/route captures

No committed full-viewer state series exists. The three `visual-audit/215/pptx`
assets are issue evidence, not state coverage.

## 4. Spec validation

Closed toolbar, all six axes:

- default: 6/6 same size, median **1.44 %**, range **0.47–1.77 %**;
- focus: 6/6, median **2.56 %**, range **0.72–3.06 %**.

Open menus and the sidebar are deliberately outside the simplified prototype:
their screens are dominated by slide content, so a blank prototype would
measure content, not chrome. Their geometry and pixel evidence are in the
reference harness.

## 5. Recommendations (study only)

1. Keep the toolbar row: it is within 0.95 % at rest and 1.8 % at 390.
2. Fix the coarse-pointer rule: use invisible 44 px hit targets; keep 32 px
   visual controls and 89 px toolbar.
3. Align page-number width (25/26) and Next offset.
4. Decide the thumbnail-card height/rail width; 8 px per card is a real chrome
   difference.
5. Treat actions/notes/sorter/present as product extensions with their own
   specification (#183 for presenter), not reference parity.
6. Add a focus tooltip if reference focus feedback is required.
7. Explicitly decide the component default sidebar open vs host override.

## 6. Unknowns

- Toolbar hover states (not captured; explicit unknown).
- Link context menu (`PptxLinkMenu`) open state; not captured.
- Fullscreen/exit transitions and browser fullscreen.
- Real touch devices; Chromium `hasTouch` only.
- Focus tooltip timing outside the captured state.
- Card loading/error/hidden variants (L1 sorter covers some).
- Search-open: subject-only find bar below the toolbar; no upstream search
  surface; not captured.
- Disabled/loading viewer: the matrix waits for ready; the L1 toolbar covers
  disabled, while loading surfaces are pre-chrome and timing-dependent.
- 12-slide scroll behavior; study fixture is 3 slides.
- Present playback animation/transition content; capture shows entry only.
- Independent second reader: not done.
