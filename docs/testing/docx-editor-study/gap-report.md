# DOCX editor chrome — subject gap report (issue #277)

> Historical study baseline. The #279 implementation supersedes the subject
> deltas below; see [implementation-279.md](implementation-279.md).

Reference: upstream `DocxEditorToolbar` in
`tools/extend-reference/src/upstream/components/extend/docx-editor.tsx:938-1869`,
full editor route with the 9-page fixture.

Subject: `DocxToolbar.vue` inside `DocxEditor.vue`, production source.

Stage is 1200 px at 1440 and 342 px at 390 (24 px page padding), DPR 2. All
numbers are CSS px (image px ÷ 2).

## 1. Core parity

| State | Cases paired | Same size | Median changed px |
|---|---:|---:|---:|
| default | 6 | 2/6 | **2.22 %** |
| focus | 6 | 2/6 | **2.37 %** |
| read-only | 6 | 2/6 | **1.70 %** |
| comments | 6 | 2/6 | **2.25 %** |
| tracked | 6 | 2/6 | **2.08 %** |
| style-preview | 6 | 0/6 | n/a (different surfaces) |

Only the two 1440 cases pair by size. At 390 the subject is 1 px taller
(700 vs 698); at 390 touch it is 218 px taller (916 vs 698). Desktop light/dark
changed-pixel ratios are 1.55–2.37 %.

The desktop chrome is therefore visually close but **not** a clean parity
result: the 1.55–2.37 % residual is structural control order/labels, not only AA.

## 2. Measured deltas

### D1. App-bar page label and action gaps

Reference app bar 44 high, formatting 81; subject 44 + 80 + 1 px shell border (page still lands at
y=165 on both). Reference "Page 1 of 9" is a **112×20 static label** (`min-w-28`, 14 px/20 px);
subject is **72×24** (14 px/24 px). Both are static text; the only differences
are the minimum width and line height. Neither exposes page-number editing.

Reference trailing actions at x=970/1023/1059/1095/1148/1184 with 8 px gaps and
separators; subject at x=998/1043/1075/1107/1152/1184 with 4 px gaps and wider
separators. Subject's Comments aria is "Comments" (reference "Show comments");
Undo/Redo have no `aria-label` at all (only `title`).

### D2. Formatting order and widths

Reference order: style 136 → font 156 → size 86 → spacing 94.
Subject order: style 134 → **spacing 60** → **font 158** → **size 60**.

Consequences:
- the style select starts at 121 vs 113 (desktop) and 129 vs 121 (390);
- line spacing is before font, 60 wide, labelled `1.00`/`1.15`/… vs reference
  94 wide, `1`/`1.15`/…;
- size is 60 vs 86; font is 158 vs 156; borders is a 146-wide native select vs
  an 87-wide icon+text button;
- zoom select is 104 vs 84 and the option set differs (60/70/80/110/120/130 vs
  50/75/90/100/110/125/150/175/200);
- subject adds Indent/Outdent, Columns, New comment, Page setup and table
  actions. Reference has none in the default formatting row.

### D3. Reference-only open surfaces

Reference Select/menu/ColorPicker states have no subject page-rendered
counterpart because the subject uses native `<select>`/`<input type=color>`:

| Reference state | Bounding box |
|---|---|
| style-open | Select 212×789 at (121,108), preview card 262×143 |
| style-preview (hover) | preview card 262×127 at (322,141) |
| font-open | Select 166×186 |
| size-open | Select 93×402 |
| spacing-open | Select 94×206 |
| highlight-open | Dropdown 176×215 |
| border-open | Dropdown 224×421 |
| text-color-open | ColorPicker 554×242 |
| zoom-open | Select 96×262, 9 options |

The subject's only page-rendered open surface is the custom style preview:
**256×352 at (113,112)**, opened on pointerenter, not by the style control.

### D4. Subject-only dialogs / find

- **Page setup**: 440×486 dialog at (500,207), backdrop, Apply/Cancel,
  paper/orientation/margins. Reference has no page-setup control.
- **Find**: 698×32 inline bar at (296,30), with query, Aa/ab.*, previous/next,
  close, replace and replace-all. Reference keeps find on the host page; its
  editor toolbar has no find slot.
- **New comment / table actions / headers-footers**: subject-only; no reference
  toolbar counterpart.
- **Read-only import**: subject disables Import in read-only; reference import
  stays enabled and only export is always enabled.

### D5. 390 layout is distributed differently

| Band | Reference | Subject |
|---|---:|---:|
| app bar | **44** (one clipped row) | **85** (actions wrap to row 2) |
| formatting | **289** (7 rows) | **248** (6 rows) |
| toolbar total | **333** | **334** |
| paper top | 373 | 374 |
| paper x | **-213** | **40** |

The totals look close, but the app bar/format split is wrong. Reference keeps
one 44 px app bar and clips Import/Download; subject wraps all actions into a
second 41 px row and removes a formatting row. Paper x differs by **253 px**:
reference lets the 816 px paper overflow the 342 px stage symmetrically
(`-213`), subject starts it at `+40` (16 body padding + offset). This confirms
the old #244 390 page-x finding in the current build.

### D6. Touch changes visual size in the subject

Reference 390 pointer and touch are identical: toolbar 333, controls 32, paper
y=373. Upstream uses an invisible `pointer-coarse:after` hit target.

Subject touch: toolbar **442**, app bar **109**, format **332**, controls
**44** visual, paper y=482. The subject's `@media (pointer: coarse)` rule sets
`min-height: 44px` on buttons/inputs/selects, which changes layout rather than
only hit area. This is the largest single divergence.

### D7. Dark theme

Both toolbars use `#0a0a0a`; the residual is 1.36–2.12 %. The subject's document
theme stays light when only `isDark` is set, so its app-bar theme button still
shows the **moon** icon; reference shows the **sun** in dark mode. Subject dark
surface/profile is otherwise close.

### D8. Comments/tracked

Review fixture (`review-threads.docx`, 1 page):
- reference Comments active uses `Comment01Icon` and aria "Show comments";
- subject uses a sticky-note icon and aria "Comments";
- tracked changes active state is present on both; subject's icon/order differs.
The captures show toolbar state only; the annotation gutter is outside the clip.

### D9. Focus

Reference focuses Bold with a 2 px ring and a "Bold" tooltip below; subject
focuses the same button with its own ring. The subject has no tooltip on focus
(`title` only), so the focus state is not equivalent.

### D10. Style preview is a different interaction

Reference opens a Select list (212×789) and a 262-wide card to the right.
Subject opens a 256×352 listbox under the picker on pointerenter. The subject
preview is useful, but it is not the reference state and cannot be compared as
one.

## 3. What the old audits missed

### L1 `docx-toolbar` is not the editor bar

The 32 L1 captures (`default`, `hover`, `focus`, `disabled` × 4 viewports ×
2 themes) are the **viewer** row: thumbnails toggle, Page/of N, zoom cluster,
closed `⋯` actions. It is `DocxViewerToolbar`, built from
`docx-viewer.tsx`, not `DocxEditorToolbar`.

Therefore the 24/24 or 56/56-style pass does not measure any editor control:
no app-bar theme/tracked/comments/read-only/import/export, no formatting row,
no page setup, no style preview, no open Select/menu/ColorPicker.

### Story captures are subject baselines, not reference parity

`tests/baseline/visual/docx-stories/editor-*.webp` shows the **demo page** plus
an older subject editor toolbar with host controls (Edits, Comments, Accept all,
Reject all, New, Import/Export text). Those are product baselines; they do not
compare the upstream `DocxEditorToolbar`.

The story doc records editor 1440 as 117 px and editor 390 as 346 px; the pinned
reference measured here is **125 px** and **333 px**. Those numbers are not
upstream evidence.

### Route-first #244 found the right questions, not the state evidence

`docs/testing/route-docx-244.md` correctly inventoried the upstream action set,
the subject's extras and the 390 page-x divergence. It has no committed editor
captures (the six route PNGs were PR evidence), no open menus, no dialogs and no
read-only/touch state matrix.

At this 1200-wide stage the default page x is aligned at 1440 (216/216), so the
old 295-vs-253 page-x claim cannot be reproduced without the old 1406/sidebar
setup. The 390 divergence remains (-213 vs 40). The old audit also predates the
current subject additions: page setup, New comment, Columns select, table
actions and the custom find bar.

## 4. Spec validation

The simplified reference chrome matches all six axes:

- default: 6/6 same size, median **1.51 %** (1.03–1.99 %);
- focus: 6/6, median **1.62 %** (1.13–2.12 %);
- read-only: 6/6, median **1.31 %** (0.75–1.51 %);
- overall **0.75–2.12 %**.

This proves the measured reference model (44+81 bands, 28/32 controls, group
order, 390 wrapping) is renderable without the real editor. It does **not**
validate the subject.

## 5. Recommendations (study only)

1. Decide whether editor chrome parity is required. If yes, the subject needs
   the reference app-bar/formatting order and widths, not just CSS polish.
2. Fix the 390 split before pixel tuning: one 44 px app bar with clipped
   trailing actions, 289 px seven-row formatter, paper x=-213.
3. Remove visual 44 px growth on coarse pointers; keep hit targets invisible.
4. Decide whether page setup/find/comments authoring are host chrome or editor
   chrome. Reference has none of them in the toolbar.
5. Keep native selects only if open-state parity is explicitly out of scope.
6. Normalize the 112×20 page label (`min-w-28`, leading 20) if label alignment matters.
7. Capture real annotation gutters and link editor/import pickers before
   changing them.

## 6. Unknowns

- Open native select/color popups are OS-rendered and not captured.
- Real pointer/touch device behavior beyond Chromium `hasTouch`.
- Full annotation gutter/cards for comments/tracked (review fixture 1 page).
- Link editor popup (reference floating URL input; subject `window.prompt`).
- Import file-picker/loading and export download states.
- Chartsheet/document theme state when only shell `isDark` is passed.
- Page x at 1406 with sidebar open (old #244 setup).
- Toolbar hover states are **not captured**; explicit unknown.
- Independent second reader: not done.
