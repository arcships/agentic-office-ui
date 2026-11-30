# PDF editor chrome — subject gap report (issue #285)

> Historical study baseline. The #287 implementation supersedes the subject
> deltas below; see [implementation-287.md](implementation-287.md).

Reference: upstream `PDFEditor` / `pdf-editor.tsx`; subject:
`packages/vue-pdf/src/components/PdfEditor.vue`.

Stage 1200×720 at 1440, 342×720 at 390; DPR 2. All sizes CSS px.

## 1. Core parity

| State | Cases paired | Same size | Median changed px |
|---|---:|---:|---:|
| default | 6 | 6/6 | **0.00 %** |
| focus | 6 | 6/6 | **0.39 %** |
| page-edit | 6 | 6/6 | **0.92 %** |
| mode-view | 6 | 6/6 | **0.09 %** |
| mode-sign | 6 | 2/6 | **4.77 %** |
| mode-forms | 6 | 2/6 | **2.22 %** |
| mode-redact | 6 | 2/6 | **1.75 %** |
| left-open | 6 | 6/6 | **12.39 %** |
| right-open | 6 | 2/6 | **2.34 %** |
| search-open | 0 | 0/6 | size differs |
| more-open | 0 | 0/6 | size differs |
| properties-dialog | 6 | 0/6 | card size differs |
| shortcuts-dialog | 6 | 0/6 | card size differs |

The **closed default has 0 changed pixels at the 1% fuzz threshold on all six axes**.
Focus, page edit and view mode are near parity.

## 2. Measured deltas

### D1. Default toolbar + ribbon: 0 changed at 1% fuzz

Reference and subject both measure:

- toolbar 1200×48 at 1440; 342×97 at 390;
- ribbon 1200×45 at 1440; 342×49 at 390;
- controls 28/32; page button 25/26; zoom 104; mode buttons 24/28.

Every control x/y matches within 1 px. The default capture has **0** changed
pixels at 1440, 390 and touch, light and dark. This confirms the #250 route
result and extends it to touch.

### D2. Focus adds a tooltip only in the reference

Reference keyboard focus on Pages sidebar shows a tooltip "Pages sidebar";
subject shows only the ring. Diff: 0.18/0.19 % desktop, 0.39/0.45 % at 390.
Subject page button's accessible name is `Current page. Edit page number`; the
reference is `Current page 1. Edit page number` (page number missing).

### D3. Page edit is visually near parity

The subject page control is always an `<input>` (transparent); the reference
switches a button to an input. Captures pair at 0.35/0.36 % desktop and
0.92/0.95 % at 390. The editable state is real; only the transition differs.

### D4. Left rail: same box, different content

Both rails are **224×627** at y117. Reference renders four real page thumbnails
with icon-only tab strip; subject renders text tabs (`Pages Outline Files
Organize`) and empty numbered placeholders.

Diff: 2.38/2.68 % in light, **22.10/26.40 % in dark**. The dark gap is large
because reference thumbnails keep their white page surfaces while the subject
placeholders are dark panels. This is the largest visible state gap.

### D5. Right rail: same box, different content

Both are **336×627** at y117. Reference uses icon-only tabs and an empty-state
card ("Nothing selected / Select an annotation…"). Subject uses text tabs
(`Properties Comments`) and a document-properties list (File, Pages, Mode,
Zoom, Rotation).

Diff: 1.54/3.13 % desktop. At 390 the right rail is 1 px narrower in the
reference clip (335 vs 336), so the comparison does not pair the four mobile
cases. The chrome width itself is the same token; this is a rounding/clip
difference.

### D6. Search and More popovers are clipped

Subject search form and More menu live inside `.pdf-editor-toolbar__viewport`,
which is `overflow-x:auto; overflow-y:hidden` (`PdfEditor.vue:1074-1093`). The
popovers are positioned `top:100%` inside that scroller (`:1342`), so they are
clipped at the toolbar bottom:

- search: the form exists at 288×82 but is not visible; the capture shows the
  ribbon where the popover should be;
- More: the menu exists at 240×280 but is not visible.

Reference uses portalled Base UI Popover/Dropdown, so search is 288×102 and
More is 240×510, both overlaying the ribbon/page. This is a **functional chrome
gap**, not just a pixel delta.

### D7. Zoom is a native select in the subject

Reference: Base UI Select, **139×390** at 1440 and **150×442** at 390, with
Fit page / Fit width / Automatic + 9 presets + current 194 % (13 options).

Subject: hidden native `<select>` (`PdfEditor.vue:561-579`) with Fit width /
Fit page + 9 presets. There is no Automatic mode and no page popup. `zoom-open`
is therefore reference-only; subject state is not applicable.

### D8. Dialogs: both have a backdrop, cards differ

Subject markup is `.pdf-editor-dialog` (full-editor backdrop) plus
`.pdf-editor-dialog__card` (`width: min(420px, 100%)`). The first capture
mistakenly measured the backdrop as the dialog; the table above now measures
the card.

- Reference properties: **512×699** card with a full form (title, author,
  subject, keywords, creator, producer, details).
- Subject properties: **420×202** card with three rows (File, Pages, Author);
  **310 wide** at 390.
- Reference shortcuts: **448×670** card with the shortcut list.
- Subject shortcuts: **420×236** card, **310 wide** at 390.

The real deltas are card width (420 vs 512/448), height, and field content; the
subject does have a modal backdrop and rounded card.

### D9. Sign, Forms and Redact modes open rails

All three modes show the **336×627** right rail on both sides. Desktop diffs:

- Sign: **3.81 / 5.73 %** (signature empty state, "Create signature" action,
  icon tabs vs text tabs/placeholder);
- Forms: **1.41 / 3.03 %**;
- Redact: **0.93 / 2.56 %**.

At 390 the reference panel is 335 wide vs subject 336, so the same 1 px
clip-width difference prevents mobile pairing.

### D10. Mode view

The view ribbon nearly matches: 0.38/0.55 % desktop, 0.08/0.09 % at 390,
0.00 % touch light. The subject renders static "Single page"/"Scroll down"
labels instead of selects, but the resting pixels match.

## 3. What old audits missed

### #250 route audit

`pdf-editor-route-parity-250.md` reports **0.010–0.028 % chrome diff** and
concludes the default route is 1:1. That is accurate for the resting
toolbar/ribbon and is reproduced here as **0.00 % changed pixels at 1% fuzz**. It does not cover:

- focus/tooltip;
- page-edit transition;
- either side panel (content, not just width);
- search or More popovers (which are clipped);
- properties/shortcuts dialogs;
- redact mode rail;
- the native zoom select.

The route audit's chrome gate is a default screenshot, not a state matrix.

### L1 manifest

`pdf-toolbar` 40/40 and `pdf-sidebar` 24/24 are real closed-surface passes:

- `pdf-toolbar` is `PdfViewerToolbar` (viewer row), not the editor toolbar;
- `pdf-sidebar` is the **viewer thumbnail sidebar**, not the editor's
  thumbnails/outline/files/pages tab rail or right properties rail;
- neither opens search, More, dialogs or mode changes.

There is no L1 `pdf-editor` surface.

### Committed evidence

`docs/assets/250-pdf-editor-route/` contains 24 default route screenshots. No
state captures exist for panels, menus, dialogs, page edit, or modes.

## 4. Spec validation

Closed toolbar/ribbon, all six axes:

- default: 6/6, median **2.46 %**, range **1.87–3.07 %**;
- focus: 6/6, median **3.09 %**, range **2.46–3.80 %**;
- mode-view: 6/6, median **2.52 %**, range **1.89–3.10 %**.

Panels/popovers/dialogs are outside the prototype by design.

## 5. Recommendations (study only)

1. Portal the search and More popovers; clipping makes both unusable.
2. Render real page thumbnails and use icon tabs in the left rail.
3. Align the right rail empty state and icon tabs; 1 px clip delta at 390.
4. Widen the dialog cards from 420 to the reference 512 (properties) / 448
   (shortcuts) and restore the missing fields and shortcut rows; keep the
   existing backdrop.
5. Add the page number to the page button's accessible name.
6. Either add Automatic to the zoom options or document the native delta.
7. Add a focus tooltip if reference focus feedback is required.

## 6. Unknowns

- Native zoom-open state: not applicable; subject uses `<select>`.
- Toolbar hover and disabled/loading states: not captured.
- Selection, annotation, link and redaction menus: not captured.
- Print, security, signature, capture and confirm dialogs: reference-only; not
  captured.
- Fullscreen/exit transitions.
- Real touch devices; Chromium `hasTouch` only.
- Page raster differences are excluded by chrome-only clips.
- Independent second reader: not done.
