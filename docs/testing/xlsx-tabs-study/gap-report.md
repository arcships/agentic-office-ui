# XLSX sheet tabs — subject gap report (issue #273)

Implementation follow-up: [implementation-275.md](implementation-275.md) closes
S1/S2 and verifies S4 with a real workbook; S3 extensions remain host opt-ins.

Reference: upstream `WorkbookSheetTabs` in
`tools/extend-reference/src/upstream/components/extend/xlsx-viewer.tsx:1100-1393`,
using Base UI Tabs + ScrollArea.

Subject: production `XlsxSheetTabs.vue` composed by `XlsxViewer.vue:259-266`.

Stage width is 1200 px at 1440 and 342 px at 390 (24 px page padding); strips
are clipped exactly. All pixel sizes are CSS px (image px ÷ 2 at DPR 2).

## 1. Core parity

The production strip is **pixel-identical** to upstream for the six closed
core states:

| State | Median changed px (6 cases) | Notes |
|---|---:|---|
| default | **0.00 %** | 3 tabs, Assumptions active |
| active | **0.00 %** | P&L active |
| hover | **0.00 %** | full muted-foreground: light darkens, dark lightens |
| focus | **0.00 %** | 2 px focus ring |
| overflow | **0.00 %** | 15 tabs, strip 67, viewport 50 |
| scrolled | **0.00 %** | scrollLeft 35, settled |

Only two non-zero subject states exist (eight viewport/theme rows):

- `hover` at 390 touch: 0.099 % light / 0.078 % dark (antialiasing only);
- `active-end`: **1.425 % light / 1.525 % dark at 1440**, **0.325 % / 0.347 % at
  390** — the reference's transient horizontal scrollbar.

This confirms the old L1's 24/24 result for its three states, and extends it to
active switch, overflow and settled scrolling.

## 2. Findings

### S1. One-sheet workbook: reference has no strip, subject renders one tab

`WorkbookSheetTabsInner` returns `null` when `sheets.length <= 1`
(`xlsx-viewer.tsx:1297`). The subject `XlsxSheetTabs` renders when
`showSheetTabs && controller.tabs.length > 0` (`XlsxViewer.vue:259-266`) and
therefore shows a 57 px strip with one active tab.

Capture: `subject/.../single-sheet.png` (reference N/A, no strip exists).

This is a real behavior divergence, not a styling gap. If a host opens a
single-sheet workbook, upstream leaves the grid edge clean; the subject adds a
whole tab row.

### S2. Active-end: reference shows a transient scrollbar; subject hides it

Both sides scroll to `scrollLeft = 33` after clicking the offscreen last tab.
The reference ScrollArea shows its horizontal scrollbar during the click/scroll
(visible at the bottom of the 67 px strip). The subject hides all scrollbars:
`.xlsx-sheettabs__scroll { scrollbar-width: none }` and
`::-webkit-scrollbar { display: none }` (`XlsxSheetTabs.vue:1138-1163`).

Pixel consequence: 1.4 % changed at 1440, 0.3 % at 390. The settled `scrolled`
state is 0.00 %, so this is specifically the transient scrollbar, not layout.

Capture: `reference-subject/.../active-end.png`.

### S3. Subject-only sheet management has no reference counterpart

The upstream `WorkbookSheetTabs` has no add/remove, rename, hide/unhide, drag,
context menu or read-only controls. The subject adds all of them:

- **actions** (`showSheetActions`): prev/next 24×28, add/remove 28×28; the strip
  stays 57 px; the viewport shifts from x36 to x62 and shrinks to 1124 px; the
  list is 283 px.
- **hidden**: hidden tab is italic at 55 % opacity with a 22×22 unhide button
  next to it; strip 57, list 245 px.
- **context menu**: 140×169 menu anchored at the tab, five items
  (Add/Delete/Rename/Hide/Unhide); Unhide is disabled when there are no hidden
  sheets.
- **drag**: source tab opacity 0.45, 2×28 px drop indicator between tabs
  (x195 in the 15-tab state), global Escape cancels.
- **read-only**: visually the closed default strip; no draggable wrappers, no
  context menu, no add/remove.

These are product capabilities, not upstream gaps. They should be accepted as
extensions, or moved out if the strip must be strictly upstream. They cannot be
visually accepted against the reference because upstream does not render them.

Captures: `subject/.../{actions,hidden,context-menu,drag,read-only}.png`.

### S4. Hover preview: reference works; subject harness cannot show it

Reference hover opens a **220 px wide, measured 140.72 px high** card at the
tab's top edge minus 12 px after **500 ms**; the source constant is 220×140
plus the card border; it closes **80 ms** after leaving the strip. The card
uses a 596×376 sheet thumbnail (`useXlsxViewerThumbnails`, 500 ms open delay,
`xlsx-viewer.tsx:1148-1282`). The subject implements the same state
(`XlsxSheetTabs.vue:350-498`), but the study controller has no workbook/thumbs,
so `preview` is N/A in the subject harness.

This is a harness limitation, not evidence that production preview is broken.
Real-controller preview remains an unknown.

### S5. Active surface: different mechanism, identical pixels

Reference: `TabsIndicator` is an absolutely positioned background/shadow
element; the active trigger itself is transparent
(`registry/new-york-v4/ui/tabs.tsx:49-57`; Base UI `TabsIndicator`).

Subject: active trigger receives `background` + shadow directly
(`XlsxSheetTabs.vue:1262-1273`). L1's vendored reference also paints the
active trigger itself; the 24/24 baseline cannot discriminate this semantic
difference, which only the full Base UI indicator reveals.

Measured active tab in the reference has `backgroundColor: transparent`; subject
has `oklch(1 0 0)`. The pixels are identical (0.00 %). Keep this as a semantic
note for implementers: do not "fix" the subject to transparent without adding
an indicator.

### S6. Tab height switches at 640, not 640/desktop-only

- ≥640: tab 32 px, font 14/20, list 36.
- <640: tab 36 px, font 16/24, list 40.

Both sides match at 390, 1440 and touch; the subject media query is
`min-width: 640px` (`XlsxSheetTabs.vue:1249-1255`).

### S7. Overflow triggers both height and scrollbar-gutter changes

At 15 tabs: list 1211 px, viewport 1176, strip 67, viewport 50. At 3 tabs:
list 223, strip 57, viewport 40. Both sides match; the overflow measurement
must observe the tab list and `fonts.ready` (the subject's #191 regression test,
`xlsx-sheet-tabs.test.mjs:516-573`). No visual delta remains.

### S8. Touch does not change visual boxes

390 mouse and 390 touch have the same 57 px strip, 36 px tabs and 40 px list.
Only the hover screenshot differs by ~0.1 % antialiasing. There is no
`pointer: coarse` visible size change in this slice.

## 3. What the old audits missed

### L1 `xlsx-sheet-tabs`

24 captures = 3 states (`default`, `hover`, `focus`) × 4 viewports × 2 themes.
The fixture is deliberately short so all three tabs fit even at 390
(`fixtures.json` note: “kept short so the strip stays inside a 390px viewport”).
Therefore L1 never renders the **50 px overflow viewport**, never switches the
active tab, never clicks an offscreen tab, and never captures the preview card,
one-sheet null, or any subject management state.

The 24/24 pass is real for its closed states; it is not evidence for the state
model.

### Atlas / route-first #242

Six default full-page captures only. The tabs band residual was recorded as
0.12/0.15 % (`docs/design/xlsx-route-parity-242.md:158-160`) and attributed to
glyph antialiasing. That is consistent with this study (settled core = 0.00 % at
strip level); the route audit could not see:
- active switch and scroll state;
- the 50 px overflow geometry;
- the active-end scrollbar;
- one-sheet suppression;
- preview and all subject-only management states.

The route docs' `L1 xlsx-sheet-tabs remains 24/24` claim is formally true but
covers only the three closed states.

## 4. What the corrected method adds

- **162 captures**: 14 states, light/dark, 1440/390/touch; reference 8 states,
  subject 13, spec 6.
- Pixel proof that the settled subject strip matches upstream in every state
  the reference actually has (0.00 %).
- Localized the only subject delta to a transient scrollbar (S2) and found the
  one-sheet divergence (S1).
- A 1200-wide spec at 0.05–0.33 % changed pixels across six settled states.
- An explicit boundary between reference parity and subject-only product
  extensions.

## 5. Recommendations (study only)

No product implementation in this task. If this slice is implemented:

1. Decide the one-sheet rule (S1). Matching upstream means hiding the strip for
   a single sheet.
2. Decide whether the transient scrollbar is part of visual acceptance (S2).
   The subject deliberately hides scrollbars; if accepted, document it as a
   product choice.
3. Keep the settled active/hover/focus/overflow pixel behavior unchanged.
4. Treat actions/hidden/context/drag as product extensions with their own
   acceptance, not reference parity.
5. Capture the real-controller preview before changing its code (S4).

## 6. Unknowns

- Subject hover preview with a real workbook/controller.
- Chartsheet tabs (`Revenue Chart`), which the reference fixture does not
  include in this study. Rename, its error, and the Unhide submenu are modelled
  in source/tests but not captured.
- Inline rename and rename error; the Unhide submenu.
- Keyboard menu navigation and typeahead for the tab menu.
- Real pointer drag (synthetic DragEvent only).
- Reference read-only (no reference state exists).
- Transient scrollbar timing outside the captured click path.
- Independent second reader: not done in this pass.
