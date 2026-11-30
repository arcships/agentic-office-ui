# Select — subject gap report (issue #265)

Subject: current `packages/vue-ui/src/components/ui/OfficeSelect.vue`.
Reference: full upstream Select at
`extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`, rendered by
`tools/extend-reference/src/study/SelectStudy.tsx`.

All captures are DPR 2. Sizes below are CSS px (image px ÷ 2). The full
machine report is [`captures/comparison.md`](captures/comparison.md); the raw
state evidence is [`captures/capture-log.json`](captures/capture-log.json).

## 1. Coverage

22 states × 6 viewport/theme combos:

- `1440x900` light/dark;
- `390x844` light/dark (narrow desktop pointer);
- `390x844-touch` light/dark (`hasTouch` + `isMobile`, pointer-coarse CSS).

Reference: 22 states (all). Subject: 20 states (`select-button` and
`item-aligned` are not implemented). Spec: 21 states (`item-aligned` is
reference-only). Total 378 captures.

## 2. Structural matrix

Dimensions are the full capture (stage + popup + 16 px padding), not the
popup alone. A size difference is a layout divergence; it is more important
than any RMSE.

### 1440×900, light

| State | Reference | Subject | Spec |
|---|---:|---:|---:|
| trigger-default | 400×112 | 400×112 | 400×112 |
| trigger-focus | 400×112 | 400×112 | 400×112 |
| trigger-invalid | 400×112 | 400×112 | 400×112 |
| open | 400×503 | **400×380** | 400×503 |
| highlighted | 400×503 | **400×380** | 400×503 |
| checked | 400×503 | **400×380** | 400×503 |
| disabled-item | 400×503 | **400×380** | 400×503 |
| scroll | 400×884 | **400×380** | 400×884 |
| keyboard | 400×503 | **400×380** | 400×503 |
| grouped | 400×503 | **400×380** | 400×503 |
| placeholder-open | 400×503 | **400×380** | 400×503 |
| select-button | 400×112 | N/A | 400×112 |

### 390×844 touch, light

| State | Reference | Subject | Spec |
|---|---:|---:|---:|
| trigger-default | 374×116 | **374×124** | 374×116 |
| trigger-focus | 374×116 | **374×124** | 374×116 |
| trigger-invalid | 374×116 | **374×124** | 374×116 |
| open | 374×555 | **374×392** | 374×555 |
| scroll | 374×828 | **374×392** | 374×828 |

Subject popup size is constant 148.6×288 at every viewport; reference popup
is 320×411 desktop, 320×459 narrow, 320×805/745 when scrollable.

## 3. Findings

### F1. Popup width is content-width, not anchor-width

- Reference: popup/card **320 px** at a 320 px trigger. The list has
  `min-w-(--anchor-width)` (`../../../tools/extend-reference/src/upstream/registry/new-york-v4/ui/select.tsx:169-178`).
- Subject: **148.6 px** at 1440, **168.5 px** in the 36-font state. Content is
  `min-inline-size: 9rem` and grows to the longest label
  (`../../../packages/vue-ui/src/styles/ui.css:804-829`).
- Reka already exposes `--reka-select-trigger-width`
  (`../../../node_modules/.pnpm/reka-ui@2.11.0_vue@3.5.39_typescript@5.9.3_/node_modules/reka-ui/dist/Select/SelectPopperPosition.js:105-111`),
  but the OfficeSelect CSS does not use it.

Visual: popup right edge stops 171 px short of the trigger's right edge at
1440; the list looks like a narrow menu rather than a select.

### F2. Popup height is a fixed 18 rem cap, not available height

- Reference: 411 px with 12 items; 805 px in the 36-font scroll state at
  1440; 459/745 px at 390. Cap is `max-h-(--available-height)` on the list
  (`registry/select.tsx:170-178`), driven by the positioner.
- Subject: always **288 px** (`--office-ui-menu-max-height: 18rem`,
  `ui.css:46`, applied at `ui.css:807`).
- Consequence: the subject clips the 12-item list at "Markdown" (8 of 12
  rows) and clips the 36-font list at 8 rows. The reference shows all 12 or
  scrolls with 24 px fade arrows.

Capture: [reference open](captures/reference/1440x900/light/open.png) vs
[subject open](captures/subject/1440x900/light/open.png).

### F3. No scroll arrows or fade edges

- Reference renders `ScrollUpArrow` / `ScrollDownArrow` only when the list
  overflows, with a 24 px popover gradient (`registry/select.tsx:156-192`;
  `BU/select/scroll-arrow/SelectScrollArrow.js:44-51`). Hover scrolls one
  item per 40 ms (`:86-120`).
- Subject has no arrow nodes (`OfficeSelect.vue:157-203`) and hides the
  native scrollbar only through Reka's viewport stylesheet
  (`RK/SelectViewport.js:70-84`). The result is a hard-clipped row at the top
  and bottom.
- Probe: reference scrollTop 0 → 149 after hovering the down arrow; subject
  has no arrow and scrollTop stays 0.

Capture: [reference scroll](captures/reference/1440x900/light/scroll.png) vs
[subject scroll](captures/subject/1440x900/light/scroll.png).

### F4. Selected item is filled; upstream fills only the highlighted item

- Reference: item caches `data-highlighted:bg-accent`; selection is the check
  indicator in column 1 (`registry/select.tsx:207,213-231`).
- Subject: `.office-select__item[data-state="checked"] { background: var(--office-accent) }`
  (`ui.css:889-891`). Reka sets `data-state=checked`
  (`RK/SelectItem.js:105-112`), so the selected row is always filled.
- In the keyboard state the reference shows Word with a check and **no**
  fill, Presentation highlighted; the subject shows both Word and
  Presentation filled. Capture:
  [reference](captures/reference/1440x900/light/keyboard.png) vs
  [subject](captures/subject/1440x900/light/keyboard.png).
- The `checked` state isolates it: reference check-only; subject filled.

### F5. Item density is one step larger

Measured at 1440 light, 12-item list:

| Metric | Reference | Subject |
|---|---:|---:|
| item height | 28 | 36 |
| item display | grid | flex |
| columns | `16px 262px` | none |
| item padding | 4 / 16 / 4 / 8 | 4 / 8 / 4 / 8 |
| font / line | 14 / 20 | 14 / 20 |

At 390 narrow: 32 vs 40. At 390 touch: 32 vs **52**.

The CSS sets `min-block-size: var(--office-ui-height-sm)` plus padding
(`ui.css:860-875`), while the upstream item uses `min-h-8 sm:min-h-7` with
padding inside the box (`registry/select.tsx:207`). The extra 8 px per row is
what makes the 12-item list overflow the 288 px cap.

### F6. Touch grows the visual box; upstream grows only the hit target

- Reference at 390 touch: trigger **36 px**, item **32 px**. The 44 px touch
  target is a transparent `::after` (`registry/select.tsx:16`).
- Subject at 390 touch: trigger **44 px**, item **52 px**
  (`ui.css:798-802,944-949`).
- This is a visible density regression on coarse pointers, not just a hit
  target improvement.

Capture: [reference](captures/reference/390x844-touch/light/open.png) vs
[subject](captures/subject/390x844-touch/light/open.png).

### F7. Open trigger keeps its shadow

- Reference: `data-pressed` is present while open
  (`BU/utils/popupStateMapping.js:39-51`) and the trigger class removes the
  shadow (`registry/select.tsx:16`). Computed open shadow: all transparent
  zero layers.
- Subject: open trigger still has `0 1px 2px rgb(0 0 0 / 5%)`; OfficeSelect
  has no `data-pressed` styling. Reka only sets `data-state=open`
  (`RK/SelectTrigger.js:136-157`).
- Closed trigger is close (0.01 % changed pixels in the spec); this is an
  open-state delta.

### F8. Popup elevation is much lighter

- Reference: `0 10px 15px -3px black/5%, 0 4px 6px -4px black/5%` plus a
  1 px edge shadow.
- Subject: `--office-shadow-sm` = `0 1px 3px black/10%, 0 1px 2px -1px black/10%`
  (`ui.css:813`; tokens at `tokens.css:67`).
- At the popup's scale the reference reads as a floating card; the subject
  reads as a small menu with a tight shadow.

### F9. Hover changes the trigger border; upstream does not

- Reference trigger cva has no `hover:` rule; the hover capture is identical
  to default.
- Subject `.office-select__trigger:hover:not(:disabled)` mixes the
  foreground 20 % into the input border (`ui.css:716-718`). Pixel sample at
  x=80,y=100: reference `#DEDEDE`, subject `#B9B9B9`.

This is a deliberate OfficeSelect choice, but it is a parity divergence and
should be marked as such if kept.

### F10. `size=lg` changes type size

- Reference `lg` only changes min-height (`registry/select.tsx:21-27`);
  at 1440 it stays 14 px.
- Subject `--lg` sets `font-size: var(--office-text-base)` = 16 px
  (`ui.css:761-764`), so the large trigger's label is visibly bigger.
- `size=sm` keeps type size in both; the prototype matches it.

### F11. Accessibility / interaction differences

| Behavior | Reference | Subject |
|---|---|---|
| trigger `aria-haspopup` | `listbox` (`BU/select/trigger/SelectTrigger.js:143-152`) | absent (`RK/SelectTrigger.js:136-157`) |
| Tab in open popup | closes, returns focus to trigger | `preventDefault`, focus stays on item (`RK/SelectContentImpl.js:198`) |
| `End` with disabled last item | highlights the disabled item (Base UI list navigation gets `disabledIndices: EMPTY_ARRAY`, `BU/select/root/SelectRoot.js:304`) | skips it and highlights LaTeX |
| Escape | closes, focus trigger | closes, focus trigger |
| typeahead | "pr" → Presentation, Enter commits | same |
| outside click | closes | closes |
| disabled hover | no highlight change | no highlight change |

The Tab difference is the most consequential: an open select becomes a
keyboard trap in the subject. The `aria-haspopup` omission is a direct
combobox contract gap.

### F12. Missing variants are real API surface, not hypotheticals

- `SelectButton`: exported (`../../../tools/extend-reference/src/upstream/components/ui/select.tsx:6`),
  implemented (`registry/select.tsx:37-73`), no product call site. Subject:
  no equivalent.
- Item icon: OfficeSelect supports `option.icon`
  (`types.ts:41-46`, `OfficeSelect.vue:196`); upstream `SelectItem` has no
  icon slot. Demo uses it (`apps/demo/src/pages/PrimitivesPage.vue:52-70`).
  This is an extension; it has no reference capture and is marked unknown.
- Item-aligned mode: upstream default `alignItemWithTrigger=true`
  (`registry/select.tsx:126`); OfficeSelect hard-codes Reka `position="popper"`
  (`OfficeSelect.vue:164`). Product call sites pass `false`, so this is a
  reference-only mode, but it remains unimplemented.

## 4. What the old closed-trigger L1 harness missed

The old matrix (`tests/visual/extend/select`, 32 PNGs) captures:

- `default`, `focus`, `disabled`, `placeholder`;
- one closed trigger per state;
- four viewports × two themes;
- no popup, no item, no scroll, no keyboard, no `SelectButton`, no invalid,
  no hover/pressed, no size variants, no touch context.

It therefore could not see F1–F8 or F11. Its "Select | 4 states × 8 | all pass
(0 px)" claim (`docs/components/ui-primitives.md:401`) is scoped to the
closed trigger, but the wording implies the component. The vendor header says
the popup is intentionally absent (`vendor/ui/select.tsx:8-15`), and the
manifest says popup positioning is left to the component suite
(`tools/parity-fixtures/manifest.json:252`). The component suite covers
behavior, not pixels, so no visual gate ever saw the popup.

The four old states that are genuinely closed (default/focus/disabled/
placeholder) still provide useful trigger regression coverage. They should be
kept and relabeled as `trigger-*`, not treated as Select parity.

## 5. Automated comparison

`captures/comparison.md` reports, for each state:

- whether reference and subject captures have the same dimensions;
- median RMSE where they do;
- median changed-pixel ratio at 1 % channel fuzz.

All 6 popup-state cases are size mismatches (`0/6` same size), so the
meaningful result is the dimension delta, not a number. Closed-trigger cases
that do match in size differ in 0.37–1.29 % of pixels at 1 % fuzz; that is
text/border rasterisation plus the hover/touch differences above.

For contrast, the simplified spec matches the reference at **0.01 %**
changed pixels on the same core states. The subject's gap is therefore not
an inherent limitation of the reference or the capture method.

## 6. Unknowns

See the main document's unknown registry. The ones that affect this report:

- item icons (OfficeSelect extension) — no upstream visual;
- `SelectButton` interaction — closed capture only;
- item-aligned subject behavior — not implemented;
- RTL, DPR other than 2, form integration, animation frames, real touch
  pointer events;
- independent second reader — not performed.

## 7. Recommendation (study only)

Do not change `OfficeSelect` in this task. If implementation is scheduled
later, the evidence order is:

1. popup width and available-height cap (F1/F2) — these determine every
   popup-state screenshot;
2. scroll arrows (F3) — needed before a scroll state can be accepted;
3. selected vs highlighted (F4) and row density (F5/F6) — these change every
   item capture;
4. open shadow (F7), elevation (F8), hover (F9), size type (F10);
5. accessibility (F11) and the missing variants (F12).

Each item has a reference capture and a spec row, so the implementer can work
from the model rather than from this report's prose.
