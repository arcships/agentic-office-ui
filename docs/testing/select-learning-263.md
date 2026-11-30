# Select learning pilot — #263 method, #265 Phase 0

Status: **study complete; no product change.** Branch `study/263-select-learning`,
worktree `/tmp/b263`, base `05abbf8e`.

This document is the auditable learning record requested by
[#263](https://github.com/arcships/agentic-office-ui/issues/263) and the Phase 0
scope of [#264](https://github.com/arcships/agentic-office-ui/issues/264). It
does not propose an implementation diff. `OfficeSelect.vue` and every product
file are untouched.

| Artifact | Purpose |
|---|---|
| [select-study/README.md](select-study/README.md) | how to build, capture, compare, probe |
| [select-study/spec.md](select-study/spec.md) | simplified semantic spec, tokens, constraints |
| [select-study/gap-report.md](select-study/gap-report.md) | subject captures and visual gap report |
| `tools/select-study/spec/index.html` | minimal renderable HTML prototype |
| `tools/extend-reference/src/study/SelectStudy.tsx` | upstream reference harness (full Select) |
| `tools/vue-reference/src/study/SelectStudy.vue` | subject harness (current OfficeSelect) |
| `tools/select-study/capture.mjs` | deterministic state capture |
| `tools/select-study/compare.mjs` | reference/subject/spec pixel comparison |
| `tools/select-study/interaction-probe.mjs` | runtime keyboard/pointer probe |
| `docs/testing/select-study/captures/` | 378 state captures + comparison + log |

## 1. Verdict

The method changed the conclusion. The old L1 matrix declared Select parity
because four **closed-trigger** states matched at `0px`; the open popup was
never rendered. Reading the full module graph and capturing the discovered
states shows that the popup is a different object:

- subject popup width **148.6 px** vs reference **320 px** at the same 320 px
  trigger (content-width vs anchor-width);
- subject popup height **288 px** (`18rem` cap) vs reference **411 px**
  (desktop, 12 items) / **805 px** (36-item scroll state) / **459 px**
  (390 px viewport) — all content-sized against available height;
- subject has **no scroll-up/down arrows**, no fade edges, and a fixed
  `18rem` viewport;
- subject paints the **selected item with an accent background**; upstream
  paints only the **highlighted** item, and marks selection with the first-
  column check indicator;
- subject rows are **36 px** at 1440 and **52 px** at touch, upstream **28 px**
  and **32 px**; the upstream touch target is an invisible 44 px `::after`,
  not a visual height change;
- subject has no `SelectButton`, no `alignItemWithTrigger` (item-aligned)
  mode, no `data-pressed` state, no `aria-haspopup`, and traps `Tab` in the
  popup while upstream closes on focus-out.

The simplified spec prototype reproduces the upstream popper states at
**0.01 % changed pixels** (1 % channel fuzz) for open/highlighted/checked/
disabled-item/keyboard/grouped/placeholder, and **0.11 %** for the scrolled
state. That is the G2 demonstration: the learned model is renderable.

The method is therefore effective, but the pilot also found a methodology
cost: the old harness was not merely incomplete; its published "Select 4
states × 8 = pass (0 px)" claim in
[`docs/components/ui-primitives.md:401`](../components/ui-primitives.md#L401)
created false confidence. That sentence should be treated as **closed-trigger
only**, not Select parity.

## 2. Corpus

### 2.1 Scope rule

The corpus was built from explicit paths named in #265 plus the import/usage
graph they pull in:

- upstream registry Select and its re-export;
- Base UI `Select.*` modules imported by the registry;
- the L1 vendor copy and `SelectSurface`;
- current `OfficeSelect` and its Reka UI imports;
- Office tokens, icons, portal;
- component tests, visual manifest, fixtures;
- L1/L2 harness scripts;
- real product call sites and docs.

No file was selected because a grep hit confirmed a prior word. Grep was used
only to locate line numbers after reading.

### 2.2 Repository files

`sha` is the first 12 hex characters of SHA-256. "Full" means the file was
read end-to-end; "Select section" means the shared file was read around the
Select contract and the surrounding shared metrics (noted).

| File | Lines | sha | Read |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/registry/new-york-v4/ui/select.tsx` | 283 | `d75041ba5a6e` | Full |
| `tools/extend-reference/src/upstream/components/ui/select.tsx` | 20 | `9d7df426713b` | Full |
| `tools/extend-reference/src/upstream/components/icon-placeholder.tsx` | 361 | `81a8cf716df5` | Full |
| `tools/extend-reference/src/upstream/lib/utils.ts` | 15 | `fdbd311ef934` | Full |
| `tools/extend-reference/src/vendor/ui/select.tsx` | 107 | `90cacd627579` | Full |
| `tools/extend-reference/src/surfaces/SelectSurface.tsx` | 67 | `650323043712` | Full |
| `tools/extend-reference/src/fixtures.ts` | 12 | `efbba6ef473a` | Full |
| `tools/extend-reference/src/parity/ParitySurface.tsx` | 74 | `ef1d9fe22739` | Full |
| `tools/extend-reference/src/App.tsx` | 108 | `8987a17084b0` | Full |
| `tools/extend-reference/src/styles/extend-globals.css` | 509 | `9c171ce38467` | Full |
| `tools/extend-reference/src/styles/parity.css` | 50 | `c856dcca959e` | Full |
| `tools/extend-reference/vite.config.ts` | 47 | `4adbc73dd89f` | Full |
| `tools/extend-reference/package.json` | 77 | `72cde6da5faf` | Full |
| `packages/vue-ui/src/components/ui/OfficeSelect.vue` | 205 | `52dcec3e7da8` | Full |
| `packages/vue-ui/src/components/ui/types.ts` | 212 | `7ff57963cb53` | Full |
| `packages/vue-ui/src/components/ui/index.ts` | 86 | `2fedf13e95fe` | Full |
| `packages/vue-ui/src/components/OfficeIcon.vue` | 92 | `dabc9d62538f` | Full |
| `packages/vue-ui/src/icons.ts` | 200 | `bf9e3c1672df` | Full |
| `packages/vue-ui/src/composables/office-portal.ts` | 32 | `6e20d1011fa5` | Full |
| `packages/vue-ui/src/styles/ui.css` | 1883 | `b5c2e09c63d7` | Full (Select 669–949) |
| `packages/vue-ui/src/styles/tokens.css` | 165 | `f1e445e5f9af` | Full |
| `packages/vue-ui/src/styles/theme.css` | 163 | `583fca02c93a` | Full |
| `tests/component/vue-ui-primitives.test.mjs` | 1222 | `6fcf4c1d5daf` | Select 447–548 + helpers 1–115 |
| `tests/component/vue-ui-chrome.test.mjs` | 1065 | `263a91e5e576` | Select usage 380–430 |
| `tools/parity-fixtures/manifest.json` | 1434 | `5bef791b9f92` | select block 244–289 |
| `tools/parity-fixtures/fixtures.json` | 495 | `2c436781f219` | `copy.select` |
| `tools/vue-reference/src/surfaces/SelectSurface.vue` | 51 | `353c0234d186` | Full |
| `tools/vue-reference/src/App.vue` | 180 | `6e1f3ff66054` | Full |
| `tools/vue-reference/src/main.ts` | 21 | `795861989ba4` | Full |
| `tools/vue-reference/src/parity.css` | 130 | `27b040d057a7` | Full |
| `tools/vue-reference/vite.config.ts` | 102 | `acc8ca19b5fb` | Full |
| `docs/components/ui-primitives.md` | 427 | `9de79f0c4cdd` | Select 114–155, 392–425 |
| `docs/components/ui-component-map.md` | 115 | `18d74fa4f164` | Select row 32 |
| `docs/upstream/extend-ui.md` | 285 | `3eee7ac0a694` | Select row 134 |
| `scripts/ci/pixel-parity.py` | 1851 | `d9245ed8cea8` | interaction/capture 160–400; rest by contract |
| `scripts/ci/pixel-parity.mjs` | 140 | `b10936235a77` | Full |
| `scripts/ci/visual-baseline.mjs` | 416 | `5645daaca9e4` | Full |

### 2.3 Primitive modules (import graph)

Path aliases used in the rest of this document:

- `BU` =
  `node_modules/.pnpm/@base-ui+react@1.4.1_@types+react@19.3.0_react-dom@19.2.7_react@19.2.7__react@19.2.7/node_modules/@base-ui/react/esm`
- `RK` =
  `node_modules/.pnpm/reka-ui@2.11.0_vue@3.5.39_typescript@5.9.3_/node_modules/reka-ui/dist/Select`

| File | Lines | sha | Role |
|---|---:|---|---|
| `BU/select/root/SelectRoot.js` | 479 | `b2d3e42c17af` | value/open/disabled/typeahead/list navigation |
| `BU/select/trigger/SelectTrigger.js` | 236 | `43c5b4cf4914` | combobox ARIA, data-popup-open/data-pressed |
| `BU/select/popup/SelectPopup.js` | 430 | `dde26cb188a7` | positioning, item-aligned geometry, scroll |
| `BU/select/positioner/SelectPositioner.js` | 198 | `30713ac047cd` | side/align/alignItemWithTrigger |
| `BU/select/item/SelectItem.js` | 192 | `d2c8a142cc89` | option role, highlight, commit |
| `BU/select/list/SelectList.js` | 56 | `b9bcf0e813eb` | listbox role, scroll handler |
| `BU/select/scroll-arrow/SelectScrollArrow.js` | 163 | `cd0e5829d319` | arrow visibility/hover repeat |
| `BU/select/value/SelectValue.js` | 63 | `366a38de5489` | label/placeholder resolution |
| `BU/select/icon/SelectIcon.js` | 40 | `6b2ca133ac57` | chevron wrapper |
| `BU/utils/popupStateMapping.js` | 90 | `61f582b2b564` | `data-popup-open`, `data-pressed` |
| `RK/SelectRoot.js` | 200 | `2afab9717725` | Reka root/value handling |
| `RK/SelectTrigger.js` | 185 | `5abd1e684073` | Reka trigger attrs (no haspopup/pressed) |
| `RK/SelectContent.js` | 184 | `5944be5b753f` | presence/portal |
| `RK/SelectContentImpl.js` | 328 | `aec5af933cec` | keyboard, listbox, focus scope |
| `RK/SelectItem.js` | 152 | `ce5e17b38322` | `data-state=checked`, highlight |
| `RK/SelectViewport.js` | 95 | `fff6cc954b8e` | scroll viewport, hidden scrollbar |
| `RK/SelectPopperPosition.js` | 125 | `5a41b99df7c7` | exposes anchor width/available height vars |
| `RK/SelectValue.js` | 71 | `63590556bf4b` | placeholder span |
| `RK/SelectItemIndicator.js` | 55 | `6af9070a0605` | selected-only check |

### 2.4 Tests, fixtures, captures

| Corpus | Count | Notes |
|---|---:|---|
| `tests/visual/extend/select` | 32 PNG | 4 closed states × 4 viewports × 2 themes |
| `tests/visual/extend/manifest.json` | 1 | select files=32, states=4 |
| `tools/parity-fixtures/manifest.json` select block | 1 | cellWidth 320; `core: true`, `gateStatus: blocking` |
| `tools/parity-fixtures/fixtures.json` `copy.select` | 1 | label/value/placeholder/3 options |
| `tests/component/vue-ui-primitives.test.mjs` Select cases | 2 | open/portal/ARIA/click/keyboard/disabled |
| new study captures | 378 | 22 reference / 20 subject / 21 spec states × 6 viewport/theme combos |
| old L1 screenshots inspected | 4 | default/focus/disabled/placeholder at 1440 light |

Coverage statement: **the declared Select corpus is 100 % read**. The only
part of the import graph not read end-to-end is the rest of the CI Python
runner (`pixel-parity.py`), which is harness infrastructure rather than
Select behavior; its interaction and capture contract was read and reused.
`SelectRoot` internals that only implement generic floating-ui helpers were
read for the behavior they expose (list navigation, typeahead, dismiss,
scroll), not as product design surface.

## 3. Pass notes

### Pass 1 — structure and imports

Two different "Select" objects exist in the repo:

1. `upstream/registry/new-york-v4/ui/select.tsx` is the full upstream
   component: Base UI Select root, trigger, popup, positioner, scroll arrows,
   item indicator, group, separator, and a second `SelectButton` trigger.
2. `vendor/ui/select.tsx` is an **adaptation**, not upstream: it replaces the
   Base UI trigger with a static `<button>` and says so in its header. It only
   exports `SelectTrigger`, `SelectValue`, variants and icon class.

The L1 harness imports the vendor copy
(`SelectSurface.tsx:3`), so its "reference" can never open a popup. The
manifest says this explicitly:
`"Closed trigger, disabled and placeholder states; popup positioning stays
covered by the component suite."` (`manifest.json:252`).

The subject imports Reka UI
(`OfficeSelect.vue:4-18`), wraps `SelectRoot` in a `SelectPortal`, and uses
`position="popper"` (`OfficeSelect.vue:157-166`).

### Pass 2 — props, state, branches, events

Upstream root state: `value`, `open`, `disabled`, `readOnly`, `required`,
`multiple`, `modal`, `actionsRef`, `items`, `itemToStringLabel/Value`,
`isItemEqualToValue`, `highlightItemOnHover` (`BU/select/root/SelectRoot.js:40-66`).
Interactions are composed from `useClick`, `useDismiss`, `useListNavigation`
and `useTypeahead` (`:292-329`). Scroll arrows are driven by
`scrollUpArrowVisible` / `scrollDownArrowVisible` (`:268-283`).

Upstream trigger is a combobox button with `aria-expanded`, `aria-haspopup`,
`aria-controls` when open, `aria-readonly`, `aria-required`, `tabIndex`
(`BU/select/trigger/SelectTrigger.js:143-152`); its state mapping adds
`data-popup-open` and, because the popup mapping is a **pressable** mapping,
`data-pressed` whenever open (`BU/utils/popupStateMapping.js:39-51`).

OfficeSelect exposes `modelValue`, `options`, `placeholder`, `size`,
`disabled`, `invalid`, `ariaLabel`, `name`, `id`, `required`, `side`, `align`,
`sideOffset`, `displayValue`, `valueClass`, `class`, `contentClass`,
`contentTheme` (`OfficeSelect.vue:30-58`). It normalizes flat options, groups
and separators into `NormalizedGroup | NormalizedSeparator`
(`:90-115`), and emits `update:modelValue` / `update:open` (`:80-83`).

### Pass 3 — layout, style, responsive

The trigger contract is closely aligned at the closed state: 36 px / 16 px
below 640 px, 32 px / 14 px at and above 640 px, 11 px inline padding, 10 px
radius, 1 px input border, 8 px gap, chevron 18 px/16 px at 80 % opacity
(`registry/select.tsx:15-31`; `ui.css:669-705,751-796`).

The popup is not aligned:

- upstream list gets `min-w-(--anchor-width)`, `max-h-(--available-height)`,
  `p-1` (`registry/select.tsx:169-178`), and the positioner computes
  `--available-height` from the viewport;
- OfficeSelect content has `min-inline-size: 9rem` and
  `max-block-size: 18rem` (`ui.css:804-829`), while its viewport inherits the
  cap (`ui.css:831-836`). Reka exposes `--reka-select-trigger-width` and
  `--reka-select-content-available-height`
  (`RK/SelectPopperPosition.js:105-111`), but the OfficeSelect CSS does not
  consume either.

Item layout diverges: upstream is a `grid-cols-[1rem_1fr]` with 4 px vertical
/ 8 px left / 16 px right padding and `min-h-8 sm:min-h-7`
(`registry/select.tsx:199-234`). OfficeSelect is flex with a 16 px indicator
wrapper, optional icon, text, 8 px right padding, `min-block-size` of the
`sm` control height and `padding: 4px 8px` (`OfficeSelect.vue:182-198`;
`ui.css:860-913`). Because box sizing adds padding, the rendered row is 36 px
desktop / 40 px narrow / 52 px touch, not 28/32/32.

Selected vs highlighted is the clearest visual rule: upstream styles
`data-highlighted` only (`registry/select.tsx:207`), while OfficeSelect also
styles `data-state="checked"` with the accent background
(`ui.css:889-891`). Reka marks selection with `data-state=checked`
(`RK/SelectItem.js:105-127`); Base UI marks it with `data-selected` and renders
the indicator only when selected (`BU/select/item/SelectItem.js:121-150,
176-191`).

### Pass 4 — tests, stories, existing harness

`vue-ui-primitives.test.mjs:447-497` covers open/portal/listbox/ARIA/click and
a disabled item; `:499-548` covers Enter/Arrow/Enter keyboard selection and a
disabled trigger. It asserts behavior, not pixels. There is no visual popup
comparison.

The L1 matrix has only `default`, `focus`, `disabled`, `placeholder`
(`tools/parity-fixtures/manifest.json:253-288`), all closed triggers.
`docs/components/ui-primitives.md:401` nevertheless records "Select | 4 状态 ×
8 | 全部 pass（0 px）". That claim is true only for the closed trigger. The
Select content screenshot in that doc (`:418`) is a demo gallery image, not a
parity case.

### Pass 5 — documentation and real usage

Product call sites set `alignItemWithTrigger={false}` and usually
`modal={false}`: `docx-editor.tsx:1262-1294`, `pdf-editor-properties.tsx:634-664`,
`xlsx-controls.tsx:107-127`, `xlsx-editor.tsx:1060-1080`. The upstream
**default** is the opposite: `alignItemWithTrigger = true` in
`registry/select.tsx:126`. So the default Select story is item-aligned
(selected item aligns with the trigger, popup overlays it), while product uses
popper mode. Both are real states; the old harness captured neither.

`SelectButton` is exported (`components/ui/select.tsx:6`) and implemented
(`registry/select.tsx:37-73`) but has no product call site. It is a second
trigger variant, not a second root.

`OfficeSelect`'s `icon` option (`types.ts:41-46`;
`OfficeSelect.vue:196`) has no upstream SelectItem icon slot. The demo uses it
(`apps/demo/src/pages/PrimitivesPage.vue:52-70,225-248`). This is an
extension, not a parity state; see the unknown registry.

### Pass 6 — runtime evidence

Three independent runtime artifacts were produced:

- `captures/capture-log.json`: 378 entries with geometry, item state, popup
  attributes, item counts, scroll offsets and computed styles.
- `captures/gap-report.json` / `comparison.md`: dimension and pixel deltas.
- `interaction-probe.json`: keyboard/pointer transitions on both components.

The probes confirmed the source reading:

- both open on Enter/Space/ArrowDown and on pointer press;
- both move highlight with ArrowUp/Down, Home/End, and typeahead ("pr" →
  Presentation); Enter commits and closes;
- upstream `End` lands on the **disabled** item (Base UI passes
  `disabledIndices: EMPTY_ARRAY`, `BU/select/root/SelectRoot.js:304`), while
  Reka skips it;
- upstream `Tab` closes the popup and returns focus to the trigger; Reka
  prevents Tab (`RK/SelectContentImpl.js:198`) and keeps focus in the list;
- upstream hover over a disabled item does nothing and keeps the selected
  highlight; same in the subject;
- upstream scroll arrows appear when the list overflows and hover scrolls by
  one item per 40 ms (`BU/select/scroll-arrow/SelectScrollArrow.js:44-51,
  86-120`); subject has no arrow nodes, so hover does not scroll.

## 4. Vocabulary (emerged, not imposed)

`Select`, `SelectRoot`, `SelectTrigger`, `SelectButton`, `SelectValue`,
`SelectIcon`, `SelectPopup`, `SelectContent`, `SelectPositioner`,
`SelectList`, `SelectItem`, `SelectItemIndicator`, `SelectItemText`,
`SelectGroup`, `SelectGroupLabel`, `SelectLabel`, `SelectSeparator`,
`ScrollUpArrow`, `ScrollDownArrow`, `item-aligned`, `popper`,
`alignItemWithTrigger`, `highlighted`, `selected`/`checked`, `disabled item`,
`placeholder`, `invalid`, `pressed`, `open`, `size default/sm/lg`,
`pointer-coarse`, `typeahead`, `available-height`, `anchor-width`.

Terms deliberately **not** used for this object: ribbon, toolbar, tooltip,
menu, combobox popover (the last is a behavior analogue, not the component
name).

## 5. State and interaction graph

### 5.1 Entities

```
Select (root: value, open, disabled, readOnly, required, multiple, modal)
├─ Trigger (button role=combobox)
│  ├─ Value (selected label | placeholder)
│  └─ Icon (chevron, aria-hidden)
├─ SelectButton (alternate trigger; no popup wiring in the registry)
├─ Portal → Positioner (side, align, sideOffset, alignItemWithTrigger)
│  └─ Popup (open/closed, data-side, data-align)
│     ├─ ScrollUpArrow (visible when scrollTop > 0, not touch)
│     ├─ Card (border, radius, shadow, edge shadow)
│     │  └─ List (role=listbox, p-1, max-height available)
│     │     ├─ Group (role=group)
│     │     │  ├─ GroupLabel
│     │     │  └─ Item (role=option)
│     │     │     ├─ Indicator (check; selected only)
│     │     │     └─ ItemText
│     │     └─ Separator
│     └─ ScrollDownArrow (visible when scrollTop < max)
└─ Hidden input (form value/validation)
```

### 5.2 Visual states with evidence

Every state below has a reference capture. Paths are relative to
`docs/testing/select-study/captures/reference/`.

| State | Source evidence | Capture (1440 light) | What it proves |
|---|---|---|---|
| closed default | `registry/select.tsx:15-31,75-101` | `1440x900/light/trigger-default.png` | 32 px/14 px trigger, input border, 10 px radius |
| hover | no hover rule in trigger cva | `.../trigger-hover.png` | upstream does not darken the border on hover |
| pressed | `BU/utils/popupStateMapping.js:39-51`; `registry/select.tsx:16` | `.../trigger-pressed.png` | `data-pressed` removes the shadow |
| focus-visible | `registry/select.tsx:16` (`ring-[3px]`, ring border) | `.../trigger-focus.png` | 3 px ring / ring border |
| disabled | `data-disabled`, opacity 64 | `.../trigger-disabled.png` | pointer-events none + 64 % opacity |
| invalid | `aria-invalid` border/ring colours | `.../trigger-invalid.png` | destructive 36 % border |
| placeholder | `SelectValue` `data-placeholder` | `.../trigger-placeholder.png` | muted value, no selection |
| size sm | `min-h-8 sm:min-h-7`, same type | `.../trigger-sm.png` | size changes height only |
| size lg | `min-h-10 sm:min-h-9`, same type | `.../trigger-lg.png` | size changes height only |
| open | `SelectPopup`; selected index active | `.../open.png` | popup width = anchor 320; selected row highlighted |
| highlighted | `data-highlighted:bg-accent` | `.../highlighted.png` | highlight follows pointer |
| checked | item indicator only | `.../checked.png` | check in col 1, **no** background |
| disabled item | `data-disabled` opacity 64 | `.../disabled-item.png` | disabled row does not highlight |
| scroll top/mid | `ScrollUp/DownArrow`; available height | `.../scroll.png` | 805 px popup, fade arrows, list scrolled |
| scroll bottom | down arrow hides at max | `.../scroll-bottom.png` | only up arrow |
| keyboard | `useListNavigation`/`useTypeahead` | `.../keyboard.png` | highlight moves, selected keeps check only |
| typeahead | `BU/select/root/SelectRoot.js:314-329` | `.../typeahead.png` | "p" highlights PDF |
| grouped | `SelectGroup`, `SelectGroupLabel`, `SelectSeparator` | `.../grouped.png` | labels + 8 px inset separator |
| item-aligned | `alignItemWithTrigger = true` default | `.../item-aligned.png` | popup overlays trigger, selected row aligned |
| popper | product call sites set false | `.../popper.png` | popup below trigger, 4 px gap |
| placeholder open | no selection → no active index | `.../placeholder-open.png` | list opens with **no** highlight |
| SelectButton | `registry/select.tsx:37-73` | `.../select-button.png` | second trigger variant, same chrome |

Mobile/touch captures live under `390x844/` and `390x844-touch/`; the touch
folder is a real `hasTouch + isMobile` context. Dark captures are under
`dark/` for every viewport.

### 5.3 Transitions and runtime evidence

| From | Event | To | Runtime evidence |
|---|---|---|---|
| closed | pointerdown | open | both; probe `outside-click` step 1 |
| closed | Enter / Space / ArrowDown | open | both; probes `keyboard-navigation`, `space-then-tab`, `arrow-opens` |
| open | ArrowDown / ArrowUp | highlight next/prev | both; probe steps |
| open | Home / End | highlight first/last | both; upstream End hits disabled; Reka skips |
| open | printable chars | typeahead highlight | both; "pr" → Presentation |
| open | Enter | commit + close | both; probe `typeahead-and-commit` |
| open | Escape | close, focus trigger | both; probe `keyboard-navigation` |
| open | Tab | upstream: close/focus trigger; subject: stays open | `space-then-tab` step 4 |
| open | pointer outside | close | both; probe `outside-click` |
| open, scrollable | pointer over down arrow | scroll one item per 40 ms | upstream scrollTop 0 → 149; subject has no arrow |
| open | pointer over disabled item | no highlight change | both; probe `hover-disabled` |
| open | viewport resize (item-aligned) | close | `BU/select/popup/SelectPopup.js:329-338` |

The graph has one real fork that the old harness collapsed: **item-aligned
(default) vs popper (product)**. `alignItemWithTrigger` defaults to `true`
(`registry/select.tsx:126`), but every product call site that uses Select sets
`false` (e.g. `docx-editor.tsx:1276`, `pdf-editor-properties.tsx:650`).
OfficeSelect only implements popper (`OfficeSelect.vue:164`), so the
item-aligned branch is a reference-only state for this pilot.

## 6. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "Select parity is a trigger problem." | The popup is a separate layout object with anchor width, available height, arrows and item modes. | old manifest 4 states; new 22 states |
| "`vendor/ui/select.tsx` is the upstream Select." | Its header says the Base UI trigger was replaced by a static button and the harness screenshots the closed trigger only. | `vendor/ui/select.tsx:8-15` |
| "The old 0 px Select result proves parity." | It compares four closed states; docs wording omits that scope. | `manifest.json:253-288`; `ui-primitives.md:401` |
| "SelectButton is another name for SelectTrigger." | It is a separate `<button>` renderer with the trigger class list; it does not open a popup by itself. | `registry/select.tsx:37-73` |
| "The default popup is anchored below the trigger." | Default `alignItemWithTrigger` is `true`; product explicitly disables it. | `registry/select.tsx:126`; `docx-editor.tsx:1276` |
| "Checked items are filled with accent." | Upstream fills only `data-highlighted`; selection is the check indicator. | `registry/select.tsx:207`; `OfficeSelect` `ui.css:889` |
| "Reka and Base UI have the same item state attributes." | Base UI uses `data-selected`; Reka uses `data-state=checked`. | `BU/select/item/SelectItem.js:121-127`; `RK/SelectItem.js:105-112` |
| "A trigger has no pressed state once open." | Base UI adds `data-pressed` while open, which removes its shadow. | open trigger attrs in `capture-log.json` |
| "Touch target means a 44 px visual control." | Upstream keeps 36 px and extends the hit area with a transparent `::after`; OfficeSelect grows the control to 44 px. | `registry/select.tsx:16`; `ui.css:798-802` |
| "`size=lg` increases type size." | Upstream changes only min-height; OfficeSelect sets `font-size: base`. | `registry/select.tsx:21-27`; `ui.css:761-764` |
| "A fixed 18 rem menu height is the upstream cap." | Upstream caps against `--available-height`; 805 px on desktop and 745 px at 390. | `BU/select/popup/SelectPopup.js:389-391`; `ui.css:807` |
| "Keyboard behavior is identical because both use arrow keys." | Tab and End-disabled differ; see probes. | `interaction-probe.json` |

## 7. Unknown registry

| Unknown | Why it remains open | Status |
|---|---|---|
| Item icons | OfficeSelect supports `option.icon`; upstream `SelectItem` has no icon slot. Demo uses it. | N/A reference; no visual acceptance |
| `SelectButton` semantics | Exported but unused; not connected to a Select root in the registry. | captured closed only |
| Item-aligned mode in subject | OfficeSelect has no `alignItemWithTrigger`; Reka can do item-aligned, but OfficeSelect hard-codes popper. | subject N/A; reference captured |
| RTL / `dir` | Source supports direction; no Arabic/Hebrew capture. | unknown |
| Zoom / DPR other than 2 | All captures at DPR 2; sub-pixel behaviour at 1 or 3 unknown. | unknown |
| Form integration | Hidden input / native select / required / name not visually captured. | behavior in source, no capture |
| `multiple`, `readOnly` | Base UI root supports both; Select study uses single, editable. | not captured |
| Animation starting/ending | Captures freeze animations; `data-starting-style` / `data-ending-style` frames not reviewed. | unknown |
| Touch interaction events | `390x844-touch` sets `hasTouch`/`isMobile`, but Playwright clicks are still mouse-pointer events; a real touch sequence (pointerType=touch) is not replayed. | CSS verified, event sequence unknown |
| Scroll-arrow hover speed at boundaries | Probe confirms one step; acceleration/edge behaviour not frame-audited. | partial |
| Independent second reader | #263 asks for one; this task had a single learner. | **not done** |
| OfficeSelect `displayValue`/`valueClass`/`contentTheme` | Extensions with no upstream prop; only used by hosts. | not compared |
| Popup in a host without `data-office-theme` on body | `contentTheme` exists to work around portal token loss; harness always themes `<html>`. | not captured |

## 8. What the old L1 harness missed

1. **The popup entirely.** No open/highlight/checked/disabled-item/scroll/
   keyboard state existed; `SelectSurface` renders four closed triggers
   (`SelectSurface.tsx:7-50`).
2. **Anchor width.** Subject popup is 148.6 px against a 320 px trigger; the
   old screenshots show only the 320 px trigger.
3. **Available height and scroll.** Subject is capped at 288 px; reference
   grows to 411/805/459/745 px and adds fade arrows. The old harness could not
   see the absence of arrows.
4. **Selection styling.** Subject fills the checked row; reference does not.
   Four closed states cannot show an item.
5. **Item density.** 36/40/52 px vs 28/32/32 px only appears when a list is
   rendered.
6. **Trigger variants.** `SelectButton`, `size=sm`, `size=lg`, invalid,
   pressed, hover, and pointer-coarse were not in the matrix. `size=lg` type
   size and touch visual height are real closed-state misses that the old
   four states did not include.
7. **Mode.** Neither item-aligned (upstream default) nor popper (product
   usage) was represented.
8. **Accessibility deltas.** `aria-haspopup` missing on the subject trigger,
   Tab trapped in the subject popup, `End` skipping a disabled item where
   upstream does not. None are pixel states; all are interaction states.
9. **Portal theming.** Dark popup tokens were never exercised.

## 9. Method assessment

**What worked**

- Building the corpus from the module graph found `SelectButton`,
  `SelectPopup`, the positioner, scroll arrows, item indicator and the
  item-aligned branch. None appeared in the old four-state matrix.
- Reading tests after source separated "behavior covered" from "visual
  covered"; the component suite's keyboard assertions were real but did not
  validate the popup's appearance.
- Runtime probes resolved ambiguities that source reading alone left open
  (Tab, End on disabled, typeahead buffer, scroll-arrow repeat).
- The prototype accepted the model: 0.01 % changed pixels on the core popper
  states, 0.11 % on scroll. A DOM clone was not needed.

**What cost time**

- Two runtime harnesses (React/Base UI and Vue/Reka) plus three static-server
  scripts. The first capture pass exposed casing/width/font wiring issues that
  source reading could not.
- The reference popup is portalled; capture clips had to union stage and
  popup boxes, otherwise open-state screenshots were trigger-only.
- The first prototype missed `background-clip: padding-box`, which changed
  every border pixel. That is exactly the kind of value a semantic spec must
  carry, not a class list.

**Stop condition**

- G0 corpus: satisfied for the declared corpus; 38 repo files + 19 primitive
  modules, hashes above.
- G1 model: all captured states have source and runtime evidence; unknown
  registry reviewed. Independent second reader **not** performed, so G1 is
  not fully signed off.
- G2 spec: prototype renders and matches the popper states at 0.01–0.11 %
  changed pixels; item-aligned is documented but not modeled. G2 is satisfied
  for the product mode, partial for the default mode.
- No G3/G4 work was attempted; no product code changed.

## 10. Reproduce

```bash
# Build the two harness apps (workspace dist deps are built on demand).
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"

# Capture all 22 states at 1440/390/touch, light/dark, both apps + spec.
node tools/select-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark

# Pairwise comparison and side-by-side sheets.
node tools/select-study/compare.mjs

# Keyboard/pointer transitions.
node tools/select-study/interaction-probe.mjs
```

Outputs: `docs/testing/select-study/captures/{reference,subject,spec}`,
`captures/compare`, `captures/gap-report.json`, `captures/comparison.md`,
`interaction-probe.json`.

## 11. Evidence index

| Artifact | Link |
|---|---|
| reference state capture (open, 1440 light) | [open.png](select-study/captures/reference/1440x900/light/open.png) |
| subject state capture (open, 1440 light) | [open.png](select-study/captures/subject/1440x900/light/open.png) |
| spec state capture (open, 1440 light) | [open.png](select-study/captures/spec/1440x900/light/open.png) |
| side-by-side reference vs subject | [open.png](select-study/captures/compare/reference-subject/1440x900/light/open.png) |
| side-by-side reference vs spec | [open.png](select-study/captures/compare/reference-spec/1440x900/light/open.png) |
| machine comparison | [comparison.md](select-study/captures/comparison.md) |
| capture evidence | [capture-log.json](select-study/captures/capture-log.json) |
| interaction evidence | [interaction-probe.json](select-study/interaction-probe.json) |
| gap report | [gap-report.md](select-study/gap-report.md) |
| spec | [spec.md](select-study/spec.md) |
