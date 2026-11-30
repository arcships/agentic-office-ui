# Select — simplified renderable spec (issue #265)

Source of truth: `tools/extend-reference` pinned at
`extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`, plus runtime
captures in `docs/testing/select-study/captures/reference/`.

The prototype is [`../../../tools/select-study/spec/index.html`](../../../tools/select-study/spec/index.html).
It is plain HTML/CSS/JS: no framework classes, no DOM clone. Open it through
the capture server (see README) with `?state=open&theme=light`; supported
states are listed in §6.

## 1. Semantic component tree

```
Select
├─ Trigger                         button, role=combobox
│  ├─ Value                        span, truncates; data-placeholder when empty
│  └─ Icon                         chevron, aria-hidden, 80% opacity
├─ Portal
│  └─ Positioner                   side/align/sideOffset
│     └─ Popup                     data-open/data-side/data-align
│        ├─ ScrollUpArrow          24 px, only when scrollTop > 0
│        ├─ Card                   border + radius + elevation
│        │  └─ List                role=listbox, 4 px padding, scrolls
│        │     ├─ Group            role=group, aria-labelledby
│        │     │  ├─ GroupLabel    12 px muted heading
│        │     │  └─ Item          role=option
│        │     │     ├─ Indicator  check, only when selected
│        │     │     └─ ItemText   truncates
│        │     └─ Separator        1 px, inset 8 px, margin 4 px
│        └─ ScrollDownArrow        24 px, only when scrollTop < max
└─ Hidden input                    form value / validation (not visual)
```

`SelectButton` is a separate trigger renderer with the same trigger chrome
(`registry/select.tsx:37-73`). It is not a root and does not own a popup.

## 2. Layout constraints

Values are CSS px at 1×. "Narrow" is `< 640px`; "desktop" is `>= 640px`.
Evidence: computed styles in `captures/capture-log.json`, plus
`registry/select.tsx:15-31,119-197,199-281`.

### Trigger

| Constraint | Narrow | Desktop | Evidence |
|---|---:|---:|---|
| min-height default | 36 | 32 | `min-h-9 sm:min-h-8` |
| min-height `sm` | 32 | 28 | `min-h-8 sm:min-h-7` |
| min-height `lg` | 40 | 36 | `min-h-10 sm:min-h-9` |
| inline padding | 11 | 11 | `px-[calc(--spacing(3)-1px)]` |
| `sm` inline padding | 9 | 9 | `px-[calc(--spacing(2.5)-1px)]` |
| gap | 8 | 8 | `gap-2`; `sm` 6 |
| border | 1 | 1 | `border border-input` |
| radius | 10 | 10 | `rounded-lg` |
| font-size / line-height | 16 / 24 | 14 / 20 | `text-base sm:text-sm` |
| chevron | 18 | 16 | `size-4.5 sm:size-4` |
| chevron opacity | 0.8 | 0.8 | `opacity-80` |
| chevron end margin | -4 | -4 | `-me-1` |
| minimum width | 144 | 144 | `min-w-36` |
| width | 100% of host | 100% | `w-full` |

The trigger background is painted with `background-clip: padding-box` in
light mode, so the 1 px border and the edge shadow do not sit on an opaque
white fill (`registry/select.tsx:16`). Dark mode uses `border-box`.
`box-shadow: 0 1px 2px rgb(0 0 0 / 5%)` is removed when open (`data-pressed`),
focus-visible, disabled or invalid.

States:

| State | Rule |
|---|---|
| hover | upstream has **no** hover border rule; the border stays `--input` |
| focus-visible | border `--ring`; `box-shadow: 0 0 0 3px ring/24%`; edge shadow removed |
| invalid | border `destructive/36%`; focus-visible `destructive/64%` + 3 px ring `destructive/16%` |
| disabled | `opacity: .64`; `pointer-events: none`; no shadow |
| pressed/open | `data-pressed` and/or `data-popup-open`; no shadow, no edge shadow |
| placeholder | value uses muted foreground |

### Popup

| Constraint | Value | Evidence |
|---|---|---|
| gap from trigger | 4 | `sideOffset=4` |
| min-width | anchor width (320 in harness) | list `min-w-(--anchor-width)` |
| max-height | available viewport height | `max-h-(--available-height)` |
| border | 1 px `--border` | card class |
| radius | 10 | `rounded-lg` |
| background | `--popover` | card |
| shadow | `0 10px 15px -3px black/5%, 0 4px 6px -4px black/5%` | `shadow-lg/5` |
| edge shadow | `0 1px 0 black/4%` light, `0 -1px 0 white/6%` dark | `before:` class |
| list padding | 4 | `p-1` |
| scrollbar | hidden when scroll arrows exist | `base-ui-disable-scrollbar` |
| scroll arrows | 24 high, full width, fade gradient from popover, 18/16 icon | `registry/select.tsx:156-192` |

Measured heights with the study fixture (12 items + 2 group labels + 1
separator):

| Viewport | Popup height | Item height |
|---|---:|---:|
| 1440×900 | 411 | 28 |
| 390×844 | 459 | 32 |
| 390×844 touch | 459 | 32 |
| 1440×900, 36 fonts | 805 (scrolled) | 28 |
| 390×844, 36 fonts | 745 (scrolled) | 32 |

The 36-item popup is capped by the viewport, not by a design token; the
measured available height is 805 at 900×1440 and 745 at 390×844.

### Item

| Constraint | Narrow | Desktop |
|---|---:|---:|
| display | grid | grid |
| columns | `16px 1fr` | `16px 1fr` |
| column gap | 8 | 8 |
| min-height | 32 | 28 |
| padding block | 4 | 4 |
| padding inline | 8 start / 16 end | 8 start / 16 end |
| radius | 6 | 6 |
| font-size / line-height | 16 / 24 | 14 / 20 |
| highlighted | `background: --accent` | same |
| selected | indicator only | indicator only |
| disabled | `opacity: .64`, pointer-events none | same |

The indicator occupies grid column 1 at 18 px narrow / 16 px desktop and is
absent (but space is reserved) when not selected. Item text is column 2,
`min-width: 0`, truncating.

Group label: 12/16 px, weight 500, muted, padding 6 px × 8 px.
Separator: 1 px high, `--border`, margin 4 px 8 px.

### Touch / pointer-coarse

Upstream does **not** change the visual box on coarse pointers. It adds a
transparent `::after` hit target with `min-height: 44px`
(`registry/select.tsx:16`). The trigger stays 36 px and the item 32 px at a
390 px touch viewport. This is a hit-target constraint, not a layout
constraint.

### Item-aligned mode

`alignItemWithTrigger` defaults to `true` (`registry/select.tsx:126`). In this
mode the popup is positioned so the selected item's text aligns with the
trigger value; the popup overlays the trigger, may extend above it, and the
list is pre-scrolled (`BU/select/popup/SelectPopup.js:258-323`). Measured at
1440 light: popup `350×399` at `x=31,y=10` for a 320×32 trigger at `x=56,y=56`
(selected item "PDF"); at 390: `350×443`. Product call sites set
`alignItemWithTrigger={false}`, so popper mode is the product mode. The
prototype models popper only; item-aligned is captured but not modeled.

## 3. Tokens

Token values are the pinned Extend globals (`extend-globals.css:105-200`) and
the Office token translation (`tokens.css:29-154`, `theme.css:25-140`). They
are equal for this surface; the prototype uses the raw values so it does not
depend on either build.

| Token | Light | Dark |
|---|---|---|
| `--background` | `oklch(1 0 0)` | `oklch(14.5% 0 0)` |
| `--foreground` | `oklch(26.9% 0 0)` | `oklch(97% 0 0)` |
| `--popover` | `#fff` | `color-mix(in srgb, background 98%, white)` |
| `--border` | `black 8%` | `white 6%` |
| `--input` | `black 10%` | `white 8%` |
| `--accent` | `black 4%` | `white 4%` |
| `--muted-foreground` | `oklch(55.6% 0 0) 90% + black` | same + white |
| `--ring` | `oklch(70.8% 0 0)` | `oklch(55.6% 0 0)` |
| `--destructive` | `oklch(63.7% .237 25.331)` | 90% + white |
| radius | `0.625rem` | same |
| edge shadow | `0 1px 0 black/4%` | `0 -1px 0 white/6%` |
| popup shadow | 10/15 px + 4/6 px at 5% | same |

Typography: Geist Variable, 16/24 narrow, 14/20 desktop. Icons: Lucide-family
chevron/check; upstream uses Hugeicons through `IconPlaceholder`, same 24
viewBox and 2 px stroke.

## 4. States

The renderable states and their semantics:

| State | Selected | Highlighted | Notes |
|---|---|---|---|
| `trigger-default` | word | — | closed |
| `trigger-hover` | word | — | upstream border unchanged |
| `trigger-pressed` | word | — | no shadow |
| `trigger-focus` | word | — | 3 px ring |
| `trigger-disabled` | word | — | 64% opacity |
| `trigger-invalid` | word | — | destructive border |
| `trigger-placeholder` | — | — | muted placeholder |
| `trigger-sm` / `trigger-lg` | word | — | height only |
| `open` | word | word | selected is active on open |
| `highlighted` | word | Presentation | pointer moved |
| `checked` | PDF | — | check only, no fill |
| `disabled-item` | word | word | last row disabled, no hover change |
| `scroll` | Geist | Geist | list scrolled, both arrows |
| `scroll-bottom` | Geist | Geist | only up arrow |
| `keyboard` | word | Presentation | keyboard highlight |
| `typeahead` | word | PDF | "p" |
| `grouped` | Markdown | Markdown | two groups + separator |
| `placeholder-open` | — | — | no active item |
| `popper` | PDF | PDF | `alignItemWithTrigger=false` |
| `item-aligned` | PDF | PDF | reference-only mode |
| `select-button` | word | — | second trigger variant |

State groups for review: **closed trigger** (default/hover/pressed/focus/
disabled/invalid/placeholder/sizes/button), **open** (open/highlighted/
checked/disabled-item/grouped/placeholder-open), **overflow** (scroll/
scroll-bottom), **keyboard** (keyboard/typeahead), **modes** (popper/
item-aligned), **theme** (light/dark), **viewport** (1440/390/touch).

## 5. Prototype validation

The prototype is captured by the same script at the same viewports, themes
and DPR. Comparison uses 1 % channel fuzz and reports changed-pixel ratio;
RMSE is kept for continuity with the repository's parity report.

| State group | Same size | Median RMSE | Median changed pixels |
|---|---:|---:|---:|
| closed trigger (default/hover/focus/invalid/placeholder/sm/lg) | 6/6 | 0.42–0.80 % | 0.00–0.01 % |
| open/highlighted/checked/disabled-item/grouped/keyboard/typeahead/popper | 6/6 | 0.90–0.94 % | 0.01 % |
| placeholder-open | 6/6 | 0.36 % | 0.01 % |
| scroll / scroll-bottom | 6/6 | 2.48 % / 1.86 % | 0.11 % / 0.06 % |
| pressed (transient) | 6/6 | 3.17 % | 0.41 % |

The residual is text and check-glyph anti-aliasing plus the scroll-arrow
gradient; structure, dimensions, colours and item states are identical. The
full table is in `captures/comparison.md`.

Reproduce:

```bash
node tools/select-study/capture.mjs --app spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/select-study/compare.mjs
```

## 6. What the spec deliberately does not encode

- Framework class names (`grid-cols-[1rem_1fr]` becomes `grid-template-columns:
  1rem 1fr`).
- Base UI / Reka component names in the prototype markup; only semantic roles.
- DOM order beyond the semantic tree (portal vs inline is a rendering detail;
  the prototype uses an absolutely positioned popup in the same stage).
- Framework animation classes; transitions are described as state changes.
- Item-aligned geometry beyond a reference capture (see §2).

## 7. OfficeSelect mapping (diagnostic, not a redesign)

| Spec element | OfficeSelect today | Delta |
|---|---|---|
| trigger | `.office-select__trigger` | closed visual close; hover border, open shadow, `size=lg` type, touch height differ |
| popup card | `.office-select__content` | fixed `18rem`, content width, `shadow-sm` |
| list | `.office-select__viewport` | no anchor width / available height |
| item | `.office-select__item` | flex, 36/40/52 px, checked fill |
| indicator | `.office-select__item-indicator` | 16 px Lucide check always wrapped |
| scroll arrows | absent | no fade/arrow affordance |
| item-aligned | absent | `position="popper"` only |
| SelectButton | absent | no second trigger |

This table is the handoff to the implementer; it is not an implementation
plan and contains no CSS patch.
