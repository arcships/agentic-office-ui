# Select implementation report (issue #267)

Status: **implemented; visual gate clean.** Branch `feat/267-select-implementation`,
based on the study branch (`study/263-select-learning`, PR #266) at `914597d8`.
Product scope: `packages/vue-ui/src/components/ui/OfficeSelect.vue` and
`packages/vue-ui/src/styles/ui.css`. The study shell
(`tools/vue-reference/src/study/study.css`) received two host-wiring fixes so
the subject and reference pages share the same baseline.

## 1. Spec items implemented

| Spec / gap | Implementation | Evidence |
|---|---|---|
| Popup width follows anchor width | `min-inline-size: var(--reka-select-trigger-width)` on the content | 320×411 desktop, 320×459 at 390 |
| Popup height uses available height | `max-block-size: calc(var(--reka-select-content-available-height) + 7px)` | 805 px at 1440, 745 px at 390 for 36 items |
| Scroll arrows and fade edges | up/down arrow nodes, 24 px tall, popover gradient, visible at the scroll edges | `scroll`, `scroll-bottom`; hover scrolls one row per 40 ms and clears the active row |
| Checked item: check only | removed `[data-state="checked"]` background; item grid column 1 keeps the indicator | `checked` state |
| Item density / grid | `grid-template-columns: 1rem minmax(0, 1fr)`, 4/16/4/8 padding, 28 px desktop / 32 px narrow | measured 28/32/32 |
| Coarse hit target, no visual growth | 44 px transparent `::after` on the trigger; removed the 44 px visual trigger/item heights | trigger 36 px, item 32 px at 390 touch |
| Open trigger removes shadow | `[data-state="open"]` and `[data-pressed]` clear the shadow and edge shadow | open trigger has the empty shadow |
| Hover does not change the border | removed the hover border rule | hover capture matches default |
| `aria-haspopup="listbox"` | trigger attribute | component test |
| Tab closes and returns focus | capture-phase Tab handler on the viewport closes the root and focuses the trigger | component test + probe `space-then-tab` |
| `size=lg` keeps type size | removed the `font-size: base` override | 14 px at 1440, 16 px at 390 |
| Popup elevation | `--office-ui-shadow-lg` plus the 1 px edge shadow | `open` capture |
| Placeholder open has no highlight | focus the popup, not the first row, when there is no value | `placeholder-open` capture |

## 2. Measured before → after

All dimensions are CSS px; captures are DPR 2.

| Metric | Before | After |
|---|---:|---:|
| Popup width, 1440 (12 items) | 148.6 | **320** |
| Popup width, 1440 (36 fonts) | 168.5 | **320** |
| Popup height, 1440 open / scroll | 288 / 288 | **411 / 805** |
| Popup height, 390 open / scroll | 288 / 288 | **459 / 745** |
| Item height, desktop / narrow / touch | 36 / 40 / 52 | **28 / 32 / 32** |
| Trigger height, 390 touch | 44 | **36** |
| Trigger `size=lg` font, 1440 | 16 | **14** |
| Trigger hover border sample | `#B9B9B9` | `#DEDEDE` (same as default) |
| Trigger open shadow | `0 1px 2px rgb(0 0 0 / 5%)` | empty |
| Selected row background | accent fill | **none (check indicator only)** |

Visual comparison (`docs/testing/select-study/captures/comparison.md`):

| Group | Before | After |
|---|---|---|
| Trigger states, same capture size | 4/6 | **6/6** |
| Popup states, same capture size | 0/6 | **6/6** |
| Trigger changed pixels (median) | 0.37–1.29 % | **0.01 %** |
| Popup changed pixels (median) | not comparable (size mismatch) | **0.01–0.02 %** |
| Worst subject state | — | **0.02 %** (`open`/`checked`/`keyboard`) |

The residual is text and check-glyph anti-aliasing at 1 % channel fuzz; every
state has identical capture dimensions. `trigger-lg` is 0 px.

## 3. State coverage and API decisions

The subject implements 20 of the 22 studied states. The two upstream-only
states are documented, as the issue allows:

- **`select-button`** — upstream has a second trigger renderer with the same
  chrome, but no product call site. OfficeSelect is a select root, so adding a
  popup-less button here would duplicate styling without interaction
  semantics. Use `OfficeButton` when a standalone button is needed; if the
  variant is ever required, add a separate `OfficeSelectButton`.
- **`item-aligned`** — upstream defaults `alignItemWithTrigger=true`, while
  every product call site sets `false`; the spec models popper only and has no
  item-aligned acceptance target. OfficeSelect stays `position="popper"`.
  Reka exposes `position="item-aligned"` if a future route needs it; that
  change should come with its own geometry capture.

## 4. Harness fixes (study shell only)

The first subject replay exposed two shell differences rather than component
differences:

1. `--office-font-sans` asked for `Geist`, while Fontsource registers
   `Geist Variable`; the subject fell back to system sans. The shell now maps
   the token to the loaded family, as `tools/vue-reference/src/parity.css`
   already does.
2. The reference app fades `button:active` to 60 % below 48 rem. The subject
   shell now mirrors that host rule so the pressed capture measures the
   component, not the shell. (The simplified spec prototype shows the same
   0.41 % pressed residual without it.)

Neither change touches product code.

## 5. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
node tools/select-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
node tools/select-study/compare.mjs
node tools/select-study/interaction-probe.mjs
```

Checks run for this change:

```bash
pnpm --filter @arcships/vue-ui typecheck
pnpm --filter @arcships/vue-ui build
node --test tests/component/vue-ui-primitives.test.mjs
pnpm lint:style
```
