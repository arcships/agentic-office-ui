# Select study harness (issue #265)

This directory is the reproducible harness for the Select learning pilot. It
is study tooling only; it does not change `OfficeSelect` or any product file.

## What is here

| Path | Purpose |
|---|---|
| `fixtures.json` | shared copy (formats + 36 font families) for both harnesses |
| `capture.mjs` | static servers + Playwright; writes state screenshots and runtime evidence |
| `compare.mjs` | pairs reference/subject/spec, writes `captures/gap-report.json` and `comparison.md` |
| `interaction-probe.mjs` | replays keyboard/pointer transitions and writes `interaction-probe.json` |
| `spec/index.html` | minimal plain-HTML prototype of the learned model |
| `../../docs/testing/select-learning-263.md` | the learning record |
| `../../docs/testing/select-study/spec.md` | semantic tree, constraints, tokens, states |
| `../../docs/testing/select-study/gap-report.md` | subject gap report |
| `../../docs/testing/select-study/captures/` | 378 state captures + comparison artifacts |

## Harness routes

Both apps expose one state per page load:

```text
tools/extend-reference/select-study.html?state=open&theme=light
tools/vue-reference/select-study.html?state=open&theme=light
```

The reference route imports the **full upstream Select** from
`src/upstream/components/ui/select.tsx` (Base UI root, popup, scroll arrows,
item indicator). The subject route imports `OfficeSelect` from the workspace
source. The spec is served directly from the repo root:

```text
/tools/select-study/spec/index.html?state=open&theme=light
```

## Build

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
```

The reference app build is a normal Vite build. The subject app needs the
workspace `dist` packages (`office-runtime`, `docx-core`, `xlsx-core`) built
first; `reference-build.mjs` does that.

## Capture

```bash
node tools/select-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
```

- `390x844:touch` runs a `hasTouch` + `isMobile` context so
  `@media (pointer: coarse)` applies. `390x844` is the narrow desktop-pointer
  variant.
- The script waits for `document.fonts.ready`, freezes animations, performs
  the state action, and clips the union of the stage and the portalled popup.
- `captures/capture-log.json` records geometry, item highlighted/selected/
  disabled state, popup attributes, scroll offsets and computed styles.

Playwright is resolved from `PLAYWRIGHT_MODULE` or the mise install at
`~/.local/share/mise/installs/playwright/latest/node_modules/playwright`.
The browsers are the machine's Playwright cache (Chromium); no download is
performed.

## Compare

```bash
node tools/select-study/compare.mjs
```

Writes:

- `captures/gap-report.json` — per state/viewport/theme dimensions, RMSE,
  changed-pixel ratio;
- `captures/comparison.md` — summary tables;
- `captures/compare/reference-subject/**` — side-by-side PNGs;
- `captures/compare/reference-spec/**` — side-by-side PNGs.

RMSE is only computed when both images have identical dimensions. A missing
RMSE is a layout divergence, which is the intended finding for popup states.

## Interaction probe

```bash
node tools/select-study/interaction-probe.mjs
```

Scenarios: keyboard navigation (Enter/Arrow/Home/End/Escape), typeahead and
commit, disabled skip, Space/Tab, ArrowDown on a closed trigger, outside
click, disabled hover, scroll-arrow hover. Each step records expanded state,
popup presence, highlighted item, selected item, focus and scrollTop.

## State ids

`trigger-default`, `trigger-hover`, `trigger-pressed`, `trigger-focus`,
`trigger-disabled`, `trigger-invalid`, `trigger-placeholder`, `trigger-sm`,
`trigger-lg`, `open`, `highlighted`, `checked`, `disabled-item`, `scroll`,
`scroll-bottom`, `keyboard`, `typeahead`, `grouped`, `item-aligned`, `popper`,
`placeholder-open`, `select-button`.

Subject N/A: `select-button`, `item-aligned`.
Spec N/A: `item-aligned` (documented but not modeled; see `spec.md` §2).

## Limitations

- The reference route is a study surface, not a new parity matrix entry; it is
  deliberately not registered in `tools/parity-fixtures/manifest.json`.
- Captures freeze animations; `data-starting-style` / `data-ending-style`
  frames are not validated.
- `390x844-touch` applies coarse-pointer CSS, but Playwright still drives
  mouse-pointer events. Real touch event sequences are not replayed.
- The spec prototype models popper mode, not item-aligned mode.
- No independent second reader was run in this task.
