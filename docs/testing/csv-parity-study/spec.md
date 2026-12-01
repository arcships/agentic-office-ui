# CSV viewer parity spec (#298)

Pinned reference: `extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`,
`apps/v4/components/extend/csv-viewer.tsx` (975 lines), rendered with
`@glideapps/glide-data-grid@6.0.4-alpha24` and `papaparse@5.5.3`.

Product implementation (#309): native Vue virtualized DOM `<table role="grid">`
with `papaparse`; no React, React DOM or Glide runtime.

## Surface

| Token | Reference |
|---|---|
| Root | `h-[560px] w-full flex-col overflow-hidden bg-background` |
| Toolbar | `min-h-12`, `px-3 py-2`, `gap-2`, bottom border, right aligned |
| Grid viewport | remaining 512px at 560px height |
| Row marker | number; 33px × zoom |
| Row height | 34px × zoom |
| Header height | 37px × zoom |
| Column width | first 180px, others 160px, × zoom |
| Grid chrome | full-width horizontal rules + filler column/rows |
| Zoom presets | 75, 100, 125, 150, 200 |
| Zoom select | 84px wide, 28px high |
| Icon buttons | 28×28, 16px glyph |
| Empty card | max 448px, 16px padding, 8px radius, `shadow-xs` |
| Error | centered 14px destructive text |
| Loading | centered 16px `Loading03` spinner |
| Search popover | 288px wide, 16px padding, side offset 4, aligned end |
| Search input | 32px high, 10px radius, 1px input border, 3px focus halo |
| File menu | 160px wide, two items |

## Reference theme (matched natively)

- accent `#2563eb` light / `#60a5fa` dark; accent light `#dbeafe` / `#1d4ed826`.
- text dark `#171717` / `#e5e5e5`; medium `#525252` / `#a3a3a3`;
  light `#a3a3a3` / `#737373`.
- cell `#ffffff` / `#0a0a0a`; header `#fafafa` / `#171717`;
  border `#e5e5e5` / `#262626`.
- font stack `-apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif`,
  body 13px, header 600 13px, marker 11px.
- `cellHorizontalPadding: 8×zoom`, `cellVerticalPadding: max(2, 3×zoom)`.

## Data/state graph

```text
data | file | src
  ├─ empty text/0 rows ───────────────► empty card
  ├─ fetch/read failure ─────────────► error text
  ├─ Papa rows == 0 + first error ───► error text
  └─ rows > 0 ───────────────────────► toolbar
       ├─ loading prop/read ──────────► centered spinner
       └─ ready ──────────────────────► native virtualized DOM grid
            ├─ hover cell
            ├─ select cell (single current range)
            ├─ scroll (row virtualization)
            ├─ search popover
            │   ├─ no query
            │   ├─ searching
            │   ├─ no results
            │   └─ N results: active / next / previous / clear
            ├─ zoom select open
            └─ file menu: download / upload
```

## Parsing

`Papa.parse(text, { header: true, skipEmptyLines: "greedy" })`.

- Header fields trimmed; empty titles become `Column N`.
- Surplus fields become `Extra N` columns.
- Papa errors are **not fatal when at least one row was recovered**; the
  malformed-quote fixture renders a row exactly like the reference.
- A zero-row parse with an error is the only parse-error state.
- Empty text is the empty state, not an auto-detect-delimiter error.

## Acceptance

- Same-size screenshots for every reference state at 1440/390/touch × light/dark.
- Default/grid states compare at 0.002–0.006%; open popovers at <0.12% desktop
  and <0.8% mobile; no visible blockers.
- `fetch-error` has no upstream equivalent (upstream only accepts `data`) and is
  captured subject-only.
