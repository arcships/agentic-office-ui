# Bare host mode — #339

Status: implemented on `fix/339b`.

## Usage

The demo uses hash routing. Block routes are **bare by default**:

```text
/?theme=light#/csv-viewer
/?theme=light#/file-system
/?theme=light#/schema-builder
```

Use `?demo=1` to restore the old docs/demo page (nav, page header, controls,
status copy, Events panel):

```text
/?theme=light#/csv-viewer?demo=1
/?theme=light#/file-system?demo=1
/?theme=light#/schema-builder?demo=1
```

`?bare=1` remains a no-op compatibility alias for the default. The route policy
lives in `apps/demo/src/lib/host-layout.ts`; `App.vue` hides the demo nav and the
three pages hide their host chrome through that helper. Non-block routes keep
the demo nav unconditionally.

No block internals were edited; the host only changes the wrapper height and
visibility of host chrome.

## Captures

Screenshots and measurements:
[`screenshots/`](screenshots/) and
[`screenshots/observations.json`](screenshots/observations.json).

| Surface | Bare 1440 | Reference 1440 | Bare 390 | Reference 390 |
|---|---|---|---|---|
| CSV | 1406×866 block | 1404×512 canvas stage | 362×788 block | 354-wide stage, 511 canvas |
| File System | 1406×866 block | 1404×620 wrapper | 366×812 block | 354-wide wrapper, 620 |
| Schema Builder | 1406×866 block | 1404×720 wrapper | 366×812 block | 354-wide wrapper, 720 |

Measurements are CSS pixels from `getBoundingClientRect()` where the selector
exists; reference schemas render without the same root class, so its wrapper
dimensions come from the route shell and screenshot geometry.

## Observed

### Chrome removal

At both 1440 and 390 on all three bare routes:

- demo navigation: absent (`nav` count 0);
- Events panel: absent (`aside` with “Events” count 0);
- demo page header: absent (reference/bare header count 0, except the
  SchemaBuilder block's own description line);
- body height equals the viewport (900 / 844), with no page scroll.

Non-block routes keep the demo chrome. `?demo=1` on a block route restores the
same non-bare markup; no block internals were removed.

### CSV

- Bare block fills the viewport: 1406×866 at 1440, 362×788 at 390.
- Reference component remains its fixed 560px stage: canvas 1404×512 at 1440,
  354×511 at 390.
- Bare page contains only the single viewer; the Empty/Error/Loading examples
  and page status header are absent.
- The bare table is still the Vue DOM table, not Glide canvas. This is the
  intentional #309 divergence and remains visible.
- At 390, the bare table is 362 wide and horizontally overflows; the reference
  is a 354-wide canvas with the same first-two-column view.

Screenshots:
[bare CSV 1440](screenshots/bare-csv-1440.png) ·
[reference CSV 1440](screenshots/reference-csv-1440.png) ·
[bare CSV 390](screenshots/bare-csv-390.png) ·
[reference CSV 390](screenshots/reference-csv-390.png)

### File System

- Bare block fills the viewport: 1406×866 / 366×812.
- Reference wrapper is 1404×620 / 354×620.
- Bare keeps the page's block title `Workspace`; reference title is `Files`.
  That title is passed by the host, not demo page chrome.
- Bare keeps the demo fixture: 5 items with `Archive` and
  `board-deck-q4.pptx`; reference fixture has 4 items.
- Bare toolbar and icon grid otherwise show the same view switcher, sort,
  filter, search, folder tiles, and footer count as the non-bare block.

Screenshots:
[bare FS 1440](screenshots/bare-fs-1440.png) ·
[reference FS 1440](screenshots/reference-fs-1440.png) ·
[bare FS 390](screenshots/bare-fs-390.png) ·
[reference FS 390](screenshots/reference-fs-390.png)

### Schema Builder

- Bare block fills the viewport: 1406×866 / 366×812.
- Reference wrapper is 1404×720 / 354×720.
- Bare still passes the demo block description
  “Invoice extraction schema used by the review surfaces.”; reference passes no
  description, so the bare block has one extra description line above the tabs.
- Bare uses the demo schema (12 fields, 3 tables); reference uses its sample
  schema (5 tables), so table/field content is not a layout comparison.
- Form/JSON tabs, drag handles, table columns, and JSON view remain unchanged
  from the block; only the host Events panel is removed.

Screenshots:
[bare Schema 1440](screenshots/bare-schema-1440.png) ·
[reference Schema 1440](screenshots/reference-schema-1440.png) ·
[bare Schema 390](screenshots/bare-schema-390.png) ·
[reference Schema 390](screenshots/reference-schema-390.png)

## Remaining visual deltas

1. **Height:** bare blocks intentionally fill the viewport (866 / 812), while
   reference components remain fixed at 560/620/720. At 390 the delta is
   +228/+192/+92 px respectively.
2. **CSV renderer:** DOM table vs Glide canvas (#309), intentionally unchanged.
3. **CSV 390 width:** bare block is 362–366 px wide vs reference 354; the extra
   width comes from the demo shell’s 14/12 px stage inset.
4. **Host-provided block props:** File System title `Workspace` vs `Files`;
   SchemaBuilder description line; both remain in bare mode because they are
   block host props, not page chrome.
5. **Fixtures:** File System 5 vs 4 items; SchemaBuilder demo vs reference
   schema. These are data differences, not host chrome.
6. **Schema table content:** current 3 tables/12 fields vs reference 5 tables;
   block internals were not changed.
7. **No pixel diff:** the remaining differences are structural and fixture
   driven; the bare capture is for host-chrome verification, not a pixel gate.

## Verification

- `pnpm build` — **PASS** (25/25 tasks).
- `pnpm test:component` — **PASS** (all 27 + 17 regression tests; suite PASS).
- `node --test tests/unit/demo-host-layout.test.mjs` — **PASS**.
- Playwright: one corrected sequential capture pass at 1440×900 and 390×844,
  light theme; browser and both local servers closed afterward.
- No block component, model, or behavior files were changed.
