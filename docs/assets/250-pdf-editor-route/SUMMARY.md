# L2 route parity report

- harness: `extend-ui-route-parity`
- upstream pin: `70fe70c6f1e1eee53954c6923f3d9f583557a57e`
- device scale factor: 2
- thresholds: geometry 0px, pixels 0.10%, channel delta 2

## Route matrix

| route | gate | status | cases | worst pixels | worst chrome | worst geometry |
|---|---|---|---|---|---|---|
| `pdf-editor` | blocking | pass | 8 | 27.309% | 0.028% | 2.48px |

## Route gates

- `pdf-editor` (blocking): blocking checks chrome-only pixels, landmarks, console errors
  full-page pixels are reported as diagnostic because the page bitmap comes from a different pinned renderer version than the reference

## Cases

### `pdf-editor`

| viewport | theme | status | pixels | chrome | geometry | failures |
|---|---|---|---|---|---|---|
| 1440x900 | light | pass-with-diagnostic | 9.437% | 0.011% | 2.17px | — (diagnostic: pixels) |
| 1440x900 | dark | pass-with-diagnostic | 9.436% | 0.010% | 2.17px | — (diagnostic: pixels) |
| 390x844 | light | pass-with-diagnostic | 27.225% | 0.015% | 2.48px | — (diagnostic: pixels) |
| 390x844 | dark | pass-with-diagnostic | 27.309% | 0.012% | 2.48px | — (diagnostic: pixels) |
| 1280x720 | light | pass-with-diagnostic | 9.453% | 0.028% | 2.17px | — (diagnostic: pixels) |
| 1280x720 | dark | pass-with-diagnostic | 9.449% | 0.023% | 2.17px | — (diagnostic: pixels) |
| 768x1024 | light | pass-with-diagnostic | 15.716% | 0.018% | 2.38px | — (diagnostic: pixels) |
| 768x1024 | dark | pass-with-diagnostic | 15.715% | 0.017% | 2.38px | — (diagnostic: pixels) |

Dominant chrome colours (background evidence):

- `1440x900/light`: reference `#fcfcfc` 91.74% vs subject `#fcfcfc` 91.74%
- `1440x900/dark`: reference `#0d0d0d` 91.74% vs subject `#0d0d0d` 91.74%
- `390x844/light`: reference `#fcfcfc` 83.97% vs subject `#fcfcfc` 83.97%
- `390x844/dark`: reference `#0d0d0d` 83.95% vs subject `#0d0d0d` 83.95%
- `1280x720/light`: reference `#fcfcfc` 91.74% vs subject `#fcfcfc` 91.74%
- `1280x720/dark`: reference `#0d0d0d` 91.74% vs subject `#0d0d0d` 91.74%
- `768x1024/light`: reference `#fcfcfc` 91.04% vs subject `#fcfcfc` 91.04%
- `768x1024/dark`: reference `#0d0d0d` 91.03% vs subject `#0d0d0d` 91.03%

Classified differences (product block, scaffolding excluded):

| id | category | blocking | status |
|---|---|---|---|
| `pdf-editor-page-raster-renderer-version` | environment | no | accepted |
| `pdf-editor-page-raster-size-rounding` | product-component | no | open |

Excluded scaffolding (never compared):

- `reference` `[data-slot="code"]` — The docs page renders a usage code block under the preview; the product region ends at [data-slot="pdf-editor"].
- `reference` `[data-slot="component-preview"]` — Docs preview card (rounded border, page margins) wraps the product component; the harness reproduces only its box metrics so both regions receive the same width.
- `subject` `.nav` — Global demo navigation above the page. The capture hides it so the product region sits in the reference host shell instead of below a sticky nav.
- `subject` `[data-testid="pdf-editor-page"] > :not(.viewer-container)` — Demo-only page header, sample/status grid and runtime diagnostics; the upstream docs page has none of them.
- `subject` `[data-route-region="editor"]` — Demo frame (1px border, radius, overflow) that wraps the editor; only its box metrics are reproduced on the reference side.

## Landmark geometry

Deltas are `subject - reference` for each landmark box relative to its region origin.

| route | case | landmark | Δx | Δy | Δw | Δh | tolerance | status |
|---|---|---|---|---|---|---|---|---|
| `pdf-editor` | 1440x900/light | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/light | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/light | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/light | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/light | page1 | -0.08 | +0.00 | +0.16 | +0.17 | 1px | pass |
| `pdf-editor` | 1440x900/light | page1Raster | -1.08 | -1.00 | +2.16 | +2.17 | 3px | pass |
| `pdf-editor` | 1440x900/dark | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/dark | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/dark | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/dark | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1440x900/dark | page1 | -0.08 | +0.00 | +0.16 | +0.17 | 1px | pass |
| `pdf-editor` | 1440x900/dark | page1Raster | -1.08 | -1.00 | +2.16 | +2.17 | 3px | pass |
| `pdf-editor` | 390x844/light | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/light | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/light | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/light | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/light | page1 | -0.16 | +0.00 | +0.33 | +0.48 | 1px | pass |
| `pdf-editor` | 390x844/light | page1Raster | -1.16 | -1.00 | +2.33 | +2.48 | 3px | pass |
| `pdf-editor` | 390x844/dark | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/dark | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/dark | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/dark | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 390x844/dark | page1 | -0.16 | +0.00 | +0.33 | +0.48 | 1px | pass |
| `pdf-editor` | 390x844/dark | page1Raster | -1.16 | -1.00 | +2.33 | +2.48 | 3px | pass |
| `pdf-editor` | 1280x720/light | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/light | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/light | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/light | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/light | page1 | -0.08 | +0.00 | +0.16 | +0.17 | 1px | pass |
| `pdf-editor` | 1280x720/light | page1Raster | -1.08 | -1.00 | +2.16 | +2.17 | 3px | pass |
| `pdf-editor` | 1280x720/dark | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/dark | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/dark | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/dark | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 1280x720/dark | page1 | -0.08 | +0.00 | +0.16 | +0.17 | 1px | pass |
| `pdf-editor` | 1280x720/dark | page1Raster | -1.08 | -1.00 | +2.16 | +2.17 | 3px | pass |
| `pdf-editor` | 768x1024/light | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/light | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/light | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/light | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/light | page1 | -0.16 | +0.00 | +0.33 | +0.38 | 1px | pass |
| `pdf-editor` | 768x1024/light | page1Raster | -1.16 | -1.00 | +2.33 | +2.38 | 3px | pass |
| `pdf-editor` | 768x1024/dark | root | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/dark | toolbar | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/dark | ribbon | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/dark | viewport | +0.00 | +0.00 | +0.00 | +0.00 | 0px | pass |
| `pdf-editor` | 768x1024/dark | page1 | -0.16 | +0.00 | +0.33 | +0.38 | 1px | pass |
| `pdf-editor` | 768x1024/dark | page1Raster | -1.16 | -1.00 | +2.33 | +2.38 | 3px | pass |

