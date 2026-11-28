# L3 visual audit report — #212

## Scope completed

### PDF viewer route (available reference)

- 1440x900 light/dark + 390x844 light, default state.
- 7 native-resolution tiles, all reviewed by a `deepseek-v4.1-flash` vision agent.
- Confirmed: **one extra page drop shadow** in the subject (desktop + mobile).
- Fixed in #213 / PR #214; after fix L2 route chrome is 0.000% and a blind crop review reports no shadow/halo.
- Uncertain: 1px page offset / dark halo; measurement-only, not visually perceptible at 1:1; kept as diagnostic, no issue.

### L1 office surfaces

At 1440x900 light/dark, default state, every committed office surface pair is
byte-identical between reference and subject:

| Surface | light | dark |
|---|---|---|
| pdf-toolbar | identical | identical |
| pdf-sidebar | identical | identical |
| docx-toolbar | identical | identical |
| docx-sidebar | identical | identical |
| pptx-toolbar | identical | identical |
| pptx-sorter | identical | identical |
| xlsx-toolbar | identical | identical |
| xlsx-sheet-tabs | identical | identical |
| xlsx-status-bar | identical | identical |
| xlsx-ribbon | identical | identical |

16/16 pairs had equal SHA-256; no visual candidate can exist when the encoded
PNG bytes are equal. XLSX toolbar/ribbon also received an independent blind
vision pass; all initial impressions were rejected by 3x stack crops.

## Coverage limits

The following routes do not yet have a pinned upstream route reference in the
repo, so they cannot be honestly L3-audited end to end:

- `/docx-viewer`, `/docx-editor`
- `/xlsx-viewer`
- `/pptx-viewer` (including presenter)
- `/csv-viewer` (DOM table vs upstream Glide)
- `/file-system`, `/schema-builder`, `/file-components`
- surface/headless routes

Their chrome surfaces are covered by the L1 byte-identical table above. Route
composition, dialogs, menus, scroll states and responsive layout remain in the
follow-up route-reference work.

## Evidence

- PDF page-shadow crops: `docs/assets/visual-audit/212/pdf-page-shadow/`
- PDF route after fix: `output/ui-parity-routes` (local audit run)
- L1 surface hashes: `output/ui-parity/report.json` (local audit run)
