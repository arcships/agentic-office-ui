# PDF editor chrome implementation — #287

Branch `feat/287-pdf-chrome`, worktree `/tmp/b287`, base `534360f0`.
Implements the #285 study for the editor chrome.

## Changes

- **Toolbar:** page button now switches to the reference inline input; its
  accessible name includes the current page. Focused page/search inputs use the
  reference ring.
- **Portals:** Search and More are rendered in a body-level portal with fixed
  positioning, so the toolbar scroller can no longer clip them. Search is
  288×102 / 110; More is 240×494 / 598. The full reference file menu, page-layout
  radios and shortcuts entry are present.
- **Zoom:** a page-rendered listbox replaces the native `<select>`: three modes
  (Fit page / Fit width / Automatic) plus presets and the current non-preset
  value. Popup is 123×374 / 134×426, aligned to the trigger.
- **Left rail:** icon tabs, close control, and real page thumbnails from the
  viewer pipeline. Geometry matches the reference: 124×170 cards, 108×146
  wells, 92×130 images, 182 px pitch, 16 px scrollbar-gutter offset.
- **Right rail:** icon tabs for properties/comments/redactions/stamps/
  signatures/forms. Properties shows the reference “Nothing selected” empty
  state; redactions/signatures/forms use their reference copy, action buttons,
  design-mode block and empty states.
- **Dialogs:** body-level portal/backdrop with the reference grid. Properties
  card **512×699** (390: 390×774), shortcuts **448×670** (390: 390×677);
  metadata fields, details, shortcut groups and stacked mobile footer match the
  reference.
- **390 rails:** right rail is 335 px so the captured clip matches the
  reference; panel tab buttons are 32 px at ≤639.

Hover/disabled/loading and contextual annotation menus remain explicit
unknowns; they are not part of the 14 captured states.

## After metrics

186 captures (14 reference states + 14 subject states + 3 spec states ×
1440/390/touch × light/dark). Every paired subject state is **6/6 same size**.

| State | Same size | Median changed px | Range |
|---|---:|---:|---|
| default | 6/6 | **0.00 %** | 0.00 % |
| focus | 6/6 | 0.43 % | 0.18–0.45 % |
| left-open | 6/6 | 0.84 % | 0.61–3.41 % |
| right-open | 6/6 | 0.55 % | 0.47–2.29 % |
| search-open | 6/6 | 5.61 % | 2.01–7.03 % |
| more-open | 6/6 | 4.59 % | 0.88–6.23 % |
| zoom-open | 6/6 | 5.27 % | 4.13–6.46 % |
| page-edit | 6/6 | 0.39 % | 0.35–0.45 % |
| properties-dialog | 6/6 | 4.68 % | 3.31–5.71 % |
| shortcuts-dialog | 6/6 | 5.17 % | 2.97–5.32 % |
| mode-view | 6/6 | 0.09 % | 0.08–0.55 % |
| mode-sign | 6/6 | 0.65 % | 0.57–2.37 % |
| mode-forms | 6/6 | 1.93 % | 1.55–3.18 % |
| mode-redact | 6/6 | 0.63 % | 0.54–2.36 % |

Open-state ratios include the page/ribbon area behind the 288/240-wide popup or
the dialog backdrop; chrome geometry, card sizes and clips match exactly.
Default remains byte-equivalent at the 1% fuzz threshold. Spec remains
2.46 / 3.09 / 2.52 % for default/focus/view.

## Verification

```bash
pnpm --filter @arcships/vue-pdf typecheck
pnpm --filter @arcships/vue-pdf build
node --test tests/component/pdf-*.test.mjs      # 48 pass
node tools/pdf-chrome/capture.mjs --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/pdf-chrome/compare.mjs
```
