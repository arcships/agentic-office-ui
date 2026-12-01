# CSV viewer full-corpus learning (#298)

> **Superseded by #309:** the Glide React island decision was reversed by the
> Vue purity program; the native DOM grid is documented in #309.

Status: **implemented in #298**; see
[implementation-298](csv-parity-study/implementation-298.md).

## Corpus read

- `apps/v4/components/extend/csv-viewer.tsx` (975 lines): parsing,
  `CsvFileActionsMenu`, `ToolbarTooltip`, `CsvSearchPopover`, zoom, upload,
  download and all three body states.
- `@glideapps/glide-data-grid@6.0.4-alpha24`: `DataEditor`, `GridSelection`,
  `CompactSelection`, `emptyGridSelection`, `GridCellKind.Text`, theme keys,
  row markers, `scrollToActiveCell`, `keybindings.search`, smooth scrolling and
  `getCellsForSelection`.
- `papaparse@5.5.3`: `header: true`, `skipEmptyLines: "greedy"`,
  `meta.fields`, `__parsed_extra`, recoverable quote errors.
- Existing product `CsvViewer.vue`, `csv.ts`, `tests/component/csv-viewer.test.mjs`,
  ADR #178, architecture map, attribution docs and demo route.
- The vendored snapshot carries the upstream route (`CsvViewerRoute.tsx`) and
  fixture but no upstream unit tests or docs page; the new state harness is the
  behavioral corpus for those states.

## Findings

1. The old DOM table could reproduce dimensions but not Glide's canvas text
   baseline, header markers, selection ring, hover, scroll geometry or AA.
2. The upstream parser deliberately ignores errors when it recovered rows. A
   malformed quoted field still renders a grid; only a zero-row parse shows the
   error state.
3. The upstream empty state is its own `max-w-md` card, not the shared Office
   empty state.
4. The toolbar has no leading row/column status; controls are right aligned and
   the zoom select is 84px. The shared Office toolbar's mobile wrapping rule
   must be overridden for this block.
5. Search is not marked in cells; it sets a single Glide selection and scrolls
   it into view with 48px padding. The popover shows `index / count`, the
   `Column!A1` address, previous/next and Clear.
6. Fetch error is not an upstream CSV block state because the upstream API only
   accepts `data`.
7. File download uses Papa.unparse upstream; the product keeps its public
   RFC 4180 serializer, which is a behavior-only residual.

## Decision

Adopt path A from #298: port the pinned Glide canvas via a small React island
inside the Vue component. Reproducing Glide geometry in a custom canvas would
duplicate a 6.0.4-alpha24 renderer and still fail AA parity. The Vue public API,
E2E behavior, fallback table (DOM-free/tests) and `XlsxViewer` CSV path stay
unchanged. Alias:
[ADR](../../design/csv-viewer-adr.md#2026-12-01-298--superseding-decision-port-glide).

## Risks

- Adds React 19, React DOM, Glide alpha24 and Papa as runtime dependencies.
- Bundle grows by the external runtime, loaded dynamically by the browser.
- Alpha upgrades need an ADR and a full matrix refresh.
- Canvas accessibility remains Glide's; the semantic fallback remains for
  non-canvas environments.
