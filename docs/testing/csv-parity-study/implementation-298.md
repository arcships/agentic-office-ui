# CSV viewer parity implementation — #298

> **Superseded by #309:** the React/Glide island described here was removed; see
> [implementation-309.md](implementation-309.md) for the native Vue grid.

Branch `feat/298-csv-parity`, worktree `/tmp/b298`, base `162245de`.

## Path

Path A from #298: port the pinned Glide canvas instead of approximating it.

- `packages/vue-ui/src/csv-glide.ts` mounts
  `@glideapps/glide-data-grid@6.0.4-alpha24` through React 19.2.7 /
  React DOM 19.2.7. The island is created dynamically only in a browser with a
  2D canvas context; the Vue component and public API stay unchanged.
- `packages/vue-ui/src/csv-papa.ts` uses `papaparse@5.5.3` with the upstream
  `header: true` / `skipEmptyLines: "greedy"` semantics, including
  `__parsed_extra` columns and recoverable quote errors.
- React/Glide/Papa are externalized from the library build and declared as
  runtime dependencies. The ADR records the alpha pin and upgrade rule.

## UI

- Reference toolbar: 48px, right aligned, circled zoom icons, 84px zoom select,
  search popover (288px, `n / count`, `Column!A1`, previous/next, Clear), 160px
  file menu.
- Empty card, error text, and 16px loading spinner use the reference DOM instead
  of shared Office state components.
- Glide canvas copies the reference theme, row height 34, header 36, first
  column 180 / others 160, row markers, multi-row selection model, smooth
  scrolling and search selection.
- Mobile keeps the 48px single-row toolbar by overriding the shared narrow
  toolbar wrap for CSV; the search popover is clamped inside 390.
- DOM-free environments keep the semantic, virtualized table fallback.

## Evidence

Harness: `tools/csv-parity/capture.mjs` + `compare.mjs`, reference
`/csv-parity-study.html`, subject `/csv-parity-study.html`, static spec
`tools/csv-parity/spec/index.html`.

`204` captures (198 reference/subject plus 6 spec) at
1440×900, 390×844 and 390×844 touch, light/dark. Every reference state is
same-size. Selected deltas:

| State | Desktop | Mobile |
|---|---:|---:|
| default / wide / long | 0.002% | 0.006% |
| selection / hover / scroll | 0.002% | 0.006% |
| parse recovery / fatal error | 0.002% | 0.006% |
| loading | 0.005% | 0.017% |
| empty | 0.005–0.013% | 0.18–0.20% |
| file menu | 0.037–0.042% | 0.30–0.59% |
| zoom menu | 0.005–0.006% | 0.02–0.03% |
| search open/active/next | 0.07–0.12% | 0.56–0.75% |

No visible blockers; the remaining mobile delta is portalled popover collision
offset and DOM text AA. Fetch error is captured subject-only because upstream
has no fetch state.

## Verification

```bash
node tools/csv-parity/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/csv-parity/compare.mjs
node --test tests/component/csv-viewer.test.mjs
pnpm --filter @arcships/vue-ui typecheck
pnpm --filter @arcships/vue-ui build
pnpm lint:style
```

L1: `pnpm ui:parity -- --only csv-viewer --gate-mode all` passes **8/8**
(1440/1280/768/390 × light/dark) with zero geometry, channel or diff-pixel
violations. A representative dark-theme regression set
(`button,input,tooltip,docx-toolbar,pptx-toolbar`) also passes 224/224 with only
the existing #169 waived destructive-button fill.

Component contract: 18/18 CSV tests pass, including recoverable vs fatal parse,
empty/error/loading, upload, UTF-16, `src`, search/selection, zoom and download.

## Residual unknowns

- Glide alpha24 canvas AA is platform/DPR-dependent; matrix pins Chromium DPR2.
- Download bytes use the product RFC 4180 serializer, not `Papa.unparse`.
- Fetch error has no reference comparison.
- Canvas a11y is Glide's; semantic fallback remains for non-canvas hosts.
