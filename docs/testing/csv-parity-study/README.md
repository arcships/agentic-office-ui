# CSV viewer parity study (#298, native #309)

| Artifact | Purpose |
|---|---|
| [spec.md](spec.md) | pinned reference geometry, theme, parser and state graph |
| [gap-report.md](gap-report.md) | measured deltas and residual unknowns |
| [implementation-298.md](implementation-298.md) | historical Glide path (superseded) |
| [implementation-309.md](implementation-309.md) | native Vue DOM grid implementation and residuals |
| [captures/comparison.md](captures/comparison.md) | generated state matrix |
| `../../../tools/csv-parity/capture.mjs` | reference/subject/spec screenshot harness |
| `../../../tools/csv-parity/compare.mjs` | size + changed-pixel report |
| `../../../tools/csv-parity/spec/index.html` | normative static metric sheet |

```bash
node tools/csv-parity/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
node tools/csv-parity/compare.mjs
```

The reference route is `tools/extend-reference/csv-parity-study.html`; the
subject route is `tools/vue-reference/csv-parity-study.html`. Both use the same
fixtures from `public/fixtures` / `public/samples`.

`tools/parity-fixtures/manifest.json` also registers a minimal pending L1
`csv-viewer` surface for the icon ledger. It is not the gate: the dedicated
204-capture matrix above is the authoritative evidence; L1 route consolidation
stays with the blocks parity program (#301).

## #309 native Vue grid

The subject is now a native virtualized `<table role="grid">`; `csv-glide.ts`,
all React/Glide imports, Glide CSS and the Glide dependency are removed.
`implementation-309.md` records geometry, checkpoints and residuals.
