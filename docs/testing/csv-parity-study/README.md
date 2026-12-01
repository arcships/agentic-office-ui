# CSV viewer parity study (#298)

| Artifact | Purpose |
|---|---|
| [spec.md](spec.md) | pinned reference geometry, theme, parser and state graph |
| [gap-report.md](gap-report.md) | measured deltas and residual unknowns |
| [implementation-298.md](implementation-298.md) | implementation and verification |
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
