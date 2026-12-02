# SchemaBuilder parity study (#299)

| Artifact | Purpose |
|---|---|
| [spec.md](spec.md) | pinned geometry/type/state contract |
| [gap-report.md](gap-report.md) | measured deltas and residuals |
| [implementation-299.md](implementation-299.md) | historical implementation (JSON wrapper superseded) |
| [implementation-310.md](implementation-310.md) | Vue-native JSON view and purity result |
| [host-follow-up-339.md](host-follow-up-339.md) | host chrome/Events panel removal deferred from #339 |
| [captures/comparison.md](captures/comparison.md) | generated matrix |
| `../../../tools/schema-parity/capture.mjs` | reference/subject screenshot + interaction harness |
| `../../../tools/schema-parity/compare.mjs` | size/changed-pixel report |

```bash
node tools/schema-parity/capture.mjs \
  --app reference,subject \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
node tools/schema-parity/compare.mjs
```

Reference route: `tools/extend-reference/schema-parity-study.html`;
subject route: `tools/vue-reference/schema-parity-study.html`. The study covers
Form, hover/focus, enum collapse, type menu, array editor/menu, JSON, empty,
drag, validation, read-only, loading and error. The last four are subject-only
because upstream has no equivalent host state.
