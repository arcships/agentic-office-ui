# FileSystem parity study (#300)

| Artifact | Purpose |
|---|---|
| [spec.md](spec.md) | pinned geometry and state graph |
| [gap-report.md](gap-report.md) | measured deltas and residuals |
| [implementation-300.md](implementation-300.md) | implementation + verification |
| [captures/comparison.md](captures/comparison.md) | generated matrix |
| `../../../tools/file-system-parity/capture.mjs` | reference/subject states |
| `../../../tools/file-system-parity/compare.mjs` | size/changed-pixel report |

```bash
node tools/file-system-parity/capture.mjs \
  --app reference,subject \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
node tools/file-system-parity/compare.mjs
```

Reference: `tools/extend-reference/file-system-parity-study.html`; subject:
`tools/vue-reference/file-system-parity-study.html`.
