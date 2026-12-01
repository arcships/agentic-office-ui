# DOCX comments / tracked-change gutter study (issue #289)

Phase 2 content slice after chrome: **comment gutter, tracked-change cards,
resolved thread, read-only, dark/390/touch**. Reference is upstream
`docx-editor.tsx` + `docx-annotation-card.tsx`; subject is
`DocxTrackedChangeGutter.vue` inside `DocxEditor` / `DocxViewerRoot`.

Study baseline; implemented in #291
([implementation-291.md](implementation-291.md)).

## Artifacts

| Path | Purpose |
|---|---|
| `capture.mjs` | serves reference/subject/spec, drives 9 states, writes screenshots + runtime evidence |
| `compare.mjs` | gutter/card geometry + card-prototype comparison |
| `spec/index.html` | simplified reference comment/tracked/resolved card |
| `../../docs/testing/docx-annotations-learning-289.md` | corpus, passes, state graph, old-audit report, unknowns |
| `../../docs/testing/docx-annotations-study/spec.md` | card anatomy, states, mapping |
| `../../docs/testing/docx-annotations-study/gap-report.md` | measured deltas, old-audit gaps |
| `../../docs/testing/docx-annotations-study/captures/` | 126 captures + comparison + logs |

## Routes

```text
tools/extend-reference/docx-annotations-study.html?theme=light&doc=review-threads.docx
tools/vue-reference/docx-annotations-study.html?state=comments-open&theme=light
tools/docx-annotations/spec/index.html?state=comment&theme=light
```

- Reference: `DocxEditorPreview` with review fixture; comments/tracked are
  toggled by the upstream toolbar.
- Subject: production `DocxEditor` with `useDocxEditor`; initial annotation
  flags follow the requested state. Read-only binds `editable=false`.
- Spec: one 276 px reference card.

## Fixtures

| Fixture | Bytes | sha | Use |
|---|---:|---|---|
| `review-threads.docx` | 38005 | `28c5029ab40d` | comments, both, active, read-only |
| `review-threads-resolved.docx` | 40359 | `68508628e1f8` | resolved thread |
| `review-comments.docx` | 36885 | `9e8d1852f7cd` | original insert/delete fixture |
| `review-tracked-insert.docx` | 39193 | `f9f18f0704ca` | insertion only |
| `review-tracked-delete.docx` | 39199 | `b95250c8cce9` | two deletions |
| `review-threads.docx` | — | — | table/row format change |

Copies live in `tools/extend-reference/public/fixtures`,
`tools/vue-reference/public/samples` and `apps/demo/public/samples`.

## Capture

```bash
node tools/docx-annotations/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
```

States: `default`, `comments-open`, `tracked-insert`, `tracked-delete`,
`tracked-format`, `both-open`, `active-comment`, `resolved`, `read-only`.

- Reference: 9 states.
- Subject: 9 states.
- Spec: `comment`, `tracked`, `resolved`.
- Reference comments/tracked are opened through the editor toolbar.
- At 390 reference is horizontally scrolled to the annotation column; the
  subject drawer now remains inside the viewport (#291).

## Compare

```bash
node tools/docx-annotations/compare.mjs
```

Writes `captures/comparison.md` and `captures/gap-report.json`. Geometry is
reported for all states; card pixels only for the simplified prototype.

## Limitations

- Reference comments are individually positioned; there is no pane container,
  so "gutter" width is the card column (300) rather than a DOM box.
- The reference metric selector omits reply-only cards 1 and 2 even though the
  reference DOM renders them; the subject data-attribute count includes them.
- Reference at 390 is horizontally scrolled by the harness; the subject drawer
  starts offscreen (finding).
- Tracked insertion produces no gutter card on either side; it is inline-only
  and captured as a page state.
- The resolved fixture marks the thread root done in `commentsExtended.xml`.
- Drawer tab (`.docx-gutter-drawer-tab`) is not isolated; the 390 drawer starts
  offscreen. Explicit unknown.
- Tracked **move** cards are not captured: no `moveFrom` / `moveTo` fixture.
  Explicit unknown.
- Comment composer, reply submission, resolve/reopen actions and accept/reject
  behaviour are not exercised.
- Hover, selection anchors, print and RTL are explicit unknowns.
- The simplified spec models one card, not the gutter or page.
