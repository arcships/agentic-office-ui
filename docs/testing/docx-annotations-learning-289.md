# DOCX comments / tracked-change gutter learning — #289 Phase 2

Status: **study complete for the annotation content slice; implemented in #291**
([implementation-291.md](docx-annotations-study/implementation-291.md)).
Worktree `/tmp/b289`, branch `study/289-docx-annotations`, base `085461d8`.

| Artifact | Purpose |
|---|---|
| [docx-annotations-study/README.md](docx-annotations-study/README.md) | build/capture/compare |
| [docx-annotations-study/spec.md](docx-annotations-study/spec.md) | card anatomy, states, mapping |
| [docx-annotations-study/gap-report.md](docx-annotations-study/gap-report.md) | measured deltas, old-audit gaps |
| `tools/docx-annotations/spec/index.html` | simplified reference card |
| `tools/extend-reference/src/study/DocxAnnotationsStudy.tsx` | reference route |
| `tools/vue-reference/src/study/DocxAnnotationsStudy.vue` | subject route |
| `tools/docx-annotations/capture.mjs` | 126-capture matrix |
| `docs/testing/docx-annotations-study/captures/` | captures, comparison, evidence |

## 1. Scope

- comments closed/open;
- active comment card;
- resolved thread;
- tracked insertion, deletion and table/row format;
- read-only;
- dark, 390 and touch;
- reference/subject card anatomy.

Excluded: comment creation/reply submission, resolve/reopen round-trip,
accept/reject behavior, inline revision marks, print/export.

## 2. Verdict

The gutter is **not a shared surface**. Reference cards are display cards in a
~300 px column; subject cards are authoring cards in a 240 px pane.

At 1440:

| State | Reference | Subject |
|---|---|---|
| comments-open | 8 cards, **276×120** | 9 cards, **240×110** |
| tracked-insert | 0 cards (inline only) | 0 cards (inline only) |
| tracked-delete | 1, 276×72 | 1, 240×92 |
| tracked-format | 2, 276×72 | 2, 240×92 |
| both-open | 10, 276×120 | 11, 240×110 |
| active-comment | 8, no active ring | 9, active ring |
| resolved | 8, **Resolved badge** | **6, resolved thread omitted** |
| read-only | 10, 120 high | 11, **85 high** |

At 390 the subject drawer starts at **x=323, right=603**, outside the 390
viewport; only 75 px is visible. Reference keeps 276 cards and the harness
scrolls the page to them.

Dark mode is the largest palette gap: reference cards are dark; subject cards
stay cream (`#fffbeb` / `#fef2f2` / `#f0fdf4` / `#eff6ff`) on a dark rail.

The simplified reference card reproduces 276×(119/72/119) at **4.82–8.77 %**
changed pixels (1 % fuzz) across comment/tracked/resolved and six axes.

## 3. Corpus

### 3.1 Upstream

| File | Lines | sha | Read |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/components/extend/docx-editor.tsx` | 2452 | `09251df47e04` | Comment/tracked toggles 1143–1161; render 2042, 2432 |
| `tools/extend-reference/src/upstream/components/extend/docx-annotation-card.tsx` | 186 | `c913fe9af59c` | Full |
| `tools/extend-reference/src/upstream/components/extend/docx-viewer.tsx` | 1660 | `8a0c3c1c2889` | Gutter/comments integration |
| `tools/vue-reference/src/surfaces/DocxToolbarSurface.vue` | 60 | `25a7e0ede3d2` | Viewer toolbar L1 |
| `tests/visual/extend/docx-toolbar` | 32 PNG | — | 4 states × 4 × 2 |
| `tests/visual/extend/docx-sidebar` | 24 PNG | — | 3 states × 4 × 2 |

### 3.2 Subject

| File | Lines | sha |
|---|---:|---|
| `packages/vue-docx/src/components/DocxTrackedChangeGutter.vue` | 922 | `b35a30d9f400` |
| `packages/vue-docx/src/components/DocxViewerRoot.vue` | 1991 | `447ae5abcdc0` |
| `packages/vue-docx/src/components/DocxViewerToolbar.vue` | 1144 | `8c7d55bb8028` |
| `packages/vue-docx/src/components/DocxEditor.vue` | 1155 | `6e5a39799cbf` |
| `packages/vue-docx/src/composables/editor-comments.ts` | 274 | `dee6fd848431` |
| `packages/vue-docx/src/composables/useDocxComments.ts` | 51 | `76ebf4a2996c` |
| `packages/vue-docx/src/composables/useDocxTrackChanges.ts` | 75 | `ef2ef9ed2d33` |
| `packages/vue-docx/src/components/gutter-metrics.ts` | 183 | `fa52b2926fa0` |
| `packages/vue-docx/src/composables/gutter-layout.ts` | 192 | `13fd121ec5e9` |
| `packages/vue-docx/src/render/paragraph-runs-annotation.ts` | 49 | `8b4fa85adcef` |
| `tests/component/docx-annotation-gutter.test.mjs` | 743 | `d0ca5a81e361` |
| `tests/component/docx-comment-ranges.test.mjs` | 529 | `446586c53b30` |
| `tests/component/docx-revision-display.test.mjs` | 499 | `b3f3e0189a8a` |

### 3.3 Fixtures and evidence

| Fixture | Bytes | sha |
|---|---:|---|
| `tools/extend-reference/public/fixtures/review-threads.docx` | 38005 | `28c5029ab40d` |
| `tools/extend-reference/public/fixtures/review-threads-resolved.docx` | 40359 | `68508628e1f8` |
| `tools/extend-reference/public/fixtures/review-comments.docx` | 36885 | `9e8d1852f7cd` |
| `tools/extend-reference/public/fixtures/review-tracked-insert.docx` | 39193 | `f9f18f0704ca` |
| `tools/extend-reference/public/fixtures/review-tracked-delete.docx` | 39199 | `b95250c8cce9` |

`review-threads` has 11 comments and 1 deletion + 1 row-format change.
`review-threads-resolved` marks root paraId `1A2B3C01` with `w15:done="1"`.
The insert/delete fixtures remove the opposite revision family from
`review-comments`.

New captures: **126** — 9 states, ref 54 / subject 54 / spec 18.

## 4. Pass notes

### Pass 1 — structure

Upstream `DocxEditor` toolbar owns `Show tracked changes` and `Show comments`
(`docx-editor.tsx:1143-1161`). The engine places annotation cards in a column
to the right of the page; the repo's display renderer is
`docx-annotation-card.tsx`: a 276 px Card with author/date, badge, anchor chip
and snippet. It is display-only.

Subject `DocxTrackedChangeGutter.vue` owns a 240 px pane (`left: calc(100% +
16px)`, `width: 240`), positions cards and implements actions: Reply, Resolve,
Delete, Accept, Reject, plus an inline composer. It switches to a drawer at
narrow widths and hard-codes light card colors.

`DocxViewerRoot` gates `showTrackedChanges` / `showComments` and groups
annotations per page (`:461-852`). `DocxViewerToolbar` exposes the toggle menu
items (`:515-536`).

### Pass 2 — state

Reference state: comments visible, tracked visible, resolved per
`commentsExtended`, active card from page marker/hover, read-only.
Subject state adds activeAnnotationId, actions, composer, drawer open/closed.

### Pass 3 — layout

Reference card 276×120; tracked 276×72; column ~300; page right edge.
Subject card 240×110; tracked 240×92; pane 240×1056; drawer 280 at 390.
Subject cards have a header row, snippet, action row and date.

### Pass 4 — tests/old audits

L1 only has `docx-toolbar` (32) and `docx-sidebar` (24). Neither covers the
annotation gutter. Route #244 audits toolbar labels only. `docx-ui-stories.md`
records the gutter shell migration and component tests, but no visual state
evidence.

### Pass 5 — runtime

126 captures. Comments, both-open, active, resolved, read-only, insert/delete/
format, dark/390/touch. Reference images are card-column crops; subject images
are pane/drawer crops. Card counts and geometry are in `comparison.md`.

### Pass 6 — corrections

- At 390 the reference cards were outside the viewport; the harness scrolls the
  reference page to the annotation column. Subject drawer still starts at x323.
- Initial reference capture selected a single card wrapper, not the whole
  column; the clip is now the union of annotation cards.
- The resolved fixture was initially marked in `comments.xml`; the parser reads
  `w15:done` from `commentsExtended.xml`, so the fixture was corrected there.

## 5. Vocabulary

`DocxTrackedChangeGutter`, `DocxAnnotationCard`, `gutter`, `comment card`,
`tracked-change card`, `resolved`, `insertion`, `deletion`, `format-change`,
`drawer`, `anchor`, `badge`, `snippet`, `composer`.

## 6. State graph

### 6.1 Entities

```
DocxEditor
├─ page surface
└─ annotation gutter (reference ~300; subject 240/280)
   ├─ comment cards (Comment / Reply / Resolved)
   ├─ tracked cards (Inserted / Removed / Moved / Formatted)
   ├─ actions (subject: Reply/Resolve/Delete/Accept/Reject)
   └─ drawer tab (subject, narrow viewport)
```

### 6.2 States with evidence

| State | Evidence | Result |
|---|---|---|
| default | no gutter | 0 cards both |
| comments-open | `docx-editor.tsx:1158`; capture | ref 8×276×120; subj 9×240×110 |
| tracked-insert | fixture insert-only | 0 gutter cards both; inline page mark |
| tracked-delete | fixture delete-only | 1 vs 1; 276×72 vs 240×92 |
| tracked-format | `review-threads` row change | 2 vs 2; 276×72 vs 240×92 |
| both-open | comments + tracked | 10 vs 11 |
| active-comment | click card | subject ring; reference no ring |
| resolved | `w15:done` | ref 8 + Resolved badge; subj 6, no resolved card |
| read-only | `editable=false` | ref 10×120; subj 11×85 |
| dark | all open | ref dark card; subj cream |
| 390 drawer | viewport | ref 276 scrolled; subj x323–603 clipped |

### 6.3 Transitions

| From | Event | To | Evidence |
|---|---|---|---|
| toolbar | Show comments | comments gutter | `docx-editor.tsx:1158`; subject `DocxViewerToolbar.vue:515-536` |
| toolbar | Show tracked changes | tracked gutter | `docx-editor.tsx:1144` |
| page marker | activate comment | active card | subject `DocxTrackedChangeGutter.vue:689-696` |
| card | Reply | composer | `:120-200` |
| card | Resolve | resolved state | `:160-180` |
| card | Accept/Reject | revision decision | `:120-145`; host `decidable` |
| narrow | drawer tab | open/close | `:25-50`, `:498-507` |

## 7. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "Gutter is a shared component." | Reference uses engine-positioned cards; subject has a pane. | DOM |
| "Cards are the same width." | 276 vs 240/279. | metrics |
| "Tracked insertion is a card." | Both render 0 gutter cards; inline only. | fixtures |
| "Resolved is a badge only." | Subject omits the resolved thread entirely. | resolved state |
| "Read-only only disables actions." | Subject card height drops 110→85. | metrics |
| "Dark is tokenized." | Subject card colors are hard-coded cream/red/blue. | CSS 716-762 |
| "390 uses a drawer inside the viewport." | Drawer starts x323, right603. | metrics |
| "L1 covers annotations." | Toolbar/sidebar only. | manifests |

## 8. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| Drawer tab | Subject `.docx-gutter-drawer-tab` not isolated; 390 drawer starts offscreen. | explicit unknown |
| Tracked move | No `moveFrom` / `moveTo` fixture in the corpus. | explicit unknown |
| Comment composer | Not submitted/captured. | explicit unknown |
| Resolve/reopen/delete round-trip | Actions not exercised. | unknown |
| Accept/reject behavior | Not exercised. | unknown |
| Inline revision marks | Page-level, not card-level. | partial |
| Hover/focus card states | Not captured. | unknown |
| Print/export annotations | Out of slice. | unknown |
| RTL gutter | Not captured. | unknown |
| Real touch | Chromium `hasTouch` only. | partial |
| Independent second reader | Not performed. | **not done** |

## 9. What old audits missed

1. **No L1 annotation surface.** `docx-toolbar` and `docx-sidebar` are viewer
   chrome, not the gutter.
2. **Route #244 only names the toggles**; no open state, no cards.
3. **Story tests cover behavior** (743 + 529 + 499 lines), not visual card
   parity.
4. **Resolved content loss** invisible to open-comment screenshots.
5. **Dark hard-coded cards** invisible to token audits.
6. **390 drawer origin** invisible to desktop-only checks.

## 10. Method assessment

**What worked**

- Full review fixtures exposed comment/reply/resolved/format states.
- Card-column crops isolated annotation chrome from page raster.
- Separate insert/delete/format fixtures made tracked kinds measurable.
- The reference-card spec validated at 4.82–8.77 %.

**Cost**

- Reference cards are engine-positioned (no pane DOM); clip logic needed a
  union of card boxes.
- 390 required scrolling the reference page to the annotation column.
- Resolved metadata lives in `commentsExtended.xml`, not `comments.xml`.

## 11. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
node tools/docx-annotations/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
node tools/docx-annotations/compare.mjs
```

## 12. Evidence index

| Artifact | Link |
|---|---|
| comments open | [reference](docx-annotations-study/captures/reference/1440x900/light/comments-open.png) / [subject](docx-annotations-study/captures/subject/1440x900/light/comments-open.png) |
| tracked delete | [reference](docx-annotations-study/captures/reference/1440x900/light/tracked-delete.png) / [subject](docx-annotations-study/captures/subject/1440x900/light/tracked-delete.png) |
| tracked format | [reference](docx-annotations-study/captures/reference/1440x900/light/tracked-format.png) / [subject](docx-annotations-study/captures/subject/1440x900/light/tracked-format.png) |
| resolved | [reference](docx-annotations-study/captures/reference/1440x900/light/resolved.png) / [subject](docx-annotations-study/captures/subject/1440x900/light/resolved.png) |
| read-only | [reference](docx-annotations-study/captures/reference/1440x900/light/read-only.png) / [subject](docx-annotations-study/captures/subject/1440x900/light/read-only.png) |
| 390 drawer | [subject](docx-annotations-study/captures/subject/390x844/light/comments-open.png) |
| dark | [reference](docx-annotations-study/captures/reference/1440x900/dark/comments-open.png) / [subject](docx-annotations-study/captures/subject/1440x900/dark/comments-open.png) |
| spec card | [comment](docx-annotations-study/captures/spec/1440x900/light/comment.png) |
| comparison | [comparison.md](docx-annotations-study/captures/comparison.md) |
| gap report | [gap-report.md](docx-annotations-study/gap-report.md) |
| spec | [spec.md](docx-annotations-study/spec.md) |
