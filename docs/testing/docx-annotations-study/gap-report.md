# DOCX comments / tracked-change gutter — subject gap report (issue #289)

> Historical study baseline. The #291 implementation supersedes the subject
> deltas below; see [implementation-291.md](implementation-291.md).

Reference: `docx-annotation-card.tsx` + upstream `DocxEditor` gutter.
Subject: `DocxTrackedChangeGutter.vue` in `DocxEditor`.

Stage 1200×720 at 1440, 342×720 at 390; DPR 2. Card sizes CSS px.

## 1. Card geometry

| State | Reference cards | Ref card | Subject cards | Subject card |
|---|---:|---|---:|---|
| default | 0 | — | 0 | — |
| comments-open | 8 | 276×120 | 9 | 240×110 |
| tracked-insert | 0 | inline only | 0 | inline only |
| tracked-delete | 1 | 276×72 | 1 | 240×92 |
| tracked-format | 2 | 276×72 | 2 | 240×92 |
| both-open | 10 | 276×120 | 11 | 240×110 |
| active-comment | 8 | 276×120 | 9 | 240×110 |
| resolved | 8 | 276×120 | 6 | 240×110 |
| read-only | 10 | 276×120 | 11 | 240×85 |
| 390 drawer | 276 | — | 279 | 280 pane |

The reference column is ~300 wide but has **no gutter container**; each card is
absolutely positioned. Subject has a 240 px pane (280 drawer) and 240/279 px
cards.

## 2. Measured deltas

### D1. Comment card shape

Reference: **276×120**, 8 px padding, 8 px radius, white 95 % (`#18181b / .95`
dark), header meta 11 px, anchor chip, 12 px snippet, no actions.

Subject: **240×110**, 6/8 px padding, 4 px radius, hard-coded cream
(`#fffbeb`) with orange left rule, index + "Comment" + author header, snippet,
then Reply/Resolve/Delete, then date.

The subject adds authoring actions but loses the anchor quote and the
Reply/Resolved badge distinction (every subject card says "Comment"). Subject
reply cards are visually identical to roots.

### D2. Reference shows resolved threads; subject drops them

`review-threads-resolved.docx` marks the root `w15:done="1"` in
`commentsExtended.xml`.

- Reference: **8 cards**; first card badge **Resolved** and full thread text.
- Subject: **6 cards**; the resolved root and its replies are not rendered at
  all. No "Resolved" badge appears.

This is a content-loss difference, not a style delta.

### D3. Tracked insertion is inline-only

`review-tracked-insert.docx` has one `<w:ins>` and no deletion. Both sides
produce **0 gutter cards**; the insertion mark is inline on the page. The state
is captured as a page state, not a card state.

Deletion (`review-tracked-delete.docx`) produces one card on both sides:

- reference 276×72, badge Removed, snippet;
- subject 240×92, red card, Accept/Reject buttons, date, no snippet verbosity.

Table/row format (`review-threads.docx`) produces two cards: reference 276×72
(Removed, Formatted Table); subject 240×92 (Deleted, Row formatting) with
Accept/Reject.

### D4. Card counts differ

Observed at 1440:

- comments-open: **8 vs 9**;
- both-open: **10 vs 11**;
- active: 8 vs 9;
- read-only: 10 vs 11;
- resolved: **8 vs 6**.

The cause of the open-state +1 delta is **not established** in this study.
There is no verified filter or page-edge rule to explain it; the count delta is
left as an open question. The resolved 8-vs-6 delta is separately visible in
the card text (the subject has no resolved root/reply cards).

### D5. Active state

Subject card click adds a 2 px blue ring and scrolls the card into view
(`.docx-gutter-card--active`, `:733-739`). Reference cards have no active ring
in the custom display renderer. At 390 the subject's scrollIntoView is what
brings the drawer from x323 into the viewport (x86).

### D6. Read-only

Subject read-only (`editable=false`) hides the action row, so card height drops
from 110 to **85**; reference card height stays 120 and never has actions.
Comment/tracked visibility is otherwise unchanged.

### D7. Dark mode

Reference switches the card to dark (`rgb(24 24 27 / .95)`, light text).
Subject cards stay cream/light in dark mode: `.docx-gutter-card--comment`
hard-codes `#fffbeb`, insertion `#f0fdf4`, deletion `#fef2f2`, format `#eff6ff`
(`DocxTrackedChangeGutter.vue:740-762`). The surrounding rail is dark, so the
cards read as unthemed islands.

### D8. 390 drawer starts offscreen

At 390 the subject gutter is 280 wide at **x=323**, right edge **603** — beyond
the 390 viewport. The capture is clipped to 75 CSS px of card. Only the
active-comment click scrolls the gutter to x86. Reference keeps 276 cards and
the harness scrolls the page to the annotation column.

This is a layout bug in the narrow drawer path, not a density choice.

### D9. Spec card

One reference card prototype:

- comment: **5.46 %** light / **8.77 %** dark;
- tracked: **4.82 %** / **5.56 %**;
- resolved: **5.47 %** / **8.59 %**;
- 390/touch repeat desktop numbers.

Residual is vertical rhythm, badge fill/border and 1 px height.

## 3. What old audits missed

### L1

- `docx-toolbar`: 32 PNGs, the viewer toolbar row only; no annotation state.
- `docx-sidebar`: 24 PNGs, viewer thumbnails; not the comment/tracked gutter.
- No L1 annotation-card or gutter surface exists.

### Route DOCX #244

`route-docx-244.md` audits toolbar labels and page affordances. It names
`Show comments` / `Show tracked changes` as upstream-only labels but never
opens the gutter, renders a card, resolves a thread, or checks dark/390.

### `docx-ui-stories.md`

The story doc records a gutter/link/dialog shell migration and 53 passing
component-test files. It does not include a reference card screenshot or a
state matrix; component tests cover actions but not card geometry, dark palette
or the 390 drawer.

### Existing tests

`docx-annotation-gutter.test.mjs` (743 lines), `docx-comment-ranges` (529) and
`docx-revision-display` (499) exercise behavior, not upstream visual parity.
No committed state screenshots exist for comments/tracked.

## 4. Recommendations (study only)

1. Use **276×120** comment and **276×72** tracked cards at desktop; keep the
   reference column width (~300).
2. Theme the cards with tokens; dark must not keep `#fffbeb` / `#fef2f2`.
3. Keep resolved threads in the gutter and show the `Resolved` badge.
4. Restore the anchor quote and distinguish root / Reply / Resolved.
5. Fix the 390 drawer origin so it lands inside the viewport.
6. Decide whether authoring actions belong in the display card; if yes, budget
   their height instead of shrinking read-only cards to 85.
7. Add a reference state capture for gutter/card in L1/L2.

## 5. Unknowns

- Drawer tab: the subject `.docx-gutter-drawer-tab` was not isolated; at 390 the
  drawer starts offscreen. Explicit unknown.
- Tracked **move** card: no `moveFrom` / `moveTo` fixture exists in the corpus;
  not captured. Explicit unknown.
- Comment composer (new/reply) and submit/cancel behavior.
- Resolve/reopen/delete round-trip.
- Accept/reject tracked-change behavior and undo.
- Inline insertion/deletion/format marks (page-level), beyond the page state.
- Hover/focus on cards.
- Print/export annotation rendering.
- RTL gutter placement.
- Real touch devices; Chromium `hasTouch` only.
- Independent second reader: not done.
