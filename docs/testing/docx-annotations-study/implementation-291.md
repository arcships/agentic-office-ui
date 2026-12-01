# DOCX annotation gutter implementation — #291

Branch `feat/291-docx-annotations`, worktree `/tmp/b291`, base `91ea5171`.
Implements the #289 card/gutter study.

## Changes

- **Cards:** comment cards are **276×120** and tracked-change cards **276×72**
  at every viewport. Read-only cards keep the same height; only their action
  rows disappear.
- **Anatomy:** author/date metadata at the top, a right-aligned
  Comment/Reply/Resolved or Inserted/Removed/Moved/Formatted badge, the
  commented anchor excerpt, body snippet, then the existing authoring actions.
  Active cards no longer paint the extra blue ring.
- **Resolved threads:** the page gutter now includes resolved comments. The
  resolved root keeps its replies and shows the **Resolved** badge. Header/footer
  comments are not placed in the page card column.
- **Dark:** card, anchor chip, badge, action and drawer colors use the
  `--office-*` tokens instead of light cream/red/green/blue literals.
- **Gutter/drawer:** the desktop column is 300 px with 276 px cards. The narrow
  drawer is 296 px and its right offset accounts for the centred page overflow,
  so it stays inside the 390 viewport (x 54–350 in the study frame) instead of
  starting off-screen.
- **Labels/actions:** replacement/decision actions stay available while the
  display card remains at the reference height; the tracked meta line is
  compact so Accept/Reject fit inside 72 px.

Tracked insertions remain inline-only. Tracked move cards remain unknown (no
fixture). Hover/composer submission/round-trips stay explicit unknowns.

## Replay

126 captures: 9 states × reference/subject × 1440/390/touch × light/dark plus
the card spec. Card geometry is identical in every paired case:

| State | Ref cards | Subject cards | Ref card | Subject card |
|---|---:|---:|---|---|
| comments-open | 8 | 10 | 276×120 | 276×120 |
| tracked-delete | 1 | 1 | 276×72 | 276×72 |
| tracked-format | 2 | 2 | 276×72 | 276×72 |
| both-open | 10 | 12 | 276×120 | 276×120 |
| active-comment | 8 | 10 | 276×120 | 276×120 |
| resolved | 8 | 10 | 276×120 | 276×120 |
| read-only | 10 | 12 | 276×120 | 276×120 |

The reference DOM renders the same 10 comment cards as the subject:

`0` root, `1` reply to 0, `2` reply to 0, `3`, `4`, `5`, `8` resolved root,
`9` reply to 8, `10`, and table comment `6`.

The reference harness metric counts only cards whose text contains a
kind/state keyword, so reply-only cards **1** and **2** are omitted from its
“8” while both are present and visible in the reference column. Header/footer
comments (fixture comment `7`) are excluded centrally in the viewer’s comment
collection and are absent on both sides. No reply cards are hidden; the two-card
metric delta is a selector limitation, not a product difference.

Gutter: 300×1056 desktop column; 296×1056 drawer at 390/touch, inside the
viewport. Default/tracked-insert remain card-free. No visible blockers in the
reviewed states.

## Verification

```bash
pnpm --filter @arcships/vue-docx typecheck
pnpm --filter @arcships/vue-docx build
node --test tests/component/docx-annotation-gutter.test.mjs \
  tests/component/docx-comment-ranges.test.mjs \
  tests/component/docx-revision-display.test.mjs       # 46 pass
node tools/docx-annotations/capture.mjs --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/docx-annotations/compare.mjs
```
