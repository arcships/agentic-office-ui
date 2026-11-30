# DOCX annotation card — simplified renderable spec (issue #289)

Reference: `docx-annotation-card.tsx` (`DocxAnnotationCard`, 186 lines),
rendered by the upstream docx engine gutter.

Prototype: [`../../../tools/docx-annotations/spec/index.html`](../../../tools/docx-annotations/spec/index.html).

## 1. Semantic tree

```
Gutter column (reference ~300 wide; cards 276)
└─ Card (276 wide, 120 comment / 72 tracked)
   ├─ Header
   │  ├─ Author (11/1.25, muted)
   │  ├─ Date (11, muted)
   │  └─ Badge (Comment | Reply | Resolved | Inserted | Removed | Formatted)
   ├─ Anchor text (optional; 11 italic, muted chip)
   ├─ Snippet (12/1.375, wraps)
   └─ pointer-events auto, white 95% / dark 95% card
```

Subject:
```
Gutter 240 (column) / 280 (drawer at 390)
└─ Card 240×110 desktop / 279×110 drawer
   ├─ index badge + type + author
   ├─ snippet
   ├─ action row (Reply/Resolve/Delete or Accept/Reject)
   ├─ resolved marker
   └─ date
```

## 2. Constraints

| Item | Reference | Subject |
|---|---:|---:|
| card width | 276 | 240 desktop / 279 drawer |
| comment card height | 120 | 110 |
| tracked card height | 72 | 92 |
| read-only card height | 120 | 85 (actions hidden) |
| gutter/column | ~300, no container box | 240 pane |
| card padding | 8 | 6 / 8 |
| radius | 8 | 4 |
| header meta | 11/1.25 | 12 |
| snippet | 12/1.375 | 12 |
| badge | small, right | type/index right |
| action row | none | 3–4 buttons |
| paper gap | gutter sits right of page | drawer/column |

The reference card is a display card; the subject adds authoring actions and
decision buttons.

## 3. States

| State | Reference | Subject |
|---|---|---|
| `default` (closed) | no gutter | no gutter |
| `comments-open` | 8 cards, 276×120 | 9 cards, 240×110 |
| `tracked-insert` | 0 gutter cards (inline only) | 0 gutter cards (inline only) |
| `tracked-delete` | 1 card, 276×72 | 1 card, 240×92 |
| `tracked-format` | 2 cards, 276×72 | 2 cards, 240×92 |
| `both-open` | 10 cards | 11 cards |
| `active-comment` | 8 cards (no active ring) | 9 cards, active ring |
| `resolved` | 8 cards, root badge Resolved | 6 cards, no resolved root/replies |
| `read-only` | 10 cards, same card | 11 cards, actions hidden |
| dark | dark card (`#18181b / .95`) | cream light card |
| 390 | 276 cards, page scrolled | drawer 280; starts offscreen |
| touch | 276 cards | drawer 280 |

## 4. Prototype validation

The prototype is one reference card per state; compared against the first
reference card crop.

| Card | Reference size | Spec size | Changed px |
|---|---:|---:|---:|
| comment | 276×120 | 276×119 | **5.46 % light / 8.77 % dark** |
| tracked | 276×72 | 276×72 | **4.82 % light / 5.56 % dark** |
| resolved | 276×120 | 276×119 | **5.47 % light / 8.59 % dark** |

390 and touch repeat the desktop numbers because the card is not responsive.
Residual is vertical rhythm, badge fill/border and 1 px card height.

## 5. Subject mapping

| Reference card | Subject today | Delta |
|---|---|---|
| 276 white/dark card | 240×110 cream card | width/height, palette |
| author/date top | index/type/author top | composition |
| Comment/Reply/Resolved badge | "Comment" for every card | reply/resolved state lost |
| anchor chip | absent | anchor text missing |
| no actions | Reply/Resolve/Delete or Accept/Reject | authoring controls added |
| resolved badge | resolved thread omitted | 6 vs 8 cards |
| display-only read-only | action row hidden → 85 high | height change |
| dark card | light cream in dark | hard-coded card colors |
| 390 column | drawer starts at x323, right 603 | offscreen at 390 |
