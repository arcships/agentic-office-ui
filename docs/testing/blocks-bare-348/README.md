# File System / Schema Builder — bare parity evidence (#348)

Host/demo-only changes on `fix/348-blocks-fixtures`. No block internals edited.

## Captures

Every shot exists as `-before` (base master `0f46aa07`, built in a separate
worktree) and `-after` (this branch). The pairs are **not** byte-identical —
each differs by the fixture/copy change under test.

| state | before | after | delta |
|---|---|---|---|
| File System 1440 | `fs-1440-before.png` | `fs-1440-after.png` | title `Workspace` → `Files`; 5 → 4 fixture items |
| File System 390 | `fs-390-before.png` | `fs-390-after.png` | 366×**812** → 366×**620**; title and 4 items |
| File System list 1440 | `fs-1440-list-before.png` | `fs-1440-list-after.png` | same tree, reference fixture |
| File System list 390 | `fs-390-list-before.png` | `fs-390-list-after.png` | stage 620, list retained |
| SchemaBuilder 1440 | `schema-1440-before.png` | `schema-1440-after.png` | description line removed; 12 → **13** drag handles |
| SchemaBuilder 390 | `schema-390-before.png` | `schema-390-after.png` | 366×**812** → 366×**720**, same copy/handle delta |

Measured DOM values from the capture run:

| state | before | after |
|---|---|---|
| FS block 1440 | 1406×866, title `Workspace` | 1406×866, title `Files` |
| FS block 390 | 366×812 | 366×620 |
| FS list header | `Name` | `Name` |
| Schema block 1440 | 1406×866, 12 handles, description present | 1406×866, **13**, no description |
| Schema block 390 | 366×812 | 366×720 |

## List view

The File System list view is reached through the block's view switcher; both
before and after capture the same `Name` header. The reference route exposes the
same switcher (`List view`), which is what #348 asked to compare; the shots are
the comparison.

## Commands

```text
node /tmp/cap-evidence.mjs /tmp/b348-base <out> before   # base master worktree
node /tmp/cap-evidence.mjs /tmp/b348      <out> after    # this branch
```

Both runs use one Chromium per invocation, sequential pages, and close the
browser and static server afterwards.
