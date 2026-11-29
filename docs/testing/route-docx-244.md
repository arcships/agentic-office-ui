# DOCX route-first parity — inventory (#244)

Status: **inventory + evidence complete; composition rewrite not landed.**
Measured against the pinned reference route (`tools/extend-reference/route.html`,
`@extend-ai/react-docx@0.15.0`) with the same fixture bytes
(`apps/demo/public/samples/demo.docx`) in Chromium at DPR 1.

Reproduce: build `apps/demo` and `tools/extend-reference`, then load
`/route.html?route=docx-{viewer,editor}&theme={light,dark}&height=702&doc=/fixtures/docx-viewer.docx`
and `/?theme={theme}#/docx-{viewer,editor}` (click "打开示例"), and diff the
`aria-label` set plus the region/toolbar boxes. The six captures
(`{viewer,editor} × {1440-light,1440-dark,390-light}`, reference and subject)
are PR evidence, not committed: regenerate them with the same two URLs before
re-landing the composition change.

## 1. Region geometry (measured)

`page offset` = distance from the region top to the first page surface, i.e. the
toolbar plus the body's top padding; `page x` = horizontal offset of the page
inside the body.

| case | reference region | subject region | page offset ref/subject | page x ref/subject |
|---|---|---|---|---|
| viewer 1440 light | 1406×704 | 1406×702 | 73 / 73 | 295 / 295 |
| viewer 1440 dark | 1406×704 | 1406×702 | 73 / 73 | 295 / 295 |
| viewer 390 light | 356×704 | 368×658 | 114 / 110 | 17 / 25 |
| editor 1440 light | 1406×704 | 1406×684 | 142 / 141 | 295 / **253** |
| editor 1440 dark | 1406×704 | 1406×684 | 142 / 141 | 295 / **253** |
| editor 390 light | 356×704 | 368×641 | 350 / 370 | -230 / 24 |

The viewer row is already aligned at 1440 (same 48 px row, same three groups,
same page offset). The editor differs where it matters for composition: at 1440
the page sits 42 px further left than the reference and the region is 20 px
shorter; at 390 the subject stack is 20 px taller and the page is centred
inside the body (`page x` 24) where the reference lets the 816 px page overflow
a 356 px region (`page x` -230). The reference sidebar is an overlay that never
shifts the page; ours still reserves horizontal space.

## 2. Action inventory (`aria-label` set of the product region)

### Viewer

| upstream (`docx-viewer.tsx`) | subject | delta |
|---|---|---|
| `Toggle thumbnails` | `Toggle page thumbnails` | wording only |
| `Current page {n}. Edit page number` (text → input on click) | `Page` (always-on input) | affordance + label |
| `Zoom out` / `Zoom level` / `Zoom in` | same | — |
| `Open DOCX actions` (Ellipsis → Dark mode / Comments / Edits / Download / Upload) | `More toolbar actions` | menu contract |
| `DOCX document` (scroll region) | — | missing landmark |

### Editor

Upstream row 1 (44 px): `Toggle pages`, `Page N of M` text, spacer,
`Use dark document`, separator, `Show tracked changes`, `Show comments`,
`Switch to read-only`, separator, `Import DOCX`, `Download DOCX`.
Upstream row 2 (81 px): `Undo`, `Redo` | `Paragraph style`, `Font family`,
`Font size`, `Line spacing` | `Bold`, `Italic`, `Underline`, `Strikethrough`,
`Superscript`, `Subscript` | `Text color`, `Highlight color`, `Link` |
`Align left/center/right`, `Justify` | `Bulleted list`, `Numbered list` |
`Insert image`, `Insert table` | `Zoom out`, `Zoom level`, `Zoom in`.

Subject extras that upstream does not render in either row (candidates for
host-side placement): `Find and replace`, `Display for review`,
`Current page` (input), `Zoom`, `Increase indent`, `Decrease indent`,
`Columns`, `Borders`, `New comment`, `Page setup`, `Add header`, `Add footer`,
`Accept all` / `Reject all`, `New`, `Import` / `Export` text buttons,
`Document status`.

Subject misses upstream-only labels: `Use dark document`, `Show tracked
changes`, `Show comments`, `Switch to read-only`, `Import DOCX`,
`Download DOCX` — our equivalents are text buttons without `aria-label`
(`Edits`, `Comments`, `Import`, `Export`, an icon-only theme toggle).

## 3. Why the rewrite is not in this branch

Moving the extras host-side changes the DOM of both routes, which invalidates
`tests/baseline/visual/structure/docx-{viewer,editor}/**` (they record the
rendered node classes and boxes). Those baselines can only be recaptured
through `pnpm baseline:visual` + approval, which needs Python Playwright — not
installed on this machine. Landing the composition change without recaptured
baselines would leave the visual suite red, so the rewrite needs to travel with
its baseline recapture (issue step 5, "dual reviewer + baseline recapture").

## 4. Next slice (ordered)

1. Viewer: label/affordance alignment (`Toggle thumbnails`, `Current page {n}
   …`, `Open DOCX actions`) and the `DOCX document` landmark; keep the 48 px
   row and the three-group split.
2. Viewer 390: keep one row (icon-only page control) so the toolbar stays 48 px
   like upstream.
3. Editor row 1 → upstream icon composition (`Use dark document`, `Show tracked
   changes`, `Show comments`, `Switch to read-only`, `Import DOCX`,
   `Download DOCX`), and `Page N of M` as text.
4. Move `Find and replace`, `Display for review`, `Accept/Reject all`, `New`,
   `Page setup`, headers/footers, `Document status` to the host page
   (`DocxEditorPage.vue`) so the default product region stays lean.
5. Editor row 2 group order/separators and 81 px wrap behaviour; then the
   390 layout (upstream 173 px vs ours 346 px).
6. Recapture `tests/baseline/visual/structure/docx-{viewer,editor}` with the
   before/after PNGs from this document as evidence.
