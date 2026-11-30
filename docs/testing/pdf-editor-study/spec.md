# PDF editor chrome — simplified renderable spec (issue #285)

Upstream source: `tools/extend-reference/src/upstream/components/extend/pdf-editor.tsx`
toolbar (`3400-3689`), ribbon (`3690-3714`), panels (`3720-3766`), panels/dialogs
modules.

Prototype: [`../../../tools/pdf-chrome/spec/index.html`](../../../tools/pdf-chrome/spec/index.html).

## 1. Semantic tree

```
PDFEditor
├─ Toolbar                         min-height 48, px 12 py 8, border-bottom
│  ├─ Pages sidebar (28) + Page [1] of 4
│  ├─ Undo / Redo
│  ├─ Zoom out + 104×28 select + Zoom in
│  ├─ Rotate counterclockwise / clockwise
│  ├─ Search + Details panel
│  └─ Download + More actions
├─ Ribbon                          min-height 40, 45 measured
│  ├─ Mode switch: View / Annotate / Sign / Forms / Redact
│  ├─ separator
│  └─ Annotation tools (5 groups) + stamps + tail
├─ Workspace
│  ├─ left rail 224 (thumbnails/outline/attachments/pages)
│  ├─ page surface (fit-width)
│  └─ right rail 336 (properties/comments/redactions/stamps/signatures/forms)
└─ Dialogs: properties, shortcuts (subject), print/security/signature/etc (reference)
```

## 2. Constraints

| Constraint | Desktop | ≤639 | Evidence |
|---|---:|---:|---|
| toolbar height | 48 | 97 | `min-h-12` + wrap |
| toolbar padding | 8 / 12 | 8 / 12 | `px-3 py-2` |
| toolbar gap | 8 | 8 | `gap-2` |
| control size | 28 | 32 | `size-7` / `size-8` |
| page label | 14/20, page button 25×28 | 16/24, 26×32 | `text-sm` / `text-base` |
| zoom select | 104×28 | 104×32 | `w-[104px]` |
| ribbon height | 45 | 49 | `min-h-10` + padding |
| mode button | 24 high | 28×28 | `size=xs` / compact |
| left rail | 224×627 | 336? | workspace 14rem |
| right rail | 336×627 | 336 | workspace 21rem |
| zoom popup | 139×390 | 150×442 | 3 modes + 10 presets |
| search popup | 288×102 | 288 | `w-72` |
| more menu | 240×510 (1440) | 240×614 (390) | nine groups |

Reference toolbar/ribbon measured 1200×48 and 1200×45 at 1440; 342×97 and
342×49 at 390. Subject has no changed pixels at the 1% fuzz threshold at rest.

## 3. States

| State | What changes | Reference | Subject | Spec |
|---|---|---|---|---|
| `default` | annotate, fit-width, both panels closed | yes | yes | yes |
| `focus` | keyboard focus Pages sidebar | yes + tooltip | yes (ring only) | yes |
| `left-open` | thumbnails/outline/files/pages rail | 224×627, real thumbnails | 224×627, numeric boxes | no |
| `right-open` | properties/comments rail | 336×627, empty-state card | 336×627, document list | no |
| `search-open` | search popover | 288×102 | clipped; not visible | no |
| `more-open` | file/download/print/layout menu | 240×510 | clipped; not visible | no |
| `zoom-open` | zoom Select | 139×390 / 150×442 | native `<select>` | no |
| `page-edit` | page button becomes input | yes | always input | no |
| `properties-dialog` | document properties | 512×699 card | 420×202 card | no |
| `shortcuts-dialog` | keyboard shortcuts | 448×670 card | 420×236 card | no |
| `mode-view` | view ribbon | yes | yes | yes |
| `mode-sign` | sign ribbon + signatures rail | 336×627 | 336×627 | no |
| `mode-forms` | forms ribbon + forms rail | 336×627 | 336×627 | no |
| `mode-redact` | redact ribbon + right rail | 336×627 | 336×627 | no |

Axes: 1440/390, light/dark, pointer/touch.

## 4. Prototype validation

Closed toolbar/ribbon, all six axes:

| State | Same size | Median changed px | Range |
|---|---|---:|---|
| default | 6/6 | **2.46 %** | 1.87–3.07 % |
| focus | 6/6 | **3.09 %** | 2.46–3.80 % |
| mode-view | 6/6 | **2.52 %** | 1.89–3.10 % |

Desktop light: 2.05 / 2.46 / 1.89 %. Desktop dark: 3.07 / 3.43 / 2.93 %.
390 light: 1.87 / 2.75 / 2.10 %. 390 dark: 2.87 / 3.80 / 3.10 %.

Residual is icon shape/AA and simplified ribbon spacing. Heights and all six
all six axes have identical dimensions (not a byte comparison).

The spec intentionally does not score panels, popovers or dialogs: the rail and
page content dominate, and subject popovers are clipped.

## 5. Subject mapping

| Spec element | Subject today | Delta |
|---|---|---|
| toolbar | `.pdf-editor-toolbar` | **0 changed pixels at 1% fuzz** on all six axes |
| ribbon | `.pdf-editor-ribbon` | 0 changed pixels at 1% fuzz at rest |
| page label | `Current page. Edit page number` | reference includes the page number |
| zoom | native `<select>` | reference Base UI select; no open state |
| left rail | tabs text + numeric boxes | reference icon tabs + rendered thumbnails |
| right rail | text tabs + document list | reference icon tabs + empty-state card |
| search | clipped by toolbar viewport | reference popover overlays the ribbon |
| More menu | clipped by toolbar viewport | reference dropdown overlays the page |
| properties dialog | 420×202 card (310 wide at 390) | reference 512×699 card |
| shortcuts dialog | 420×236 card (310 wide at 390) | reference 448×670 card |
| redact mode | right redactions rail | same dimensions; content differs |
| focus | ring only | reference adds "Pages sidebar" tooltip |
