# DOCX editor chrome — simplified renderable spec (issue #277)

Upstream source: `tools/extend-reference/src/upstream/components/extend/docx-editor.tsx`
`DocxEditorToolbar` (938–1869), the app-bar row (1093–1220) and formatting row
(1222–1865).

Prototype: [`../../../tools/docx-study/spec/index.html`](../../../tools/docx-study/spec/index.html).

## 1. Semantic tree

```
Editor chrome
├─ App bar                        44 high, px 12, border-bottom
│  ├─ Leading: page toggle (28) + static "Page N of M" (112 min-width)
│  └─ Trailing
│     ├─ Theme toggle (28)
│     ├─ separator
│     ├─ Tracked changes / Comments / Read-only (28 each)
│     ├─ separator
│     └─ Import DOCX / Download DOCX (28 each)
└─ Formatting row                 81 high desktop / 289 at 390, py 8 px 12
   ├─ Undo / Redo
   ├─ Paragraph style       136
   ├─ Font family           156
   ├─ Font size              86
   ├─ Line spacing           94
   ├─ Bold … Subscript        6 × 28
   ├─ Text color / Highlight / Link
   ├─ Align left/center/right/justify
   ├─ Bulleted / Numbered list
   ├─ Borders button         87 wide
   ├─ Insert image / table + section column label
   └─ Zoom out / level (84) / in   right-aligned
```

At 390 the format row wraps to **seven lines**; the app bar stays one 44 px line
and clips its trailing actions. Touch does not change either box: upstream uses
an invisible `pointer-coarse:after` hit target.

## 2. Constraints

| Constraint | Desktop | ≤639 | Evidence |
|---|---:|---:|---|
| toolbar width | 1200 | 342 | stage |
| app bar height | 44 | 44 | `min-h-11` |
| formatting height | 81 | 289 | `min-h-12` + wrap |
| inline padding | 12 | 12 | `px-3` |
| block padding | 8 | 8 | `py-2` |
| control height | 28 | 32 | `size-7` / `size-8` |
| group gap | 4 | 4 | `gap-1` |
| row gap | 8 | 8 | `gap-2` |
| separator | 1 × 16, margin 4 | same | `mx-1 h-4` |
| style select | 136 | 136 | `w-[136px]` |
| font select | 156 | 156 | `w-[156px]` |
| size select | 86 | 86 | `w-[86px]` |
| spacing select | 94 | 94 | `w-[94px]` |
| zoom select | 84 | 84 | `w-[84px]` |
| border trigger | 87 | 87 | icon + "Borders" |
| page label | 112×20 static (`min-w-28`) | 112×20 | "Page N of M" |

Measured desktop: toolbar **125** = app bar 44 + format 81. Page paper starts at
`x=216, y=165` in the 1200-wide stage; body top padding 16.

Measured 390: toolbar **333** = 44 + 289; paper `x=-213, y=373` (816-wide paper
overflows the 342 px stage on both sides). Subject paper is `x=40, y=374`.

## 3. States

| State | What changes | Reference | Subject |
|---|---|---|---|
| `default` | 9-page doc, Title/Calibri/26/1, 100% | yes | yes |
| `focus` | Bold focus ring + "Bold" tooltip | yes | yes |
| `style-open` | Paragraph-style Select open (212×789) plus preview card | yes | native |
| `style-preview` | Hover a style item; 262×127–143 card | yes | custom popover 256×352 |
| `font-open` | Font Select 166×186 | yes | native |
| `size-open` | Size Select 93×402 | yes | native |
| `spacing-open` | Spacing Select 94×206 | yes | native |
| `zoom-open` | Zoom Select 96×262, 9 options | yes | native |
| `highlight-open` | Highlight Dropdown 176×215 | yes | native color input |
| `border-open` | Border Dropdown 224×421 | yes | native Select |
| `text-color-open` | ColorPicker 554×242 | yes | native color input |
| `read-only` | format disabled; read-only active | yes | yes |
| `comments` | review doc; Comments active | yes | yes |
| `tracked` | review doc; Tracked changes active | yes | yes |
| `page-setup-dialog` | 440×486 Page setup dialog + backdrop | **no** | yes |
| `find-open` | 698×32 find bar in app bar | **no** | yes |

Capture axes: 1440×900 / 390×844, light/dark, pointer/touch.

## 4. Prototype validation

The prototype was captured at all six viewport/theme/touch combinations.

| State | Same size | Median changed px | Range |
|---|---|---:|---|
| default | 6/6 | **1.51 %** | 1.03–1.99 % |
| focus | 6/6 | **1.62 %** | 1.13–2.12 % |
| read-only | 6/6 | **1.31 %** | 0.75–1.51 % |

Desktop light: 1.03 / 1.13 / 0.75 %. Desktop dark: 1.36 / 1.47 / 0.87 %.
Overall range: **0.75–2.12 %**.
390 light: 1.51 / 1.62 / 1.31 %. 390 dark: 1.99 / 2.12 / 1.51 %.

The residual is icon glyph AA plus the page label's min-width/line-height and
the active Align-left background. Geometry, row wrapping, control order, colors
and dark surface match the reference.

The prototype does **not** model the open Select/menu/ColorPicker popups, the
focus tooltip beyond the simplified pseudo-element, the page body, or any
subject-only dialog/find surface.

Reproduce:

```bash
node tools/docx-study/capture.mjs --app spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/docx-study/compare.mjs
```

## 5. Subject mapping

| Spec element | Subject today | Delta |
|---|---|---|
| app bar | `DocxToolbar.vue` 4–107 | subject 44+80+1=125; gaps 4 not 8; page label 72×24 vs 112×20 |
| formatting order | style → spacing → font → size | reference style → font → size → spacing |
| font/size widths | 158/60 | reference 156/86 |
| line spacing | 60 wide, "1.00" | reference 94 wide, "1" |
| text/highlight color | native `<input type=color>` | reference ColorPicker popover |
| borders | 146 wide native Select | reference 87 button + menu |
| columns | 60 native Select | reference static "1 col" label |
| undo/redo aria | no `aria-label` (title only) | reference has aria labels |
| app bar 390 | 85 (actions wrap to row 2) | reference 44 (single clipped row) |
| formatting 390 | 248 (6 rows) | reference 289 (7 rows) |
| touch | 44 px visual controls, toolbar 442 | reference 333 unchanged |
| page label | 72×24 static | reference 112×20 static (`min-w-28`, leading 20) |
| page setup | 440×486 dialog | reference has no such control |
| find | 698×32 inline bar | reference host has no find bar |
| style preview | 256×352 custom popover | reference Select + 262-wide card |
| dark theme icon | moon (controller still light) | reference sun |
| import in read-only | disabled | reference stays enabled |
| zoom options | 60/70/80/110/120/130/… | reference 50/75/90/100/110/125/… |
| font sizes | includes 22/26, omits 32 | reference 8…48 |
