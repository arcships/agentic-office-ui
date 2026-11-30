# PPTX viewer chrome — simplified renderable spec (issue #281)

Upstream source: `tools/extend-reference/src/upstream/components/extend/pptx-viewer.tsx`
`PptxToolbar` (386–599), thumbnail rail (601–926), `PptxViewerPreview`
(941–1420).

Prototype: [`../../../tools/pptx-chrome/spec/index.html`](../../../tools/pptx-chrome/spec/index.html).

## 1. Semantic tree

```
PptxViewer
├─ Toolbar                          min-height 48, px 12 py 8, border-bottom
│  ├─ Leading
│  │  ├─ Toggle thumbnails (28) | separator
│  │  ├─ Previous slide (28)
│  │  ├─ "Slide" + page-number button (25) + "of 3"
│  │  └─ Next slide (28)
│  └─ Trailing (right aligned)
│     ├─ Zoom out (28) + Zoom select (104×28) + Zoom in (28)
│     ├─ separator
│     └─ Actions trigger (28) → Download / Upload
├─ Body
│  ├─ Thumbnail rail (160 wide, 660 high; 159 content + border)
│  │  └─ Slide cards 143×111, active row accent, label below
│  └─ Slide stage / sorter / presenter rail
└─ Reference dialogs: none
```

The subject adds an actions menu with Single slide view, Slide sorter, Present,
Speaker notes, Fullscreen and Search; a presenter rail; a sorter grid; a search
bar; and a link context menu.

## 2. Constraints

| Constraint | Desktop | ≤639 | Evidence |
|---|---:|---:|---|
| toolbar height | 48 | 89 | `min-h-12` + wrap |
| toolbar padding | 8 / 12 | 8 / 12 | `px-3 py-2` |
| toolbar gap | 8 | 8 | `gap-2` |
| group gap | 4 | 4 | `gap-1` |
| control size | 28 | 32 | `size-7` / `size-8` |
| separator | 1×16, margin 4 | same | `mx-1 h-4` |
| slide label | 14/20 | 16/24 | `text-sm` / `text-base` |
| page-number button | 25×28 | 26×32 | ghost `size=sm` |
| zoom select | 104×28 | 104×32 | `w-[104px]` |
| actions trigger | 28 | 32 | icon-sm |
| thumbnail rail | 160×660 | 160×619 | `flex: 0 0 160px` |
| thumbnail card | 143×111 | 143×111 | `FileThumbnail` |
| zoom menu | 123×374 | 134×426 | 13 options |
| actions menu | 176×66 | 176×74 | 2 items; subject 6 |

Touch does **not** change the reference: 32 px controls, toolbar 89, thumbnail
rail unchanged. It uses an invisible `pointer-coarse:after` hit target.

Measured: toolbar (24,24,1200,48); page control at (145,34,25,28); next at 201;
zoom at 1031; actions at 1184. At 390 toolbar 89 with two rows (controls y32 and
72); sidebar 159×619 at y113.

## 3. States

| State | What changes | Reference | Subject | Spec |
|---|---|---|---|---|
| `default` | 3-slide deck, slide 1, 100%, rail closed | yes | yes | yes |
| `focus` | keyboard focus toggle; ref ring + tooltip | yes | yes (ring only) | yes |
| `zoom-open` | Zoom Select: 3 modes + 10 percentages | 123×374 / 134×426 | same | not scored |
| `actions-open` | Reference Download/Upload; subject 6 commands | 176×66 | 176×196 | not scored |
| `sidebar-open` | thumbnail rail + slide cards | 159×660, card 111 | 160×660, card 119 | not scored |
| `slide-edit` | page number becomes input | yes | yes | not scored |
| `notes` | presenter rail | **no** | 300×660 (171×619) | no |
| `sorter` | slide-sorter grid | **no** | 1200×660 (342×619) | no |
| `present` | presentation mode, toolbar hidden | **no** | 1200×708 | no |
| `search-open` | subject find bar below toolbar | **no** | not captured | no |
| `disabled/loading` | pre-ready toolbar/viewer | L1 disabled only | not captured | no |

Axes: 1440×900 / 390×844, light/dark, pointer/touch.

## 4. Prototype validation

Closed toolbar, all six axes:

| State | Same size | Median changed px | Range |
|---|---|---:|---|
| default | 6/6 | **1.44 %** | 0.47–1.77 % |
| focus | 6/6 | **2.56 %** | 0.72–3.06 % |

Desktop light: 0.47 / 0.72 %. Desktop dark: 0.63 / 0.95 %.
390 light: 1.44 / 2.56 %. 390 dark: 1.77 / 3.06 %.

The residual is text/icon AA plus the page-number button's extra 3 px width.
The focus residual includes the reference tooltip, which extends below the
64 px capture.

The prototype intentionally does **not** score open menus or the thumbnail rail:
the popup body sits over slide content, and the rail renders slide canvases, so a
blank prototype would compare content, not chrome. Those states are covered by
the reference harness and the measured geometry above.

Reproduce:

```bash
node tools/pptx-chrome/capture.mjs --app spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/pptx-chrome/compare.mjs
```

## 5. Subject mapping

| Spec element | Subject today | Delta |
|---|---|---|
| toolbar | `PptxViewerToolbar.vue` | 48/89 both; controls match |
| page-number button | 28 wide desktop / 29 wide 390 | ref 25/26; next is +2 px |
| focus | ring only | reference adds a "Toggle thumbnails" tooltip |
| zoom menu | 123×374 / 134×426 | same box and 13 options; whole clip 1.30 % |
| actions menu | 176×196, six commands | reference 176×66, two commands |
| thumbnail rail | 160×660 | 1 px wider than reference's 159 content |
| thumbnail card | 143×119 | reference 143×111 (8 px shorter) |
| rail after touch | y137, 160×595 | reference y113, 159×619 |
| touch toolbar | 113, 44 px visual controls | reference 89, 32 px visual |
| notes | 300×660 desktop / 171×619 | no upstream layout |
| sorter | 1200×660 / 342×619 | no upstream layout |
| present | toolbar hidden, playback controls | no upstream layout |
| default rail | component default true | demo host passes false; ref closed |
| link menu | `PptxLinkMenu` | not captured; explicit unknown |
