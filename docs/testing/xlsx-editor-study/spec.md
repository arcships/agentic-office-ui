# XLSX editor chrome — simplified renderable spec (issue #269)

First slice: the editor chrome above the grid.

Source of truth: upstream
`tools/extend-reference/src/upstream/components/extend/xlsx-editor.tsx`
`EditorToolbar` (lines 1802–2456), captured at 1440/390 light/dark.

Prototype: [`../../../tools/xlsx-study/spec/index.html`](../../../tools/xlsx-study/spec/index.html).
It is plain HTML/CSS with a generated Hugeicons sprite; no framework classes.

## 1. Semantic tree

```
XlsxViewer (chromeVariant="editor")
├─ AppBar                         44 px, border-bottom
│  ├─ flexible spacer
│  └─ actions
│     ├─ ThemeToggle              icon-sm 28/32
│     ├─ Separator                1 × 16
│     └─ WorkbookActionsMenu      icon-sm trigger
├─ FormatRow                      min 48 px, px 12, py 8, gap 8, wraps
│  ├─ Cluster: Undo, Redo
│  ├─ Separator
│  ├─ Cluster: FontFamily(132), FontSize(78)
│  ├─ Separator
│  ├─ Cluster: Bold, Italic, Underline, Strikethrough
│  ├─ Separator
│  ├─ Cluster: TextColor, FillColor, NoFill
│  ├─ Separator
│  ├─ Cluster: AlignL/C/R, AlignT/M/B, Wrap, More
│  ├─ Separator
│  ├─ Cluster: NumberFormat(132, leading icon), Borders
│  ├─ Separator
│  ├─ Merge split button (main 129 + chevron 28 at ≥1024)
│  ├─ Separator
│  ├─ Cluster: InsertPivot, PivotFields
│  ├─ Separator
│  ├─ Cluster: AddSheet, RemoveSheet, ActiveSheet(150)
│  ├─ Separator
│  └─ Cluster: ZoomOut, Zoom(84), ZoomIn
├─ FormulaRow                     41 = 1 top rule + 8 padding + 32
│  └─ Group                       32 border-box; reference fields own the
│     │                           1 px rules (prototype uses one group border)
│     ├─ NameBox                  92 px
│     ├─ Fx                       36 px, muted surface
│     └─ FormulaInput             flex
└─ Body / tabs                     outside this slice
```

The subject composes these as `XlsxToolbar variant="editor"` +
`XlsxEditorRibbon` + `XlsxFormulaBar variant="editor"`, nested inside
`XlsxViewer chromeVariant="editor"` (`XlsxViewer.vue:21-56`).

## 2. Layout constraints

All values are CSS px at 1×. Evidence: `xlsx-editor.tsx` class lists and
computed styles in `captures/capture-log.json`.

### App bar

| Constraint | Value | Evidence |
|---|---:|---|
| min-height | 44 | `min-h-11` |
| inline padding | 12 | `px-3` |
| bottom border | 1 | `border-b` |
| actions gap | 4 | `gap-1` |
| icon button | 28 desktop / 32 narrow | Button `icon-sm` = `size-8 sm:size-7` |
| separator | 1 × 16, margin-inline 4 | Separator `mx-1 h-4` |
| layout | spacer pushes actions right | `justify-between` + `flex-1` spacer |

### Format row

| Constraint | Value | Evidence |
|---|---:|---|
| min-height | 48 | `min-h-12` |
| padding | 8 block / 12 inline | `px-3 py-2` |
| gap | 8 | `gap-2` |
| wrap | yes | `flex-wrap` |
| cluster gap | 4 | `gap-1` |
| cluster shrink | none | `shrink-0` |
| separator | 1 × 16, margin-inline 4 | `mx-1 h-4 self-center` |
| icon button | 28 desktop / 32 narrow | `icon-sm` |
| toggle item | 28 desktop / 32 narrow | ToggleGroup `size="sm"` |
| font family / number format select | 132 | `w-[132px] min-w-[132px]` |
| font size select | 78 | `w-[78px] min-w-[78px]` |
| zoom select | 84 | `w-[84px] min-w-[84px]` |
| active sheet select | 150 | `w-[150px] min-w-[150px]` |
| select height | 28 desktop / 32 narrow | `SelectTrigger size="sm"` |
| select padding | 9 | `px-[calc(--spacing(2.5)-1px)]` |
| select gap | 6 | `gap-1.5` |
| select radius / border | 10 / 1 | `rounded-lg border-input` |
| trigger shadow | none | `XLSX_EDITOR_SELECT_CHROME_CLASS` |
| select value type | 14/20 desktop, 16/24 narrow | `text-base sm:text-sm` |
| chevron | 16/18, end margin -4, opacity 0.8 | `selectTriggerIconClassName` |
| merge main | 129 wide, 28 high at ≥1024 | `w-[129px]` + `h-7` |
| merge chevron | 24 narrow / 28 desktop | `h-7 w-6 sm:size-7` |
| merge label | 12/16, weight 500, hidden <1024 | `text-xs font-medium` |
| color swatch | 16 × 4, inset 4, radius full | `h-1 w-4 rounded-full right-1 bottom-1` |
| format icons | 16 | `size-4` |
| pointer-coarse hit target | 44 invisible | `pointer-coarse:after:*` |

Measured row height at 1200 width: **83 px** (two wrapped lines); at 390:
**249 px** (natural wrap). Total chrome: **168 px** at 1440, **334 px** at 390
(app bar 44 + format row + formula 41).

### Formula row

| Constraint | Value | Evidence |
|---|---:|---|
| top border | 1 | `border-t` |
| padding | 4 block / 8 inline | `px-2 py-1` |
| group height | 32 border-box | `h-8` |
| group visible border | 1 | fields own their 1 px rules; the prototype approximates them with one group border |
| group radius | 10 | `rounded-lg` |
| name box | 92 wide; 32 in reference, 30 in prototype inside the group border | `w-[92px]`, `h-8` group |
| name box type | 12 mono | `text-xs font-mono` |
| `fx` cell | 36 wide, 11/16 semibold italic | `w-9`, `text-[11px] font-semibold italic` |
| input | flex, 14/20 | Input default `sm:text-sm` |
| placeholder | muted at 72 % | `placeholder:text-muted-foreground/72` |
| row height | 41 (1 + 8 + 32) | measured reference; subject is 44 because its group is 34 content-box + 2 row rules |

### Dark tokens

Chrome uses the same Extend semantic tokens as Select:
`--background`, `--foreground`, `--popover`, `--border`, `--input`, `--accent`,
`--muted-foreground`, `--ring`. The only explicit chrome value is the formula
group's asymmetric dark border: `#2f2f2f` sides, `#222222` bottom, `#101010`
surface; `fx` uses `#171717` (`XlsxFormulaBar.vue:547-596`).

## 3. States

| State | What changes | Reference | Subject |
|---|---|---|---|
| `default` | A2 selected; controls enabled; Arial 11; General; Assumptions; 100 % | yes | yes |
| `no-selection` | empty name box; style controls + formula input disabled | yes | yes |
| `empty-cell` | E5 selected; empty name/formula value; placeholder | yes | yes |
| `merge-pressed` | A1:B1 merged; Merge & Center pressed | yes | yes |
| `pivot-fields-pressed` | Pivot fields `aria-pressed` | yes | N/A |
| `appbar-menu` | workbook actions popup (reference 2 rows) | yes | 26 rows |
| `font-family-open` | 5-item font popup, Arial checked | yes | yes |
| `font-size-open` | 14-item size popup, `11 pt` checked | yes | labels omit ` pt` |
| `number-format-open` | 5 format options with leading icons | yes | icons missing |
| `number-format-custom-open` | B2 `0.0000`; 6th checked custom row | yes | no custom row |
| `sheet-select-open` | 3 sheets, active check; popup aligned to trigger | yes | below trigger |
| `merge-menu-open` | 4 icon rows, Merge Across/Cells, Unmerge Cells | yes | text only |
| `border-menu-open` | 7 icon rows + Border color submenu | yes | text only, hex list |
| `border-color-open` | border menu + 558×246 colour panel | yes | 85×190 hex list |
| `alignment-menu-open` | 3 wrap-icon rows | yes | text only |
| `text-color-open` | 554×242 colour panel | yes | N/A (native input) |
| `fill-color-open` | 554×242 colour panel | yes | N/A (native input) |
| `formula-focus` | formula input focused | yes | yes |
| `formula-escape` | draft `=SUM(B2:B3)` then Escape | draft stays | draft cancelled |
| `name-box-focus` | name box focused | read-only | editable combobox |
| `read-only` | all edit controls disabled | unknown | yes |

State groups: **resting chrome**, **selection modes**, **pressed buttons**,
**select popups**, **menu popups**, **colour popup**, **formula/name-box
interaction**.

Capture axes, not states: 1440×900 and 390×844; light/dark; pointer vs
`pointer: coarse` touch. `dark`, `390` and `touch` are not counted as states.

There is no accepted ToggleGroup pressed state. The reference `EditorToolbar`
does not pass `pressed` to its vendored ToggleGroup items, so a click only
leaves a hover; the old `bold-active`/`center-active` captures are withdrawn.
Button pressed states are accepted separately: `merge-pressed` and
`pivot-fields-pressed` (reference only).

## 4. Prototype validation

The prototype was captured by the same script at 1440×900 and 390×844,
light/dark, DPR 2.

| Check | default | no-selection | empty-cell |
|---|---:|---:|---:|
| capture dimensions | 6/6 identical | 6/6 identical | 6/6 identical |
| median changed pixels (1 % fuzz) | **1.42 %** | **1.14 %** | **1.29 %** |
| median RMSE | 9.71 % | 6.91 % | 8.70 % |
| 390 wrap | same chrome height and cluster breaks | same | same |

The prototype models the resting chrome plus the no-selection and empty-cell
formula states. It does not model the merge/pivot pressed surfaces, popups or
the app-bar menu.

The residual is text/icon anti-aliasing and a few icon glyph edges; row heights,
cluster order, control widths, wrap points, formula group and border radii are
identical.

Reproduce:

```bash
node tools/xlsx-study/capture.mjs --app spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/xlsx-study/compare.mjs
```

## 5. What the spec deliberately omits

- Framework class names and raw DOM structure.
- Menu/popup internals (the prototype is a resting-chrome spec).
- Product-only app-bar commands; the reference menu has Download/Upload only.
- Grid, sheet tabs, charts, authoring dialogs.
- Tooltip timing and hover tooltips.
- Animation starting/ending frames.

## 6. Subject mapping (diagnostic)

| Spec element | Subject today | Delta |
|---|---|---|
| app bar | `XlsxToolbar variant="editor"` | height/structure match; menu content differs |
| format row | `XlsxEditorRibbon` | cluster order matches; menu items lack icons/labels, row density differs |
| formula row | `XlsxFormulaBar variant="editor"` | 44 px vs 41; subject group 34 content-box + 2 row rules |
| app-bar menu | custom `xlsx-toolbar__menu` | 26 rows, 208×836 vs 2 rows, 160×66 |
| custom number format | fixed five options | trigger `Number`; no `0.0000` row |
| name box | editable combobox | reference input is read-only |
| formula Escape | cancels draft | reference leaves the draft |
| font size labels | `String(value)` | missing ` pt` |
| number format items | text only | missing leading icons |
| merge/border/alignment items | text only | missing icons, casing, 36 px rows |
| touch | visual 44 px controls | upstream keeps 28 desktop / 32 narrow px + invisible hit target; subject +13 px vs its own narrow chrome |
| zoom/color pickers | native select / native color input | no in-page popup like reference |

This table is a handoff, not an implementation diff.
