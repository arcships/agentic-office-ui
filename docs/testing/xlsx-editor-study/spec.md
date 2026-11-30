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
├─ FormulaRow                     41 px including its top rule
│  └─ Group                       32 px, border, radius 10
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
| group height | 32 | `h-8` |
| group border | 1 | `border-input` |
| group radius | 10 | `rounded-lg` |
| name box | 92 wide, 30 high inside border | `w-[92px]`, `h-8` group |
| name box type | 12 mono | `text-xs font-mono` |
| `fx` cell | 36 wide, 11/16 semibold italic | `w-9`, `text-[11px] font-semibold italic` |
| input | flex, 14/20 | Input default `sm:text-sm` |
| placeholder | muted at 72 % | `placeholder:text-muted-foreground/72` |
| row height | 41 (1 + 8 + 32) | measured reference |

### Dark tokens

Chrome uses the same Extend semantic tokens as Select:
`--background`, `--foreground`, `--popover`, `--border`, `--input`, `--accent`,
`--muted-foreground`, `--ring`. The only explicit chrome value is the formula
group's asymmetric dark border: `#2f2f2f` sides, `#222222` bottom, `#101010`
surface; `fx` uses `#171717` (`XlsxFormulaBar.vue:547-596`).

## 3. States

| State | What changes | Capture |
|---|---|---|
| `default` | A2 selected; controls enabled; Arial 11; General; Assumptions; 100 % | `captures/reference/1440x900/light/default.png` |
| `bold-active` | Bold toggle pressed (accent) | `bold-active.png` |
| `center-active` | Align center pressed | `center-active.png` |
| `appbar-menu` | Workbook actions popup | `appbar-menu.png` |
| `font-family-open` | 5-item font popup, Arial checked | `font-family-open.png` |
| `font-size-open` | 14-item size popup, 11 pt checked | `font-size-open.png` |
| `number-format-open` | General/Number/Currency/Percent/Date, leading icons | `number-format-open.png` |
| `sheet-select-open` | Assumptions/P&L/Notes, active check | `sheet-select-open.png` |
| `merge-menu-open` | Merge & Center / Across / Cells / Unmerge | `merge-menu-open.png` |
| `border-menu-open` | edge presets, group presets, Border color submenu | `border-menu-open.png` |
| `alignment-menu-open` | Do not wrap / Shrink to fit / Do not shrink | `alignment-menu-open.png` |
| `formula-focus` | formula input focused | `formula-focus.png` |
| dark | `.dark` class on `<html>` | `captures/reference/1440x900/dark/` |
| 390 | natural wrap, same control widths | `captures/reference/390x844/` |
| touch | `pointer: coarse`; upstream visual boxes unchanged | `captures/reference/390x844-touch/` |

State groups: **resting chrome**, **active toggles**, **select popups**,
**menu popups**, **formula focus**, **theme**, **viewport/touch**.

## 4. Prototype validation

The prototype was captured by the same script at 1440×900 and 390×844,
light/dark, DPR 2.

| Check | Result |
|---|---|
| capture dimensions | identical to reference in all 6 cases |
| median changed pixels (1 % fuzz) | **1.42 %** |
| median RMSE | 9.71 % |
| open/active state | bold/center toggles render the same pressed surface |
| 390 wrap | same 334 px chrome height and same cluster line breaks |

The residual is text/icon anti-aliasing and a few icon glyph edges; row heights,
cluster order, control widths, wrap points, formula group and border radii are
identical. The prototype does **not** model the popups or the app-bar menu; those
are specified by the state table and the gap report.

Reproduce:

```bash
node tools/xlsx-study/capture.mjs --app spec \
  --viewports 1440x900,390x844 --themes light,dark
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
| formula row | `XlsxFormulaBar variant="editor"` | 44 px vs 41 px |
| app-bar menu | custom `xlsx-toolbar__menu` | host extras; 884 px tall vs 184 |
| font size labels | `String(value)` | missing ` pt` |
| number format items | text only | missing leading icons |
| merge/border/alignment items | text only | missing icons, casing, 36 px rows |
| touch | visual 44 px controls | upstream keeps 36/32 px + invisible hit target |
| zoom/color pickers | native select / native color input | no in-page popup like reference |

This table is a handoff, not an implementation diff.
