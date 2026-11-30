# XLSX sheet tabs — simplified renderable spec (issue #273)

Upstream source: `tools/extend-reference/src/upstream/components/extend/xlsx-viewer.tsx`
`WorkbookSheetTabs` / `WorkbookSheetTabsInner` (1100–1393), using Base UI
`Tabs` + `ScrollArea`; L1 static reference:
`tools/extend-reference/src/vendor/extend/xlsx-sheet-tabs.tsx`.

Prototype: [`../../../tools/tabs-study/spec/index.html`](../../../tools/tabs-study/spec/index.html).

## 1. Semantic tree

```
SheetTabStrip                    border-top 1, muted/40, px 12 py 8
└─ ScrollArea                     h 40; h 50 when content overflows x
   └─ Row                        h 100%, align center
      └─ TabsList                w fit, gap 0/2, p 2, radius 10, bg muted,
         │                       text muted-foreground/72
         └─ TabsTrigger × n      h 36 narrow / 32 desktop, px 9, radius 8,
                                 max-w 192, font 500, text 16/14
            └─ Label             truncate
```

The reference puts the active pill in an absolutely positioned
`TabsIndicator` behind the trigger. The subject paints the same background and
shadow on the active trigger itself. The rendered pixels are identical; the
prototype follows the subject's simpler box model.

A one-sheet workbook has **no strip** upstream (`if (sheets.length <= 1) return
null`, `xlsx-viewer.tsx:1297`). The subject renders one tab.

## 2. Constraints

| Constraint | Value | Evidence |
|---|---:|---|
| strip block padding | 8 | `px-3 py-2` |
| strip inline padding | 12 | `px-3` |
| strip background | muted at 40 % | `bg-muted/40` |
| strip top border | 1 | `border-t` |
| viewport height | 40 / 50 overflow | `h-10 … h-[50px]` |
| viewport block padding | 14 | `pb-3.5` scrollbar gutter |
| list gap | 0 / 2 | `gap-x-0.5` |
| list padding | 2 | `p-0.5` |
| list radius | 10 | `rounded-lg` |
| list background | muted | `bg-muted` |
| list text | muted-foreground at 72 % | `text-muted-foreground/72` |
| tab height | 36 narrow / 32 ≥640 | `h-9 sm:h-8` |
| tab inline padding | 9 | `px-[calc(--spacing(2.5)-1px)]` |
| tab radius | 8 | `rounded-md` |
| tab max width | 192 | `max-w-48` |
| tab font | 16/24 narrow, 14/20 desktop, weight 500 | `text-base sm:text-sm font-medium` |
| active surface | background + shadow | `bg-background shadow-sm/5 dark:bg-input` |
| hover text | muted-foreground | `hover:text-muted-foreground` |
| focus ring | 2 px ring | `focus-visible:ring-2 ring-ring` |
| overflow threshold | scrollWidth − clientWidth > 1 | L1 `measureOverflow` |
| preview card | 220 wide; measured 140.72 high (source 220×140 + border), gap 12 above tab | upstream constants + measured box |
| preview open/close delay | 500 ms / 80 ms | `previewOpenDelayMs`, close timer |

Measured closed strip: **57 px**; overflow strip: **67 px**. Three short tabs
are 223 px wide; 15 tabs are 1211 px and overflow the 1176 px viewport.

Dark uses `bg-muted/40`, `bg-muted`, `bg-background`/`bg-input` and
`text-muted-foreground` through the Extend tokens; there are no local hex
colors in the strip.

## 3. States

| State | What changes | Reference | Subject |
|---|---|---|---|
| `default` | 3 tabs; Assumptions active | yes | yes |
| `active` | P&L active (indicator/background) | yes | yes |
| `active-end` | last tab active; strip scrolled to end | yes + transient scrollbar | yes, no scrollbar |
| `hover` | P&L hovered; full muted-foreground (light darkens, dark lightens) | yes | yes |
| `preview` | P&L hovered 500 ms; 220-wide card above | yes | N/A |
| `focus` | P&L focus-visible 2 px ring | yes | yes |
| `overflow` | 15 tabs; viewport 50, strip 67 | yes | yes |
| `scrolled` | overflow at scroll end | yes | yes |
| `drag` | source tab 45 % + 2 px drop indicator | N/A | yes |
| `actions` | prev/next + add/remove | N/A | yes |
| `hidden` | hidden tab italic 55 % + unhide eye | N/A | yes |
| `single-sheet` | no strip when one sheet | **no strip** | one tab |
| `context-menu` | Add/Delete/Rename/Hide/Unhide | N/A | yes |
| `read-only` | no drag/menu/actions | N/A | yes |

Capture axes, not states: 1440×900 / 390×844, light/dark, pointer/touch.

## 4. Prototype validation

The prototype was captured by the same script at all six viewport/theme/touch
combinations.

| State | Same size | Median changed px |
|---|---|---:|
| default | 6/6 | **0.05 %** |
| active | 6/6 | **0.09 %** |
| hover | 6/6 | **0.10 %** |
| focus | 6/6 | **0.05 %** |
| overflow | 6/6 | **0.24 %** |
| scrolled | 6/6 | **0.33 %** |

The prototype models the settled reference strip. It does **not** model the
one-sheet null branch, the hover preview, the transient active-end scrollbar, or
the subject-only drag/actions/hidden/context-menu/read-only extensions. Rename,
chartsheet tabs and the Unhide submenu are modelled in source/tests but are not
captured or prototyped.

Reproduce:

```bash
node tools/tabs-study/capture.mjs --app spec \
  --viewports 1440x900,390x844,390x844:touch --themes light,dark
node tools/tabs-study/compare.mjs
```

## 5. Subject mapping

| Spec element | Subject today | Delta |
|---|---|---|
| strip / list / tab geometry | `XlsxSheetTabs.vue` | pixel-identical in all settled core states |
| active surface | active trigger background | reference uses an indicator; L1 also paints the trigger, so 24/24 cannot discriminate; pixels identical |
| overflow | same 50 px viewport | pixel-identical |
| active-end | same scroll position | reference transient scrollbar differs 1.4 % desktop / 0.3 % mobile |
| one-sheet workbook | renders one tab | reference renders no strip |
| preview | production code exists | harness controller has no thumbnails; unknown |
| drag/reorder | subject extension | no reference; 2 px indicator, 45 % source |
| add/remove/nav | opt-in `showSheetActions` | no reference |
| hidden/unhide | subject extension | no reference |
| context menu | subject extension | no reference |
| rename | inline editor | modelled in source/tests; not captured |
| chartsheet | mixed tab kind | modelled in source/tests; not captured |
| unhide submenu | hidden-sheet list | modelled in source/tests; not captured |
| read-only | no drag/menu/actions | no reference |
