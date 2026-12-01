// Pinned upstream canvas runtime for the CSV block (#298).
//
// The reference uses React + @glideapps/glide-data-grid 6.0.4-alpha24. The
// product keeps the Vue API and mounts the same canvas through a small React
// island so default geometry, selection, scrolling and text AA are identical
// instead of approximated by a DOM table.

export interface CsvGlideSelection {
  col: number
  row: number
}

export interface CsvGlideOptions {
  headers: readonly string[]
  rows: readonly (readonly string[])[]
  zoom: number
  isDark: boolean
  selection: CsvGlideSelection | null
  searchEnabled: boolean
  onSelectionChange?: (cell: CsvGlideSelection | null) => void
}

export interface CsvGlideHandle {
  update(options: CsvGlideOptions): void
  scrollToCell(col: number, row: number): void
  destroy(): void
}

const ZOOM_SCALE: Record<number, number> = {
  75: 0.75,
  100: 1,
  125: 1.25,
  150: 1.5,
  200: 2,
}

function glideTheme(isDark: boolean, zoom: number): Record<string, unknown> {
  const scale = (value: number) => Math.round(value * zoom)
  return {
    accentColor: isDark ? "#60a5fa" : "#2563eb",
    accentLight: isDark ? "#1d4ed826" : "#dbeafe",
    accentFg: "#ffffff",
    textDark: isDark ? "#e5e5e5" : "#171717",
    textMedium: isDark ? "#a3a3a3" : "#525252",
    textLight: isDark ? "#737373" : "#a3a3a3",
    textBubble: isDark ? "#f5f5f5" : "#171717",
    textHeader: isDark ? "#f5f5f5" : "#171717",
    textGroupHeader: isDark ? "#a3a3a3" : "#525252",
    bgCell: isDark ? "#0a0a0a" : "#ffffff",
    bgCellMedium: isDark ? "#171717" : "#fafafa",
    bgHeader: isDark ? "#171717" : "#fafafa",
    bgHeaderHasFocus: isDark ? "#262626" : "#f5f5f5",
    bgHeaderHovered: isDark ? "#262626" : "#f5f5f5",
    borderColor: isDark ? "#262626" : "#e5e5e5",
    horizontalBorderColor: isDark ? "#262626" : "#e5e5e5",
    cellHorizontalPadding: scale(8),
    cellVerticalPadding: Math.max(2, scale(3)),
    headerIconSize: scale(18),
    baseFontStyle: `${scale(13)}px`,
    headerFontStyle: `600 ${scale(13)}px`,
    markerFontStyle: `${scale(11)}px`,
    fontFamily: '-apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif',
    editorFontSize: `${scale(13)}px`,
  }
}

export async function mountCsvGlideGrid(
  container: HTMLElement,
  initial: CsvGlideOptions,
): Promise<CsvGlideHandle> {
  const [React, ReactDom, glide] = await Promise.all([
    import("react"),
    import("react-dom/client"),
    import("@glideapps/glide-data-grid"),
  ])

  let current = initial
  let gridRef: {
    scrollTo?: (
      col: number,
      row: number,
      dir: string,
      paddingX: number,
      paddingY: number,
      align: { vAlign: string; hAlign: string },
    ) => void
  } | null = null
  const root = ReactDom.createRoot(container)

  function selectionFor(options: CsvGlideOptions): unknown {
    if (!options.searchEnabled) return undefined
    if (!options.selection) return glide.emptyGridSelection
    const cell: [number, number] = [options.selection.col, options.selection.row]
    return {
      columns: glide.CompactSelection.empty(),
      rows: glide.CompactSelection.empty(),
      current: {
        cell,
        range: { x: cell[0], y: cell[1], width: 1, height: 1 },
        rangeStack: [],
      },
    }
  }

  function render(options: CsvGlideOptions): void {
    current = options
    const zoom = ZOOM_SCALE[options.zoom] ?? 1
    const scale = (value: number) => Math.round(value * zoom)
    const columnCount = Math.max(1, options.headers.length)
    const columns = Array.from({ length: columnCount }, (_, index) => ({
      id: `column-${index}`,
      title: options.headers[index] ?? `Column ${index + 1}`,
      width: scale(index === 0 ? 180 : 160),
    }))
    const getCellContent = ([col, row]: [number, number]) => {
      const value = options.rows[row]?.[col] ?? ""
      return {
        kind: glide.GridCellKind.Text,
        data: value,
        displayData: value,
        allowOverlay: true,
        readonly: true,
      }
    }
    const props: Record<string, unknown> = {
      ref: (instance: typeof gridRef) => {
        gridRef = instance
      },
      columns,
      rows: options.rows.length,
      getCellContent,
      rowMarkers: "number",
      rowSelectionMode: "multi",
      scrollToActiveCell: options.searchEnabled,
      keybindings: { search: true },
      smoothScrollX: true,
      smoothScrollY: true,
      getCellsForSelection: true,
      width: "100%",
      height: "100%",
      theme: glideTheme(options.isDark, zoom),
      rowHeight: scale(34),
      headerHeight: scale(36),
    }
    if (options.searchEnabled) {
      props.gridSelection = selectionFor(options)
      props.onGridSelectionChange = (selection: {
        current?: { cell?: [number, number] } | null
      }) => {
        const cell = selection.current?.cell
        options.onSelectionChange?.(
          cell ? { col: cell[0], row: cell[1] } : null,
        )
      }
    }
    root.render(React.createElement(glide.DataEditor as never, props as never))
  }

  render(initial)
  return {
    update(options) {
      render(options)
    },
    scrollToCell(col, row) {
      gridRef?.scrollTo?.(col, row, "both", 48, 48, {
        vAlign: "center",
        hAlign: "center",
      })
    },
    destroy() {
      root.unmount()
    },
  }
}
