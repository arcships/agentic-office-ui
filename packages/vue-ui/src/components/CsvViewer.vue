<!-- Adapted from extend-hq/ui 70fe70c6f1e1eee53954c6923f3d9f583557a57e (MIT). Copyright (c) 2026 CrowdView Inc, dba Extend; portions Copyright (c) 2023 shadcn. -->
<script setup lang="ts">
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  ref,
  watch,
} from "vue"
import { formatOfficeMessage } from "@arcships/office-interaction"
import type { OfficeMenuEntry } from "./ui/types"
import type { OfficeSearchStatus } from "./chrome/types"
import {
  csvCellAddress,
  decodeCsvBuffer,
  findCsvMatches,
  resolveCsvVisibleRange,
  serializeCsv,
  type CsvMatch,
  type CsvParseResult,
} from "../csv"
import { parseCsvTextUpstream } from "../csv-papa"
import {
  provideOfficeUiMessages,
  useOfficeUiLocale,
  useOfficeUiMessages,
} from "../i18n"
import OfficeIcon from "./OfficeIcon.vue"
import { useOfficeTheme } from "../composables/office-theme"
import OfficeIconButton from "./ui/OfficeIconButton.vue"
import OfficePopover from "./ui/OfficePopover.vue"
import OfficeSelect from "./ui/OfficeSelect.vue"
import OfficeButton from "./ui/OfficeButton.vue"
import OfficeDropdownMenu from "./ui/OfficeDropdownMenu.vue"
import { officeClass, toCssLength } from "./ui/types"
import OfficeErrorState from "./chrome/OfficeErrorState.vue"
import OfficeRibbon from "./chrome/OfficeRibbon.vue"
import OfficeStatusBar from "./chrome/OfficeStatusBar.vue"
import OfficeToolbar from "./chrome/OfficeToolbar.vue"
import OfficeToolbarGroup from "./chrome/OfficeToolbarGroup.vue"
import OfficeToolbarSeparator from "./chrome/OfficeToolbarSeparator.vue"
import type {
  CsvViewerDownloadEvent,
  CsvViewerError,
  CsvViewerLoadEvent,
  CsvViewerProps,
  CsvViewerState,
} from "../types"

const props = withDefaults(defineProps<CsvViewerProps>(), {
  data: undefined,
  file: undefined,
  src: undefined,
  fileName: undefined,
  delimiter: "auto",
  search: true,
  searchDebounce: 300,
  height: undefined,
  maxFileSize: 50 * 1024 * 1024,
  loading: false,
  locale: undefined,
  messages: undefined,
  class: "",
})

const emit = defineEmits<{
  load: [event: CsvViewerLoadEvent]
  error: [error: CsvViewerError]
  download: [event: CsvViewerDownloadEvent]
  "update:data": [text: string]
}>()

const themeCtx = useOfficeTheme()
const inheritedLocale = useOfficeUiLocale()
const inheritedMessages = useOfficeUiMessages()
const messagesOverride = computed(() => {
  if (props.messages !== undefined) return props.messages
  // The fallback catalog is English; passing it back as an override would
  // replace every translated key when `locale` switches to zh-CN. Only merge
  // an ambient catalog when the host did not choose a locale explicitly.
  if (props.locale !== undefined) return undefined
  return inheritedMessages.value
})
const m = provideOfficeUiMessages(
  () => props.locale ?? inheritedLocale.value,
  () => messagesOverride.value,
)

const ZOOM_OPTIONS = [75, 100, 125, 150, 200]
const BASE_ROW_HEIGHT = 34
const BASE_HEADER_HEIGHT = 37
const BASE_ZOOM = 100
const MIN_COLUMN_WIDTH = 64
const MAX_COLUMN_WIDTH = 960
const AUTOFIT_SAMPLE_ROWS = 1000
let nextCsvGridUid = 1
const gridUid = nextCsvGridUid++

const emptyParse = (): CsvParseResult => ({
  headers: [],
  rows: [],
  delimiter: ",",
  sourceHeaderCount: 0,
  columnCount: 0,
  error: null,
})

const parsed = ref<CsvParseResult>(emptyParse())
const errorState = ref<CsvViewerError | null>(null)
const fileName = ref<string | null>(props.fileName ?? null)
const isReading = ref(false)
const zoom = ref(BASE_ZOOM)
const scrollTop = ref(0)
const viewportHeight = ref(560)
const viewportWidth = ref(1200)
const customColumnWidths = ref<Record<number, number>>({})
const resizingColumn = ref<number | null>(null)
const selectedCell = ref<{ row: number; col: number } | null>(null)
const selectionAnchor = ref<{ row: number; col: number } | null>(null)
const caretCell = ref<{ row: number; col: number } | null>(null)
const copied = ref(false)
const viewportRef = ref<HTMLElement | null>(null)
const fileInputRef = ref<HTMLInputElement | null>(null)
let cellInputEl: HTMLInputElement | HTMLTextAreaElement | null = null
let activeResizeCleanup: (() => void) | null = null
let copyTimer: ReturnType<typeof setTimeout> | undefined
let pendingMouseDown: {
  row: number
  col: number
  x: number
  y: number
  wasSelected: boolean
  offset: number | null
} | null = null
let measureCtx: CanvasRenderingContext2D | null | undefined

const isZhLocale = computed(() =>
  String(props.locale ?? inheritedLocale.value ?? "en")
    .toLowerCase()
    .startsWith("zh"),
)

const searchQuery = ref("")
const searchResults = ref<CsvMatch[]>([])
const activeResultIndex = ref(0)
const searchStatus = ref<OfficeSearchStatus>("idle")
const searchOpen = ref(false)
const searchRequestId = ref(0)
let searchTimer: ReturnType<typeof setTimeout> | undefined
let readRequestId = 0
let activeFetchController: AbortController | null = null
let resizeObserver: ResizeObserver | null = null
const lastLoad = ref<
  | { kind: "file"; file: Blob; fileName: string | null }
  | { kind: "src"; src: string }
  | null
>(null)

const status = computed<CsvViewerState["status"]>(() => {
  if (props.loading || isReading.value) return "loading"
  if (errorState.value) return "error"
  if (parsed.value.rows.length === 0) return "empty"
  return "ready"
})

const zoomScale = computed(() => zoom.value / BASE_ZOOM)
const rowHeight = computed(() =>
  Math.max(1, Math.round(BASE_ROW_HEIGHT * zoomScale.value)),
)
const headerHeight = computed(() =>
  Math.max(1, Math.round(BASE_HEADER_HEIGHT * zoomScale.value)),
)
const rowHeaderWidth = computed(() =>
  Math.max(18, Math.round(33 * zoomScale.value)),
)
const columnWidths = computed(() =>
  parsed.value.headers.map((_, index) => {
    const baseWidth = customColumnWidths.value[index] ?? (index === 0 ? 180 : 160)
    return Math.max(MIN_COLUMN_WIDTH, Math.round(baseWidth * zoomScale.value))
  }),
)

const activeCellDomId = computed(() =>
  selectedCell.value
    ? cellDomId(selectedCell.value.row, selectedCell.value.col)
    : undefined,
)

const selectionRange = computed(() => {
  const active = selectedCell.value
  if (!active) return null
  const anchor = selectionAnchor.value ?? active
  return {
    minRow: Math.min(anchor.row, active.row),
    maxRow: Math.max(anchor.row, active.row),
    minCol: Math.min(anchor.col, active.col),
    maxCol: Math.max(anchor.col, active.col),
  }
})

const selectedCellValue = computed(() => {
  const active = selectedCell.value
  if (!active) return ""
  return valueAt(parsed.value.rows[active.row] ?? [], active.col)
})

const selectedCellMultiline = computed(() =>
  /[\r\n]/.test(selectedCellValue.value),
)

const selectedCellAddressLabel = computed(() => {
  const active = selectedCell.value
  if (!active) return ""
  return `${csvCellAddress(active.row, active.col)} · ${columnTitle(active.col)}`
})
const gridWidth = computed(
  () =>
    rowHeaderWidth.value +
    columnWidths.value.reduce((total, width) => total + width, 0),
)
const tableWidth = computed(() => Math.max(gridWidth.value, viewportWidth.value))
const visibleRange = computed(() =>
  resolveCsvVisibleRange({
    scrollTop: scrollTop.value,
    viewportHeight: viewportHeight.value,
    rowCount: parsed.value.rows.length,
    rowHeight: rowHeight.value,
  }),
)

const renderedRows = computed(() =>
  parsed.value.rows
    .slice(visibleRange.value.start, visibleRange.value.end)
    .map((cells, offset) => ({
      index: visibleRange.value.start + offset,
      cells,
    })),
)

const fillerColumnWidth = computed(() => Math.max(0, tableWidth.value - gridWidth.value))

const fillerRowCount = computed(() => {
  const content = viewportHeight.value - headerHeight.value - parsed.value.rows.length * rowHeight.value
  return Math.max(0, Math.ceil(content / rowHeight.value))
})

const rootClasses = computed(() =>
  officeClass("office-ui", "office-csv-viewer", props.class),
)

const rootStyle = computed(() =>
  props.height === undefined
    ? undefined
    : { blockSize: toCssLength(props.height) },
)

const tableStyle = computed(() => ({
  "--csv-font-size": `${Math.max(1, Math.round(13 * zoomScale.value))}px`,
  "--csv-marker-font-size": `${Math.max(1, Math.round(11 * zoomScale.value))}px`,
  width: `${tableWidth.value}px`,
}) as Record<string, string>)

const zoomSelectOptions = computed(() =>
  ZOOM_OPTIONS.map((value) => ({
    value: String(value),
    label: formatOfficeMessage(m.value.common.zoom.percent, { value }),
  })),
)

const activeSearchResult = computed<CsvMatch | null>(
  () => searchResults.value[activeResultIndex.value] ?? null,
)

const searchResultLabel = computed(() => {
  if (searchStatus.value === "searching") return m.value.vueUi.csvViewer.searching
  if (!searchQuery.value.trim()) return m.value.vueUi.csvViewer.noSearch
  if (!searchResults.value.length) return m.value.vueUi.csvViewer.noResults
  return `${activeResultIndex.value + 1} / ${searchResults.value.length}`
})

const searchResultAddress = computed(() => {
  const result = activeSearchResult.value
  if (!result) return ""
  return `${columnTitle(result.col)}!${result.address}`
})

const toolbarStatus = computed(() => {
  const csv = m.value.vueUi.csvViewer
  if (isReading.value) return csv.uploadPending
  if (status.value !== "ready") return ""
  return formatOfficeMessage(csv.status, {
    rows: parsed.value.rows.length,
    columns: parsed.value.columnCount,
  })
})

const statusLeftItems = computed(() => {
  const items: string[] = []
  if (toolbarStatus.value) items.push(toolbarStatus.value)
  if (status.value === "ready" && parsed.value.delimiter) {
    items.push(parsed.value.delimiter === "\t" ? "TSV" : "CSV")
  }
  return items
})

const canSearch = computed(() => status.value === "ready" && !isReading.value)
const canDownload = computed(
  () => status.value === "ready" && !isReading.value,
)

const errorMessage = computed(() => {
  const error = errorState.value
  if (!error) return ""
  const csv = m.value.vueUi.csvViewer
  switch (error.code) {
    case "INVALID_DELIMITER":
      return csv.invalidDelimiter
    case "UNTERMINATED_QUOTE":
      return csv.unterminatedQuote
    case "PARSE_ERROR":
      return error.detail || csv.parseError
    case "FILE_TOO_LARGE":
      return formatOfficeMessage(csv.fileTooLarge, {
        actual: error.actual ?? 0,
        allowed: error.allowed ?? 0,
      })
    case "READ_ERROR":
      return csv.readError
    case "FETCH_ERROR":
      return csv.loadError
    default:
      return csv.parseError
  }
})

const actionItems = computed<OfficeMenuEntry[]>(() => {
  const csv = m.value.vueUi.csvViewer
  return [
    {
      id: "download",
      label: csv.download,
      icon: "download",
      disabled: !canDownload.value,
      testId: "csv-download",
    },
    {
      id: "upload",
      label: csv.uploadShort,
      icon: "upload",
      disabled: isReading.value,
      testId: "csv-upload",
    },
  ]
})

function fileDisplayName(name: string | null | undefined): string | null {
  return name && name.trim() ? name : null
}

function delimiterForFile(name: string | null): string {
  if (props.delimiter !== "auto") return props.delimiter
  return name?.toLowerCase().endsWith(".tsv") ? "\t" : "auto"
}

function resetSearch(): void {
  if (searchTimer !== undefined) {
    clearTimeout(searchTimer)
    searchTimer = undefined
  }
  searchRequestId.value += 1
  searchQuery.value = ""
  searchResults.value = []
  activeResultIndex.value = 0
  searchStatus.value = "idle"
  selectedCell.value = null
  selectionAnchor.value = null
  caretCell.value = null
}

function resetState(name: string | null = null): void {
  stopColumnResize()
  parsed.value = emptyParse()
  errorState.value = null
  fileName.value = fileDisplayName(name)
  customColumnWidths.value = {}
  selectedCell.value = null
  selectionAnchor.value = null
  caretCell.value = null
  scrollTop.value = 0
  resetSearch()
}

function applyText(text: string, name: string | null): void {
  stopColumnResize()
  const delimiter = delimiterForFile(name)
  const result = parseCsvTextUpstream(text, {
    delimiter: delimiter === "auto" ? undefined : delimiter,
  })
  fileName.value = fileDisplayName(name)
  customColumnWidths.value = {}
  selectedCell.value = null
  selectionAnchor.value = null
  caretCell.value = null
  scrollTop.value = 0
  resetSearch()
  if (result.error) {
    parsed.value = emptyParse()
    errorState.value = {
      code: result.error.code,
      detail: result.error.detail,
    }
    emit("error", errorState.value)
    return
  }
  parsed.value = result
  errorState.value = null
  if (result.rows.length > 0) {
    emit("load", {
      fileName: fileName.value,
      headers: [...result.headers],
      rows: result.rows.map((row) => [...row]),
      delimiter: result.delimiter,
    })
  }
}

function failWith(error: CsvViewerError, name: string | null = null): void {
  parsed.value = emptyParse()
  fileName.value = fileDisplayName(name)
  resetSearch()
  errorState.value = error
  emit("error", error)
}

function sourceName(url: string): string | null {
  if (!url) return null
  try {
    const parsedUrl = new URL(url, "http://localhost")
    const last = parsedUrl.pathname.split("/").filter(Boolean).pop()
    return last ? decodeURIComponent(last) : null
  } catch {
    return null
  }
}

async function readBlob(
  blob: Blob,
  name: string | null,
  remember: boolean,
): Promise<void> {
  const requestId = ++readRequestId
  isReading.value = true
  errorState.value = null
  try {
    if (blob.size > props.maxFileSize) {
      const error: CsvViewerError = {
        code: "FILE_TOO_LARGE",
        actual: blob.size,
        allowed: props.maxFileSize,
      }
      failWith(error, name)
      return
    }
    const text = decodeCsvBuffer(await blob.arrayBuffer())
    if (requestId !== readRequestId) return
    if (remember) lastLoad.value = { kind: "file", file: blob, fileName: name }
    applyText(text, name)
    emit("update:data", text)
  } catch (error) {
    if (requestId !== readRequestId) return
    failWith(
      {
        code: "READ_ERROR",
        detail: error instanceof Error ? error.message : undefined,
      },
      name,
    )
  } finally {
    if (requestId === readRequestId) isReading.value = false
  }
}

async function loadSource(url: string): Promise<void> {
  if (typeof fetch !== "function") {
    failWith({ code: "FETCH_ERROR", detail: "fetch is unavailable" })
    return
  }
  const requestId = ++readRequestId
  activeFetchController?.abort()
  const controller = new AbortController()
  activeFetchController = controller
  isReading.value = true
  errorState.value = null
  try {
    const response = await fetch(url, { signal: controller.signal })
    if (!response.ok) {
      throw new Error(`HTTP ${response.status}`)
    }
    const buffer = await response.arrayBuffer()
    if (requestId !== readRequestId) return
    const text = decodeCsvBuffer(buffer)
    lastLoad.value = { kind: "src", src: url }
    applyText(text, sourceName(url))
    emit("update:data", text)
  } catch (error) {
    if (requestId !== readRequestId || controller.signal.aborted) return
    failWith({
      code: "FETCH_ERROR",
      detail: error instanceof Error ? error.message : undefined,
    })
  } finally {
    if (requestId === readRequestId) {
      isReading.value = false
      if (activeFetchController === controller) activeFetchController = null
    }
  }
}

function loadProps(): void {
  readRequestId += 1
  activeFetchController?.abort()
  activeFetchController = null
  if (props.data !== undefined) {
    isReading.value = false
    lastLoad.value = null
    applyText(props.data, props.fileName ?? null)
    return
  }
  if (props.file) {
    lastLoad.value = { kind: "file", file: props.file, fileName: props.fileName ?? null }
    void readBlob(props.file, props.fileName ?? null, false)
    return
  }
  if (props.src) {
    lastLoad.value = { kind: "src", src: props.src }
    void loadSource(props.src)
    return
  }
  isReading.value = false
  resetState(props.fileName ?? null)
}

watch(
  () => [props.data, props.file, props.src] as const,
  () => {
    loadProps()
  },
  { immediate: true },
)

watch(
  () => props.search,
  (enabled) => {
    if (!enabled) resetSearch()
  },
)

watch(
  () => props.fileName,
  (value) => {
    if (value !== undefined) fileName.value = fileDisplayName(value)
  },
)

watch(
  () => props.delimiter,
  () => loadProps(),
)

function openFilePicker(): void {
  if (isReading.value) return
  fileInputRef.value?.click()
}

function handleInputChange(event: Event): void {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (!file) return
  input.value = ""
  lastLoad.value = { kind: "file", file, fileName: file.name }
  void readBlob(file, file.name, true)
}

function retryLastLoad(): void {
  if (!lastLoad.value) {
    openFilePicker()
    return
  }
  if (lastLoad.value.kind === "src") {
    void loadSource(lastLoad.value.src)
  } else {
    void readBlob(lastLoad.value.file, lastLoad.value.fileName, false)
  }
}

function reload(): void {
  if (lastLoad.value?.kind === "src") {
    void loadSource(lastLoad.value.src)
    return
  }
  if (lastLoad.value?.kind === "file") {
    void readBlob(lastLoad.value.file, lastLoad.value.fileName, false)
    return
  }
  loadProps()
}

function download(): void {
  if (!canDownload.value) return
  const text = serializeCsv(parsed.value.headers, parsed.value.rows, {
    delimiter: parsed.value.delimiter,
  })
  const name = ensureCsvExtension(fileName.value ?? "data.csv")
  emit("download", { fileName: name, text })
  if (
    typeof document === "undefined"
    || typeof URL === "undefined"
    || typeof URL.createObjectURL !== "function"
  ) return
  const blob = new Blob([text], { type: "text/csv;charset=utf-8" })
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement("a")
  anchor.href = url
  anchor.download = name
  anchor.rel = "noopener"
  document.body.append(anchor)
  anchor.click()
  anchor.remove()
  window.setTimeout(() => URL.revokeObjectURL(url), 0)
}

function ensureCsvExtension(name: string): string {
  const lower = name.toLowerCase()
  return lower.endsWith(".csv") || lower.endsWith(".tsv") ? name : `${name}.csv`
}

function handleActionSelect(entry: OfficeMenuEntry): void {
  if (entry.type === "separator" || entry.type === "label" || entry.type === "group") {
    return
  }
  if (!("id" in entry)) return
  if (entry.id === "download") download()
  else if (entry.id === "upload") openFilePicker()
}

function setZoom(value: number): void {
  const finite = Number.isFinite(value) ? value : BASE_ZOOM
  const clamped = Math.min(
    ZOOM_OPTIONS[ZOOM_OPTIONS.length - 1] as number,
    Math.max(ZOOM_OPTIONS[0] as number, Math.round(finite)),
  )
  zoom.value = clamped
}

function zoomIn(): void {
  setZoom(zoom.value + 25)
}

function zoomOut(): void {
  setZoom(zoom.value - 25)
}

function columnTitle(index: number): string {
  const raw = parsed.value.headers[index]?.trim()
  if (raw) return raw
  const csv = m.value.vueUi.csvViewer
  if (index >= parsed.value.sourceHeaderCount) {
    return formatOfficeMessage(csv.extraColumn, {
      index: index - parsed.value.sourceHeaderCount + 1,
    })
  }
  return formatOfficeMessage(csv.column, { index: index + 1 })
}

function valueAt(cells: readonly string[], column: number): string {
  return cells[column] ?? ""
}

function highlightSegments(
  value: string,
  text: string,
): Array<{ text: string; match: boolean }> {
  const query = text.trim().toLowerCase()
  if (!query) return [{ text: value, match: false }]
  const haystack = value.toLowerCase()
  const segments: Array<{ text: string; match: boolean }> = []
  let start = 0
  let found = haystack.indexOf(query, start)
  while (found >= 0) {
    if (found > start) {
      segments.push({ text: value.slice(start, found), match: false })
    }
    segments.push({
      text: value.slice(found, found + query.length),
      match: true,
    })
    start = found + query.length
    found = haystack.indexOf(query, start)
  }
  if (start < value.length) {
    segments.push({ text: value.slice(start), match: false })
  }
  return segments.length ? segments : [{ text: value, match: false }]
}

function cellDomId(row: number, col: number): string {
  return `csv-${gridUid}-c-${row}-${col}`
}

function bindCellInput(el: unknown): void {
  cellInputEl =
    el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement
      ? el
      : null
}

function getBaseColumnWidth(col: number): number {
  return customColumnWidths.value[col] ?? (col === 0 ? 180 : 160)
}

function setColumnWidth(col: number, width: number): void {
  if (col < 0 || col >= parsed.value.headers.length) return
  if (!Number.isFinite(width)) return
  const clamped = Math.min(MAX_COLUMN_WIDTH, Math.max(MIN_COLUMN_WIDTH, Math.round(width)))
  customColumnWidths.value = {
    ...customColumnWidths.value,
    [col]: clamped,
  }
}

function getMeasureContext(): CanvasRenderingContext2D | null {
  if (measureCtx !== undefined) return measureCtx
  if (typeof document === "undefined") {
    measureCtx = null
    return null
  }
  try {
    const canvas = document.createElement("canvas")
    const ctx = canvas.getContext?.("2d") ?? null
    if (ctx && typeof ctx.measureText === "function") {
      ctx.font = "13px system-ui, -apple-system, BlinkMacSystemFont, sans-serif"
      measureCtx = ctx
      return ctx
    }
  } catch {
    // Fallback to character estimation when 2D canvas is unavailable.
  }
  measureCtx = null
  return null
}

function estimateLineWidth(line: string): number {
  let width = 0
  for (const ch of line) {
    const code = ch.codePointAt(0) ?? 0
    if (code >= 0x2e80) {
      width += 13
    } else if (ch === "\t" || ch === " ") {
      width += 4
    } else if ("ilIjtfr.,:;!'\"|`()[]{}".includes(ch)) {
      width += 4.2
    } else if (code >= 0x41 && code <= 0x5a) {
      width += 8.4
    } else if ("mwMW@%#&".includes(ch)) {
      width += 10.5
    } else {
      width += 7.4
    }
  }
  return width
}

function measureTextBaseWidth(text: string): number {
  if (!text) return 0
  const lines = text.split(/\r?\n/)
  const ctx = getMeasureContext()
  let max = 0
  for (const line of lines) {
    if (!line) continue
    let lineWidth = 0
    if (ctx) {
      const measured = ctx.measureText(line).width
      lineWidth = measured > 0 ? measured : estimateLineWidth(line)
    } else {
      lineWidth = estimateLineWidth(line)
    }
    if (lineWidth > max) max = lineWidth
  }
  return max
}

function autoFitColumn(col: number): void {
  if (col < 0 || col >= parsed.value.headers.length) return
  let maxWidth = measureTextBaseWidth(columnTitle(col)) * 1.08
  const rowCount = parsed.value.rows.length
  const sampleLimit = Math.min(rowCount, AUTOFIT_SAMPLE_ROWS)
  for (let row = 0; row < sampleLimit; row += 1) {
    const width = measureTextBaseWidth(valueAt(parsed.value.rows[row] ?? [], col))
    if (width > maxWidth) maxWidth = width
  }
  if (rowCount > sampleLimit) {
    for (const rendered of renderedRows.value) {
      const width = measureTextBaseWidth(valueAt(rendered.cells, col))
      if (width > maxWidth) maxWidth = width
    }
    const active = selectedCell.value
    if (active && active.row >= sampleLimit) {
      const width = measureTextBaseWidth(valueAt(parsed.value.rows[active.row] ?? [], col))
      if (width > maxWidth) maxWidth = width
    }
  }
  setColumnWidth(col, Math.ceil(maxWidth + 28))
}

function stopColumnResize(): void {
  if (activeResizeCleanup) {
    const cleanup = activeResizeCleanup
    activeResizeCleanup = null
    cleanup()
  }
  resizingColumn.value = null
}

function startColumnResize(col: number, event: PointerEvent | MouseEvent): void {
  if (activeResizeCleanup) {
    // Ignore duplicate synthetic mousedown immediately after pointerdown.
    return
  }
  if (event.button !== undefined && event.button !== 0) return
  const startX = event.clientX
  const startBaseWidth = getBaseColumnWidth(col)
  resizingColumn.value = col

  const handleMove = (moveEvent: PointerEvent | MouseEvent) => {
    const deltaBase = (moveEvent.clientX - startX) / (zoomScale.value || 1)
    setColumnWidth(col, startBaseWidth + deltaBase)
  }

  const handleUp = () => {
    stopColumnResize()
  }

  const prevCursor = typeof document !== "undefined" ? document.body.style.cursor : ""
  const prevUserSelect = typeof document !== "undefined" ? document.body.style.userSelect : ""
  if (typeof document !== "undefined") {
    document.body.style.cursor = "col-resize"
    document.body.style.userSelect = "none"
  }

  window.addEventListener("pointermove", handleMove)
  window.addEventListener("mousemove", handleMove)
  window.addEventListener("pointerup", handleUp)
  window.addEventListener("pointercancel", handleUp)
  window.addEventListener("mouseup", handleUp)

  activeResizeCleanup = () => {
    window.removeEventListener("pointermove", handleMove)
    window.removeEventListener("mousemove", handleMove)
    window.removeEventListener("pointerup", handleUp)
    window.removeEventListener("pointercancel", handleUp)
    window.removeEventListener("mouseup", handleUp)
    if (typeof document !== "undefined") {
      document.body.style.cursor = prevCursor
      document.body.style.userSelect = prevUserSelect
    }
  }
}

function resizerLabel(col: number): string {
  return isZhLocale.value
    ? `调整「${columnTitle(col)}」列宽（双击自适应）`
    : `Resize ${columnTitle(col)} column (double-click to auto-fit)`
}

function selectCell(row: number, col: number): void {
  caretCell.value = null
  selectedCell.value = { row, col }
  selectionAnchor.value = { row, col }
}

function isSelected(row: number, col: number): boolean {
  return selectedCell.value?.row === row && selectedCell.value?.col === col
}

function isInSelectionRange(row: number, col: number): boolean {
  const range = selectionRange.value
  if (!range) return false
  return (
    row >= range.minRow &&
    row <= range.maxRow &&
    col >= range.minCol &&
    col <= range.maxCol
  )
}

function isCaretCell(row: number, col: number): boolean {
  return caretCell.value?.row === row && caretCell.value?.col === col
}

function isTabStopCell(row: number, col: number): boolean {
  if (selectedCell.value) {
    return selectedCell.value.row === row && selectedCell.value.col === col
  }
  return row === 0 && col === 0
}

function resolveClickOffset(
  cellEl: HTMLElement | null,
  clientX: number,
  clientY: number,
): number | null {
  if (!cellEl || typeof document === "undefined") return null
  try {
    const doc = document as Document & {
      caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null
      caretRangeFromPoint?: (x: number, y: number) => Range | null
    }
    let node: Node | null = null
    let offset = 0
    if (typeof doc.caretPositionFromPoint === "function") {
      const pos = doc.caretPositionFromPoint(clientX, clientY)
      if (pos) {
        node = pos.offsetNode
        offset = pos.offset
      }
    } else if (typeof doc.caretRangeFromPoint === "function") {
      const range = doc.caretRangeFromPoint(clientX, clientY)
      if (range) {
        node = range.startContainer
        offset = range.startOffset
      }
    }
    if (!node || !cellEl.contains(node)) return null
    const pre = document.createRange()
    pre.selectNodeContents(cellEl)
    pre.setEnd(node, offset)
    return pre.toString().length
  } catch {
    return null
  }
}

function wordBoundsAt(text: string, offset: number): [number, number] {
  if (!text) return [0, 0]
  const clamped = Math.max(0, Math.min(text.length, offset))
  const isWord = (ch: string) => /[\w\u4e00-\u9fff]/.test(ch)
  let start = clamped
  let end = clamped
  if (start > 0 && !isWord(text[start] ?? "") && isWord(text[start - 1] ?? "")) {
    start -= 1
    end = start
  }
  if (!isWord(text[start] ?? "")) return [0, text.length]
  while (start > 0 && isWord(text[start - 1] ?? "")) start -= 1
  while (end < text.length && isWord(text[end] ?? "")) end += 1
  return [start, end]
}

async function focusGridCellElement(row: number, col: number): Promise<void> {
  await nextTick()
  const cell = viewportRef.value?.querySelector?.(
    `[data-csv-cell="${row}:${col}"]`,
  ) as HTMLElement | null
  cell?.focus?.({ preventScroll: true })
}

async function revealAndFocusCell(row: number, col: number): Promise<void> {
  await revealCell(row, col)
  const cell = viewportRef.value?.querySelector?.(
    `[data-csv-cell="${row}:${col}"]`,
  ) as HTMLElement | null
  cell?.focus?.({ preventScroll: true })
}

async function enterCaretMode(
  row: number,
  col: number,
  options: {
    caretToEnd?: boolean
    offset?: number | null
    selectWordAtOffset?: number | null
    selectAll?: boolean
  } = {},
): Promise<void> {
  if (
    row < 0 ||
    row >= parsed.value.rows.length ||
    col < 0 ||
    col >= parsed.value.headers.length
  ) {
    return
  }
  selectedCell.value = { row, col }
  selectionAnchor.value = { row, col }
  caretCell.value = { row, col }
  await nextTick()
  const input = cellInputEl
  if (!input) return
  input.focus({ preventScroll: true })
  const len = input.value.length
  if (typeof input.setSelectionRange !== "function") return
  if (options.selectAll) {
    input.setSelectionRange(0, len)
  } else if (typeof options.selectWordAtOffset === "number") {
    const [s, e] = wordBoundsAt(input.value, options.selectWordAtOffset)
    input.setSelectionRange(s, e)
  } else if (typeof options.offset === "number") {
    const pos = Math.max(0, Math.min(len, options.offset))
    input.setSelectionRange(pos, pos)
  } else if (options.caretToEnd) {
    input.setSelectionRange(len, len)
  } else {
    input.setSelectionRange(0, 0)
  }
}

async function exitCaretMode(restoreFocus = true): Promise<void> {
  const active = caretCell.value ?? selectedCell.value
  caretCell.value = null
  if (restoreFocus && active) {
    await focusGridCellElement(active.row, active.col)
  }
}

function getSelectedText(): string {
  const range = selectionRange.value
  if (!range) return ""
  const lines: string[] = []
  for (let row = range.minRow; row <= range.maxRow; row += 1) {
    const cells = parsed.value.rows[row] ?? []
    const cols: string[] = []
    for (let col = range.minCol; col <= range.maxCol; col += 1) {
      cols.push(valueAt(cells, col))
    }
    lines.push(cols.join("\t"))
  }
  return lines.join("\n")
}

async function copySelection(): Promise<string> {
  const text = getSelectedText()
  if (!text) return ""
  try {
    if (
      typeof navigator !== "undefined" &&
      navigator.clipboard &&
      typeof navigator.clipboard.writeText === "function"
    ) {
      await navigator.clipboard.writeText(text)
    } else if (typeof document !== "undefined") {
      const textarea = document.createElement("textarea")
      textarea.value = text
      textarea.setAttribute("readonly", "")
      textarea.style.position = "fixed"
      textarea.style.opacity = "0"
      document.body.append(textarea)
      textarea.select()
      document.execCommand?.("copy")
      textarea.remove()
    }
  } catch {
    // Clipboard access may be denied in non-secure contexts; keep silent.
  }
  copied.value = true
  if (copyTimer !== undefined) clearTimeout(copyTimer)
  copyTimer = setTimeout(() => {
    copied.value = false
    copyTimer = undefined
  }, 1400)
  return text
}

function moveGridSelection(
  row: number,
  col: number,
  extendRange: boolean,
): void {
  const maxRow = parsed.value.rows.length - 1
  const maxCol = parsed.value.headers.length - 1
  if (maxRow < 0 || maxCol < 0) return
  const nextRow = Math.max(0, Math.min(maxRow, row))
  const nextCol = Math.max(0, Math.min(maxCol, col))
  if (extendRange) {
    selectionAnchor.value = selectionAnchor.value ?? selectedCell.value ?? { row: nextRow, col: nextCol }
  } else {
    selectionAnchor.value = { row: nextRow, col: nextCol }
  }
  caretCell.value = null
  selectedCell.value = { row: nextRow, col: nextCol }
  void revealAndFocusCell(nextRow, nextCol)
}

function onCellMousedown(row: number, col: number, event: MouseEvent): void {
  if (isCaretCell(row, col)) return
  const cellEl = event.currentTarget as HTMLElement | null
  pendingMouseDown = {
    row,
    col,
    x: event.clientX,
    y: event.clientY,
    wasSelected: isSelected(row, col) && !isCaretCell(row, col),
    offset: resolveClickOffset(cellEl, event.clientX, event.clientY),
  }
}

function onCellClick(row: number, col: number, event: MouseEvent): void {
  if (isCaretCell(row, col)) return
  const down = pendingMouseDown
  pendingMouseDown = null
  const dragged =
    down !== null &&
    down.row === row &&
    down.col === col &&
    Math.hypot(event.clientX - down.x, event.clientY - down.y) > 4
  const nativeSel = typeof window !== "undefined" ? window.getSelection?.()?.toString() ?? "" : ""
  if (dragged && nativeSel.length > 0) {
    // Keep the user's native text drag selection intact so Ctrl+C copies it.
    selectedCell.value = { row, col }
    selectionAnchor.value = { row, col }
    return
  }
  if (event.shiftKey && selectionAnchor.value) {
    caretCell.value = null
    selectedCell.value = { row, col }
    void focusGridCellElement(row, col)
    return
  }
  if (down && down.row === row && down.col === col && down.wasSelected) {
    const offset =
      down.offset ??
      resolveClickOffset(event.currentTarget as HTMLElement | null, event.clientX, event.clientY)
    void enterCaretMode(row, col, {
      offset,
      caretToEnd: offset === null,
    })
    return
  }
  selectCell(row, col)
  void focusGridCellElement(row, col)
}

function onCellDblClick(row: number, col: number, event: MouseEvent): void {
  if (isCaretCell(row, col)) return
  const offset = resolveClickOffset(
    event.currentTarget as HTMLElement | null,
    event.clientX,
    event.clientY,
  )
  void enterCaretMode(row, col, {
    selectWordAtOffset: offset,
    selectAll: offset === null,
  })
}

function onCellKeydown(row: number, col: number, event: KeyboardEvent): void {
  if (isCaretCell(row, col)) return
  const maxRow = parsed.value.rows.length - 1
  const maxCol = parsed.value.headers.length - 1
  if (maxRow < 0 || maxCol < 0) return
  const pageRows = Math.max(1, Math.floor(viewportHeight.value / rowHeight.value) - 1)
  const mod = event.ctrlKey || event.metaKey

  if (mod && event.key.toLowerCase() === "c") {
    const nativeSel = typeof window !== "undefined" ? window.getSelection?.()?.toString() ?? "" : ""
    if (!nativeSel) {
      event.preventDefault()
      void copySelection()
    }
    return
  }

  switch (event.key) {
    case "ArrowRight":
      event.preventDefault()
      moveGridSelection(row, col + 1, event.shiftKey)
      break
    case "ArrowLeft":
      event.preventDefault()
      moveGridSelection(row, col - 1, event.shiftKey)
      break
    case "ArrowDown":
      event.preventDefault()
      moveGridSelection(row + 1, col, event.shiftKey)
      break
    case "ArrowUp":
      event.preventDefault()
      moveGridSelection(row - 1, col, event.shiftKey)
      break
    case "Tab": {
      if (event.shiftKey) {
        if (row === 0 && col === 0) return
        event.preventDefault()
        if (col > 0) moveGridSelection(row, col - 1, false)
        else moveGridSelection(row - 1, maxCol, false)
      } else {
        if (row === maxRow && col === maxCol) return
        event.preventDefault()
        if (col < maxCol) moveGridSelection(row, col + 1, false)
        else moveGridSelection(row + 1, 0, false)
      }
      break
    }
    case "Home":
      event.preventDefault()
      moveGridSelection(mod ? 0 : row, 0, event.shiftKey)
      break
    case "End":
      event.preventDefault()
      moveGridSelection(mod ? maxRow : row, maxCol, event.shiftKey)
      break
    case "PageDown":
      event.preventDefault()
      moveGridSelection(row + pageRows, col, event.shiftKey)
      break
    case "PageUp":
      event.preventDefault()
      moveGridSelection(row - pageRows, col, event.shiftKey)
      break
    case "Enter":
    case "F2":
      event.preventDefault()
      void enterCaretMode(row, col, { caretToEnd: true })
      break
    case "Escape":
      selectionAnchor.value = { row, col }
      break
  }
}

function isTextareaOnEdgeLine(el: HTMLTextAreaElement, edge: "first" | "last"): boolean {
  const pos = el.selectionStart ?? 0
  if (edge === "first") return !el.value.slice(0, pos).includes("\n")
  return !el.value.slice(pos).includes("\n")
}

function onCellInputKeydown(row: number, col: number, event: KeyboardEvent): void {
  const maxRow = parsed.value.rows.length - 1
  const maxCol = parsed.value.headers.length - 1
  const target = event.target as HTMLInputElement | HTMLTextAreaElement | null
  const isTextarea = target instanceof HTMLTextAreaElement

  if (event.key === "Escape") {
    event.preventDefault()
    event.stopPropagation()
    void exitCaretMode(true)
    return
  }

  if (event.key === "Tab") {
    event.preventDefault()
    event.stopPropagation()
    if (event.shiftKey) {
      if (col > 0) moveGridSelection(row, col - 1, false)
      else if (row > 0) moveGridSelection(row - 1, maxCol, false)
      else void exitCaretMode(true)
    } else {
      if (col < maxCol) moveGridSelection(row, col + 1, false)
      else if (row < maxRow) moveGridSelection(row + 1, 0, false)
      else void exitCaretMode(true)
    }
    return
  }

  if (event.key === "ArrowUp" && (!isTextarea || isTextareaOnEdgeLine(target, "first"))) {
    event.preventDefault()
    event.stopPropagation()
    moveGridSelection(row - 1, col, false)
    return
  }

  if (event.key === "ArrowDown" && (!isTextarea || isTextareaOnEdgeLine(target, "last"))) {
    event.preventDefault()
    event.stopPropagation()
    moveGridSelection(row + 1, col, false)
    return
  }

  // Stop ArrowLeft/ArrowRight/Home/End/Ctrl+A/Ctrl+C from bubbling to the grid
  // handler so the browser moves the caret and scrolls clipped text natively.
  event.stopPropagation()
}

function onCellInputBlur(event: FocusEvent): void {
  const related = event.relatedTarget as Node | null
  const active = caretCell.value
  if (active && related && viewportRef.value) {
    const cell = viewportRef.value.querySelector?.(`[data-csv-cell="${active.row}:${active.col}"]`)
    if (cell?.contains(related)) return
  }
  caretCell.value = null
}

function onCellBarKeydown(event: KeyboardEvent): void {
  if (event.key === "Escape" && selectedCell.value) {
    event.preventDefault()
    void focusGridCellElement(selectedCell.value.row, selectedCell.value.col)
  }
}

function handleScroll(event: Event): void {
  const target = event.target as HTMLElement | null
  if (!target) return
  scrollTop.value = target.scrollTop ?? 0
  if (target.clientHeight > 0) viewportHeight.value = target.clientHeight
}

function measureViewport(): void {
  const element = viewportRef.value
  if (element && element.clientHeight > 0) {
    viewportHeight.value = element.clientHeight
  }
  if (element && element.clientWidth > 0) {
    viewportWidth.value = element.clientWidth
  }
}

async function revealCell(row: number, col: number): Promise<void> {
  const viewport = viewportRef.value
  if (!viewport) return
  const height = viewport.clientHeight || viewportHeight.value
  const top = row * rowHeight.value
  const currentTop = viewport.scrollTop ?? scrollTop.value
  if (top < currentTop || top + rowHeight.value > currentTop + height) {
    const next = Math.max(
      0,
      top - Math.floor(height / 2) + Math.floor(rowHeight.value / 2),
    )
    viewport.scrollTop = next
    scrollTop.value = next
  }
  await nextTick()
  const cell = viewport.querySelector?.(
    `[data-csv-cell="${row}:${col}"]`,
  ) as HTMLElement | null
  cell?.scrollIntoView?.({ block: "nearest", inline: "nearest" })
}

function activateResult(index: number): void {
  if (!searchResults.value.length) {
    selectedCell.value = null
    return
  }
  const total = searchResults.value.length
  const next = ((index % total) + total) % total
  const result = searchResults.value[next]
  if (!result) return
  const sameCell =
    activeResultIndex.value === next &&
    selectedCell.value?.row === result.row &&
    selectedCell.value?.col === result.col
  activeResultIndex.value = next
  if (sameCell) return
  selectedCell.value = { row: result.row, col: result.col }
  selectionAnchor.value = { row: result.row, col: result.col }
  caretCell.value = null
  void revealCell(result.row, result.col)
}

function clearSearch(): void {
  resetSearch()
}

function cancelPendingSearch(): void {
  if (searchTimer !== undefined) {
    clearTimeout(searchTimer)
    searchTimer = undefined
  }
  searchRequestId.value += 1
}

function onSearchInput(value: string): void {
  searchQuery.value = value
  cancelPendingSearch()
  if (!value.trim()) {
    clearSearch()
    return
  }
  searchStatus.value = "searching"
  searchTimer = setTimeout(() => {
    searchTimer = undefined
    void runSearch(value)
  }, Math.max(0, props.searchDebounce))
}

async function runSearch(rawQuery: string): Promise<void> {
  const query = rawQuery.trim()
  if (!query) {
    clearSearch()
    return
  }
  cancelPendingSearch()
  searchQuery.value = query
  const requestId = searchRequestId.value
  searchStatus.value = "searching"
  const results = await findCsvMatches(
    parsed.value.headers,
    parsed.value.rows,
    query,
    {
      shouldCancel: () => requestId !== searchRequestId.value,
    },
  )
  if (requestId !== searchRequestId.value) return
  searchResults.value = results
  activeResultIndex.value = 0
  searchStatus.value = "ready"
  activateResult(0)
}

function nextResult(): void {
  if (!searchResults.value.length) return
  activateResult(activeResultIndex.value + 1)
}

function previousResult(): void {
  if (!searchResults.value.length) return
  activateResult(activeResultIndex.value - 1)
}

function onSearchSubmit(value: string): void {
  void runSearch(value)
}

function onSearchKeydown(event: KeyboardEvent): void {
  if (event.key !== "Enter") return
  event.preventDefault()
  if (event.shiftKey && searchResults.value.length) {
    previousResult()
  } else if (searchResults.value.length) {
    nextResult()
  } else if (searchQuery.value.trim()) {
    void runSearch(searchQuery.value)
  }
}

function getState(): CsvViewerState {
  return {
    status: status.value,
    fileName: fileName.value,
    headers: [...parsed.value.headers],
    rows: parsed.value.rows.map((row) => [...row]),
    delimiter: parsed.value.delimiter,
    zoom: zoom.value,
    searchQuery: searchQuery.value,
    searchResults: searchResults.value.map((result) => ({ ...result })),
    activeResultIndex: activeResultIndex.value,
    error: errorState.value ? { ...errorState.value } : null,
  }
}

onMounted(() => {
  void nextTick(measureViewport)
  if (typeof ResizeObserver !== "undefined" && viewportRef.value) {
    resizeObserver = new ResizeObserver(measureViewport)
    resizeObserver.observe(viewportRef.value)
  }
})

onBeforeUnmount(() => {
  stopColumnResize()
  if (copyTimer !== undefined) {
    clearTimeout(copyTimer)
    copyTimer = undefined
  }
  activeFetchController?.abort()
  activeFetchController = null
  readRequestId += 1
  cancelPendingSearch()
  resizeObserver?.disconnect()
  resizeObserver = null
})

defineExpose({
  reload,
  retry: retryLastLoad,
  download,
  openFilePicker,
  runSearch,
  clearSearch,
  nextResult,
  previousResult,
  setZoom,
  zoomIn,
  zoomOut,
  selectCell,
  setColumnWidth,
  autoFitColumn,
  enterCaretMode,
  exitCaretMode,
  copySelection,
  getState,
})
</script>

<template>
  <div
    :class="rootClasses"
    :style="rootStyle"
    data-office-app="csv"
    :data-office-theme="themeCtx.resolvedTheme.value"
    :data-testid="'csv-viewer'"
    :data-status="status"
    :data-file-name="fileName ?? undefined"
    :data-row-count="parsed.rows.length"
    :data-column-count="parsed.columnCount"
  >
    <span
      class="office-csv-viewer__meta office-csv-viewer__meta--sr-only"
      role="status"
      aria-live="polite"
      data-testid="csv-meta"
    >{{ toolbarStatus }}</span>
    <OfficeRibbon
      variant="viewer"
      app-badge="CSV"
      :file-name="fileName ?? ''"
      :show-nav-toggle="false"
      :show-inspector-toggle="false"
    >
      <template #meta>
        <OfficeToolbar :wrap="false" class="office-csv-viewer__toolbar">
          <template #trailing>
            <OfficeToolbarGroup>
              <div
                class="office-zoom-control office-csv-viewer__zoom"
                role="group"
                :aria-label="m.common.zoom.level"
                data-testid="office-zoom-control"
              >
                <OfficeIconButton
                  :label="m.common.zoom.out"
                  size="icon-sm"
                  :disabled="zoom <= 75"
                  data-testid="office-zoom-out"
                  @click="zoomOut"
                >
                  <OfficeIcon name="circle-minus" :size="16" />
                </OfficeIconButton>
                <span class="office-zoom-control__select">
                  <OfficeSelect
                    :model-value="String(zoom)"
                    :options="zoomSelectOptions"
                    :aria-label="m.common.zoom.level"
                    size="sm"
                    align="end"
                    class="office-csv-viewer__zoom-select"
                    @update:model-value="setZoom(Number($event))"
                  />
                </span>
                <OfficeIconButton
                  :label="m.common.zoom.in"
                  size="icon-sm"
                  :disabled="zoom >= 200"
                  data-testid="office-zoom-in"
                  @click="zoomIn"
                >
                  <OfficeIcon name="circle-plus" :size="16" />
                </OfficeIconButton>
              </div>
            </OfficeToolbarGroup>
            <template v-if="props.search">
              <OfficeToolbarSeparator />
              <OfficePopover
                v-model:open="searchOpen"
                align="end"
                :side-offset="4"
                content-class="office-csv-viewer__search-popover"
                content-test-id="csv-search-popover"
              >
                <template #trigger>
                  <OfficeIconButton
                    :label="m.vueUi.csvViewer.searchLabel"
                    size="icon-sm"
                    :disabled="!canSearch"
                    data-testid="csv-search-trigger"
                  >
                    <OfficeIcon name="search" :size="16" />
                  </OfficeIconButton>
                </template>
                <div class="office-csv-viewer__search-form">
                  <input
                    class="office-csv-viewer__search-input"
                    type="text"
                    :placeholder="m.vueUi.csvViewer.searchPlaceholder"
                    :value="searchQuery"
                    data-testid="csv-search-input"
                    @input="onSearchInput(($event.target as HTMLInputElement).value)"
                    @keydown="onSearchKeydown"
                  >
                  <div class="office-csv-viewer__search-status-row">
                    <div class="office-csv-viewer__search-status">
                      <div class="office-csv-viewer__search-count">
                        <template v-if="searchResults.length">
                          <span class="office-csv-viewer__search-current">{{ activeResultIndex + 1 }}</span>{{ ` / ${searchResults.length}` }}
                        </template>
                        <template v-else>{{ searchResultLabel }}</template>
                      </div>
                      <div
                        v-if="activeSearchResult"
                        class="office-csv-viewer__search-address"
                      >{{ searchResultAddress }}</div>
                    </div>
                    <div class="office-csv-viewer__search-arrows">
                      <OfficeButton
                        variant="outline"
                        size="icon-sm"
                        :aria-label="m.vueUi.csvViewer.previousResult"
                        :disabled="searchStatus === 'searching' || searchResults.length === 0"
                        data-testid="csv-search-previous"
                        @click="previousResult"
                      >
                        <OfficeIcon name="chevron-left" :size="16" />
                      </OfficeButton>
                      <OfficeButton
                        variant="outline"
                        size="icon-sm"
                        :aria-label="m.vueUi.csvViewer.nextResult"
                        :disabled="searchStatus === 'searching' || searchResults.length === 0"
                        data-testid="csv-search-next"
                        @click="nextResult"
                      >
                        <OfficeIcon name="chevron-right" :size="16" />
                      </OfficeButton>
                    </div>
                  </div>
                  <div class="office-csv-viewer__search-clear-row">
                    <OfficeButton
                      variant="outline"
                      size="sm"
                      data-testid="csv-search-clear"
                      @click="clearSearch"
                    >{{ m.vueUi.csvViewer.clear }}</OfficeButton>
                  </div>
                </div>
              </OfficePopover>
            </template>
            <OfficeToolbarSeparator />
            <input
              ref="fileInputRef"
              type="file"
              accept=".csv,.tsv,text/csv,text/tab-separated-values"
              class="office-csv-viewer__file-input"
              :aria-label="m.vueUi.csvViewer.upload"
              data-testid="csv-file-input"
              @change="handleInputChange"
            >
            <OfficeDropdownMenu
              :items="actionItems"
              :disabled="isReading"
              :menu-label="m.vueUi.csvViewer.actions"
              align="end"
              content-class="office-csv-viewer__actions-menu"
              content-test-id="csv-actions-menu"
              @select="handleActionSelect"
            >
              <template #trigger>
                <OfficeIconButton
                  :label="m.vueUi.csvViewer.actions"
                  size="icon-sm"
                  :disabled="isReading"
                  data-testid="csv-actions-trigger"
                >
                  <OfficeIcon name="more-horizontal" :size="16" />
                </OfficeIconButton>
              </template>
            </OfficeDropdownMenu>
          </template>
        </OfficeToolbar>
      </template>
    </OfficeRibbon>

    <div class="office-csv-viewer__body" data-testid="csv-body">
      <div
        v-if="status === 'loading'"
        class="office-csv-viewer__loading"
        data-testid="csv-loading"
      >
        <OfficeIcon
          name="loader-circle"
          :size="16"
          class="office-csv-viewer__spinner"
          role="status"
          :aria-label="m.vueUi.csvViewer.loadingLabel"
        />
      </div>
      <div
        v-else-if="status === 'error'"
        class="office-csv-viewer__error"
        data-testid="csv-error"
      >
        <OfficeErrorState
          :description="errorMessage"
          :show-retry="Boolean(lastLoad)"
          @retry="retryLastLoad"
        />
      </div>
      <div
        v-else-if="status === 'empty'"
        class="office-csv-viewer__empty"
        data-testid="csv-empty"
      >
        <div class="office-csv-viewer__empty-card">
          <p class="office-csv-viewer__empty-title">{{ m.vueUi.csvViewer.emptyTitle }}</p>
          <p class="office-csv-viewer__empty-description">
            {{ m.vueUi.csvViewer.emptyDescriptionLead }}<code>data</code>{{ m.vueUi.csvViewer.emptyDescriptionTail }}
          </p>
          <OfficeButton
            variant="outline"
            size="sm"
            class="office-csv-viewer__empty-upload"
            data-testid="csv-empty-upload"
            @click="openFilePicker"
          >
            <OfficeIcon name="upload" :size="16" />
            {{ m.vueUi.csvViewer.upload }}
          </OfficeButton>
        </div>
      </div>
      <template v-else>
        <div
          v-if="selectedCell"
          class="office-csv-viewer__cell-bar"
          data-testid="csv-cell-bar"
        >
          <span
            class="office-csv-viewer__cell-bar-address"
            data-testid="csv-cell-bar-address"
            :title="selectedCellAddressLabel"
          >{{ selectedCellAddressLabel }}</span>
          <textarea
            v-if="selectedCellMultiline"
            class="office-csv-viewer__cell-bar-input office-csv-viewer__cell-bar-input--multiline"
            readonly
            rows="2"
            :value="selectedCellValue"
            :aria-label="selectedCellAddressLabel"
            data-testid="csv-cell-bar-input"
            @keydown="onCellBarKeydown"
          />
          <input
            v-else
            class="office-csv-viewer__cell-bar-input"
            type="text"
            readonly
            :value="selectedCellValue"
            :aria-label="selectedCellAddressLabel"
            data-testid="csv-cell-bar-input"
            @keydown="onCellBarKeydown"
          >
          <OfficeIconButton
            :label="isZhLocale ? '复制单元格内容' : 'Copy cell value'"
            size="icon-sm"
            class="office-csv-viewer__cell-bar-copy"
            data-testid="csv-cell-bar-copy"
            @click="copySelection"
          >
            <OfficeIcon :name="copied ? 'check' : 'copy'" :size="14" />
          </OfficeIconButton>
        </div>
        <div
          ref="viewportRef"
          class="office-csv-viewer__viewport"
          data-testid="csv-viewport"
          @scroll="handleScroll"
        >
          <table
            class="office-csv-viewer__table"
            role="grid"
            :aria-label="m.vueUi.csvViewer.label"
            :aria-rowcount="parsed.rows.length + 1"
            :aria-colcount="parsed.columnCount + 1"
            :aria-multiselectable="true"
            :aria-activedescendant="activeCellDomId"
            :style="tableStyle"
            data-testid="csv-grid"
          >
            <colgroup>
              <col :style="{ width: `${rowHeaderWidth}px` }">
              <col
                v-for="(width, index) in columnWidths"
                :key="index"
                :style="{ width: `${width}px` }"
              >
              <col
                v-if="fillerColumnWidth > 0"
                :style="{ width: `${fillerColumnWidth}px` }"
              >
            </colgroup>
            <thead>
              <tr
                role="row"
                :style="{ height: `${headerHeight}px` }"
              >
                <th
                  scope="col"
                  role="columnheader"
                  class="office-csv-viewer__row-header"
                  aria-hidden="true"
                />
                <th
                  v-for="(_, index) in parsed.headers"
                  :key="index"
                  scope="col"
                  role="columnheader"
                  class="office-csv-viewer__header-cell"
                  :title="columnTitle(index)"
                >
                  <span class="office-csv-viewer__header-label">{{ columnTitle(index) }}</span>
                  <span
                    class="office-csv-viewer__col-resizer"
                    :class="resizingColumn === index && 'office-csv-viewer__col-resizer--active'"
                    :data-csv-col-resizer="index"
                    role="separator"
                    aria-orientation="vertical"
                    :aria-label="resizerLabel(index)"
                    :title="resizerLabel(index)"
                    @pointerdown.stop.prevent="startColumnResize(index, $event)"
                    @mousedown.stop.prevent="startColumnResize(index, $event)"
                    @dblclick.stop.prevent="autoFitColumn(index)"
                  />
                </th>
                <th
                  v-if="fillerColumnWidth > 0"
                  scope="col"
                  role="columnheader"
                  class="office-csv-viewer__filler-cell"
                  aria-hidden="true"
                />
              </tr>
            </thead>
            <tbody>
              <tr
                v-if="visibleRange.padTop > 0"
                aria-hidden="true"
                class="office-csv-viewer__spacer"
              >
                <td :colspan="parsed.columnCount + (fillerColumnWidth > 0 ? 2 : 1)" :style="{ height: `${visibleRange.padTop}px` }" />
              </tr>
              <tr
                v-for="row in renderedRows"
                :key="row.index"
                role="row"
                :style="{ height: `${rowHeight}px` }"
                :data-csv-row="row.index"
              >
                <td
                  role="rowheader"
                  class="office-csv-viewer__row-header"
                >{{ row.index + 1 }}</td>
                <td
                  v-for="(_, columnIndex) in parsed.headers"
                  :id="cellDomId(row.index, columnIndex)"
                  :key="columnIndex"
                  role="gridcell"
                  class="office-csv-viewer__cell"
                  :class="[
                    isSelected(row.index, columnIndex) && 'office-csv-viewer__cell--selected',
                    isInSelectionRange(row.index, columnIndex) && !isSelected(row.index, columnIndex) && 'office-csv-viewer__cell--in-range',
                    isCaretCell(row.index, columnIndex) && 'office-csv-viewer__cell--caret',
                  ]"
                  :tabindex="isCaretCell(row.index, columnIndex) ? -1 : isTabStopCell(row.index, columnIndex) ? 0 : -1"
                  :data-csv-cell="`${row.index}:${columnIndex}`"
                  :data-csv-row="row.index"
                  :data-csv-col="columnIndex"
                  :aria-selected="isInSelectionRange(row.index, columnIndex)"
                  :title="valueAt(row.cells, columnIndex)"
                  @mousedown="onCellMousedown(row.index, columnIndex, $event)"
                  @click="onCellClick(row.index, columnIndex, $event)"
                  @dblclick="onCellDblClick(row.index, columnIndex, $event)"
                  @keydown="onCellKeydown(row.index, columnIndex, $event)"
                >
                  <template v-if="isCaretCell(row.index, columnIndex)">
                    <textarea
                      v-if="/[\r\n]/.test(valueAt(row.cells, columnIndex))"
                      :ref="bindCellInput"
                      class="office-csv-viewer__cell-input office-csv-viewer__cell-input--multiline"
                      readonly
                      :value="valueAt(row.cells, columnIndex)"
                      data-testid="csv-cell-text-input"
                      @keydown="onCellInputKeydown(row.index, columnIndex, $event)"
                      @blur="onCellInputBlur"
                    />
                    <input
                      v-else
                      :ref="bindCellInput"
                      class="office-csv-viewer__cell-input"
                      type="text"
                      readonly
                      :value="valueAt(row.cells, columnIndex)"
                      data-testid="csv-cell-text-input"
                      @keydown="onCellInputKeydown(row.index, columnIndex, $event)"
                      @blur="onCellInputBlur"
                    >
                  </template>
                  <template v-else>
                    <template
                      v-for="(segment, segmentIndex) in highlightSegments(
                        valueAt(row.cells, columnIndex),
                        searchQuery,
                      )"
                      :key="segmentIndex"
                    >
                      <mark
                        v-if="segment.match"
                        class="office-csv-viewer__match"
                      >{{ segment.text }}</mark>
                      <template v-else>{{ segment.text }}</template>
                    </template>
                  </template>
                </td>
                <td
                  v-if="fillerColumnWidth > 0"
                  class="office-csv-viewer__cell office-csv-viewer__filler-cell"
                  aria-hidden="true"
                />
              </tr>
              <tr
                v-if="visibleRange.padBottom > 0"
                aria-hidden="true"
                class="office-csv-viewer__spacer"
              >
                <td :colspan="parsed.columnCount + (fillerColumnWidth > 0 ? 2 : 1)" :style="{ height: `${visibleRange.padBottom}px` }" />
              </tr>
              <tr
                v-for="filler in fillerRowCount"
                :key="`filler-${filler}`"
                aria-hidden="true"
                class="office-csv-viewer__filler"
                :style="{ height: `${rowHeight}px` }"
              >
                <td class="office-csv-viewer__row-header" />
                <td
                  v-for="(_, columnIndex) in parsed.headers"
                  :key="columnIndex"
                  class="office-csv-viewer__cell"
                />
                <td
                  v-if="fillerColumnWidth > 0"
                  class="office-csv-viewer__cell office-csv-viewer__filler-cell"
                />
              </tr>
            </tbody>
          </table>
        </div>
      </template>
    </div>

    <OfficeStatusBar
      :left-items="statusLeftItems"
      :zoom="zoom"
      :min-zoom="75"
      :max-zoom="200"
      :zoom-step="25"
      :show-nav-toggle="false"
      :show-inspector-toggle="false"
      @update:zoom="setZoom($event)"
    />
  </div>
</template>
