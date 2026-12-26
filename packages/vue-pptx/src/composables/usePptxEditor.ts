import {
  computed,
  ref,
  shallowRef,
  triggerRef,
  type ComputedRef,
  type Ref,
  type ShallowRef,
} from "vue"
import {
  saveBytesToLocal,
  type OfficeExportBytesOptions,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
  type PptxObjectLocator,
} from "@arcships/office-interaction"
import {
  PptxOpLog,
  auditPptxDeckLayout,
  auditPptxSlideLayout,
  createBlankPptxDeck,
  createImageElement,
  createShapeElement,
  createTableElement,
  createTextboxElement,
  editorElementToObjectKey,
  exportPptxDeckBytes,
  findElementInDeck,
  loadPptxPresentation,
  pxToEmu,
  resolveEditorElementByLocator,
  runPptxTransaction,
  runSafeLayoutScript,
  type CreateBlankPptxDeckOptions,
  type CreateImageInput,
  type CreateShapeInput,
  type CreateTableInput,
  type CreateTextboxInput,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type LayoutScriptResult,
  type PptxBoxEmu,
  type PptxChartData,
  type PptxDeckLayoutAuditReport,
  type PptxElementStyle,
  type PptxExportMode,
  type PptxLayoutAuditOptions,
  type PptxLayoutIssue,
  type PptxShapePreset,
  type PptxSlideBackground,
  type PptxTableCell,
  type PptxTextParagraph,
  type PptxTransactionOp,
  type PptxTransactionResult,
  type RunPptxTransactionOptions,
} from "@arcships/pptx-core/editor"

export type PptxEditorSource = ArrayBuffer | Uint8Array | File | Blob

export interface UsePptxEditorOptions {
  /** Initial deck instance (takes precedence over `deckOptions`). */
  initialDeck?: EditablePptxDeck
  /** Options passed to `createBlankPptxDeck` when no `initialDeck` is provided. */
  deckOptions?: CreateBlankPptxDeckOptions
  /** Default suggested file name for `saveToLocal()`. */
  fileName?: string
  /** Automatically re-run layout audit after mutations. Defaults to `true`. */
  autoAudit?: boolean
  /** Default layout audit thresholds. */
  auditOptions?: PptxLayoutAuditOptions
  /** Initial zoom factor (`1` = 100%). Defaults to `0.75`. */
  initialZoom?: number
}

export interface PptxEditorLayoutScriptOutcome extends LayoutScriptResult {
  applied: boolean
  revision: number
}

export interface UsePptxEditorReturn {
  readonly deck: ShallowRef<EditablePptxDeck>
  readonly opLog: PptxOpLog
  readonly revision: Readonly<Ref<number>>
  readonly fileName: Ref<string>
  readonly isLoading: Readonly<Ref<boolean>>
  readonly error: Readonly<ShallowRef<Error | null>>

  readonly slides: ComputedRef<readonly EditablePptxSlide[]>
  readonly slideCount: ComputedRef<number>
  readonly activeSlideIndex: Ref<number>
  readonly activeSlide: ComputedRef<EditablePptxSlide | undefined>

  readonly selectedElementIds: Ref<string[]>
  readonly selectedElements: ComputedRef<EditablePptxElement[]>

  readonly zoom: Ref<number>
  readonly snapToGrid: Ref<boolean>
  readonly snapToGuides: Ref<boolean>
  readonly gridSizePx: Ref<number>

  readonly auditIssues: ShallowRef<PptxLayoutIssue[]>
  readonly activeSlideAuditIssues: ComputedRef<PptxLayoutIssue[]>
  readonly auditIssuesBySlideId: ComputedRef<Map<string, PptxLayoutIssue[]>>

  readonly canUndo: Readonly<Ref<boolean>>
  readonly canRedo: Readonly<Ref<boolean>>
  readonly isDirty: ComputedRef<boolean>
  readonly sourceFormat: ComputedRef<string>
  readonly defaultExportFormat: "pptx"
  readonly isConvertedFromLegacy: ComputedRef<boolean>

  // Loading
  loadBlank(options?: CreateBlankPptxDeckOptions, loadOptions?: { fileName?: string }): EditablePptxDeck
  loadFromSource(source: PptxEditorSource, options?: { fileName?: string }): Promise<EditablePptxDeck>

  // Navigation & selection
  setActiveSlide(index: number): void
  setActiveSlideById(slideId: string): boolean
  selectElements(ids: readonly string[], options?: { append?: boolean }): void
  toggleElementSelection(elementId: string): void
  clearSelection(): void
  selectByLocator(locator: PptxObjectLocator): boolean
  getElementObjectKey(slide: EditablePptxSlide, element: EditablePptxElement): string

  // Zoom & snapping
  setZoom(nextZoom: number): void

  // Slide mutations
  addSlide(options?: { index?: number; backgroundColor?: string; speakerNotes?: string }): PptxTransactionResult
  duplicateSlide(slideId?: string, insertIndex?: number): PptxTransactionResult | null
  deleteSlide(slideId?: string): PptxTransactionResult | null
  reorderSlides(fromIndex: number, toIndex: number): PptxTransactionResult
  setSlideBackground(background: PptxSlideBackground, slideId?: string): PptxTransactionResult | null
  setSpeakerNotes(notes: string, slideId?: string): PptxTransactionResult | null

  // Element mutations
  addTextbox(input?: Partial<CreateTextboxInput>, slideId?: string): PptxTransactionResult | null
  addShape(preset?: PptxShapePreset, input?: Partial<CreateShapeInput>, slideId?: string): PptxTransactionResult | null
  addTable(input?: Partial<CreateTableInput>, slideId?: string): PptxTransactionResult | null
  addImage(
    input: Partial<CreateImageInput> & { dataUrl?: string; bytes?: Uint8Array; mimeType?: string },
    slideId?: string,
  ): PptxTransactionResult | null
  updateElementGeometry(elementId: string, box: Partial<PptxBoxEmu>): PptxTransactionResult
  updateElementText(elementId: string, text?: string, paragraphs?: PptxTextParagraph[]): PptxTransactionResult
  updateElementStyle(elementId: string, style: Partial<PptxElementStyle>): PptxTransactionResult
  updateTableCell(
    elementId: string,
    row: number,
    col: number,
    text?: string,
    cell?: Partial<PptxTableCell>,
  ): PptxTransactionResult
  updateChartData(elementId: string, data: Partial<PptxChartData>): PptxTransactionResult
  deleteElements(elementIds?: readonly string[]): PptxTransactionResult | null
  duplicateElements(elementIds?: readonly string[], offsetEmu?: { dx: number; dy: number }): PptxTransactionResult | null
  reorderElementZ(
    elementId: string,
    action: "front" | "back" | "forward" | "backward" | number,
  ): PptxTransactionResult

  // Script & audit
  runLayoutScript(code: string, slideId?: string): PptxEditorLayoutScriptOutcome
  runAudit(slideId?: string): PptxDeckLayoutAuditReport
  applyAuditFix(issue: PptxLayoutIssue): PptxTransactionResult | null

  // Raw transaction & sync hooks (used by usePptxAgentSession)
  applyTransaction(
    ops: readonly PptxTransactionOp[],
    options?: Omit<RunPptxTransactionOptions, "opLog">,
  ): PptxTransactionResult
  syncAfterMutation(options?: { runAudit?: boolean }): void
  onMutation(listener: () => void): () => void

  // History
  undo(): boolean
  redo(): boolean

  // Persistence
  toBytes(options?: OfficeExportBytesOptions): Promise<Uint8Array>
  saveToLocal(options?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult>
}

const PPTX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

function createAbortError(): Error {
  if (typeof globalThis.DOMException === "function") {
    return new globalThis.DOMException("The export operation was aborted.", "AbortError")
  }
  const error = new Error("The export operation was aborted.")
  error.name = "AbortError"
  return error
}

function clampZoom(value: number): number {
  if (!Number.isFinite(value)) return 1
  return Math.max(0.25, Math.min(3, Math.round(value * 100) / 100))
}

function isFileLike(source: PptxEditorSource): source is File {
  return typeof source === "object" && source !== null && "arrayBuffer" in source && "name" in source
}

function isBlobLike(source: PptxEditorSource): source is Blob {
  return typeof source === "object" && source !== null && "arrayBuffer" in source
}

export function usePptxEditor(options: UsePptxEditorOptions = {}): UsePptxEditorReturn {
  const autoAudit = options.autoAudit !== false
  const auditOptions = options.auditOptions

  let opLog = new PptxOpLog()
  const initialDeck = options.initialDeck ?? createBlankPptxDeck(options.deckOptions)

  const deck = shallowRef<EditablePptxDeck>(initialDeck)
  const revision = ref(initialDeck.revision)
  const savedRevision = ref(
    initialDeck.hasSourceArchive && initialDeck.dirtySlideIds.size === 0 && !initialDeck.structureDirty
      ? initialDeck.revision
      : 0,
  )
  const fileName = ref(
    options.fileName?.trim() || `${initialDeck.title || "presentation"}.pptx`.replace(/\.pptx\.pptx$/iu, ".pptx"),
  )
  const isLoading = ref(false)
  const error = shallowRef<Error | null>(null)

  const activeSlideIndex = ref(0)
  const selectedElementIds = ref<string[]>([])
  const zoom = ref(clampZoom(options.initialZoom ?? 0.75))
  const snapToGrid = ref(true)
  const snapToGuides = ref(true)
  const gridSizePx = ref(8)

  const canUndo = ref(opLog.canUndo)
  const canRedo = ref(opLog.canRedo)
  const auditIssues = shallowRef<PptxLayoutIssue[]>([])

  const mutationListeners = new Set<() => void>()

  const slides = computed<readonly EditablePptxSlide[]>(() => {
    void revision.value
    return [...deck.value.slides]
  })
  const slideCount = computed(() => {
    void revision.value
    return deck.value.slides.length
  })
  const activeSlide = computed<EditablePptxSlide | undefined>(() => {
    void revision.value
    const list = deck.value.slides
    if (list.length === 0) return undefined
    const clamped = Math.max(0, Math.min(list.length - 1, activeSlideIndex.value))
    const current = list[clamped]
    return current ? { ...current, elements: [...current.elements] } : undefined
  })

  const selectedElements = computed<EditablePptxElement[]>(() => {
    const current = deck.value
    const out: EditablePptxElement[] = []
    for (const id of selectedElementIds.value) {
      const found = findElementInDeck(current, id)
      if (found) out.push(found.element)
    }
    return out
  })

  const activeSlideAuditIssues = computed<PptxLayoutIssue[]>(() => {
    const slide = activeSlide.value
    if (!slide) return []
    return auditIssues.value.filter((issue) => issue.slideId === slide.id)
  })

  const auditIssuesBySlideId = computed<Map<string, PptxLayoutIssue[]>>(() => {
    const map = new Map<string, PptxLayoutIssue[]>()
    for (const issue of auditIssues.value) {
      const list = map.get(issue.slideId)
      if (list) list.push(issue)
      else map.set(issue.slideId, [issue])
    }
    return map
  })

  const isDirty = computed(() => {
    const current = deck.value
    if (current.revision !== savedRevision.value) {
      if (current.hasSourceArchive) {
        return current.dirtySlideIds.size > 0 || current.dirtyElementIds.size > 0 || Boolean(current.structureDirty)
      }
      return true
    }
    return false
  })

  const sourceFormat = computed<string>(() => {
    void revision.value
    return deck.value.sourceFormat ?? "pptx"
  })

  const isConvertedFromLegacy = computed<boolean>(() => {
    void revision.value
    return Boolean(deck.value.isConvertedFromLegacy)
  })

  function emitMutation(): void {
    for (const listener of [...mutationListeners]) {
      listener()
    }
  }

  function runAuditInternal(slideId?: string): PptxDeckLayoutAuditReport {
    const current = deck.value
    if (slideId) {
      const idx = current.slides.findIndex((s) => s.id === slideId)
      if (idx < 0) {
        return { slideCount: current.slides.length, issueCount: 0, errorCount: 0, warningCount: 0, issues: [] }
      }
      const slideIssues = auditPptxSlideLayout(current.slides[idx]!, current, idx, auditOptions)
      const merged = [
        ...auditIssues.value.filter((item) => item.slideId !== slideId),
        ...slideIssues,
      ]
      auditIssues.value = merged
      return {
        slideCount: 1,
        issueCount: slideIssues.length,
        errorCount: slideIssues.filter((i) => i.severity === "error").length,
        warningCount: slideIssues.filter((i) => i.severity === "warning").length,
        issues: slideIssues,
      }
    }
    const report = auditPptxDeckLayout(current, auditOptions)
    auditIssues.value = report.issues
    return report
  }

  function pruneInvalidSelectionAndSlide(): void {
    const current = deck.value
    if (current.slides.length === 0) {
      activeSlideIndex.value = 0
      selectedElementIds.value = []
      return
    }
    if (activeSlideIndex.value >= current.slides.length) {
      activeSlideIndex.value = current.slides.length - 1
    } else if (activeSlideIndex.value < 0) {
      activeSlideIndex.value = 0
    }
    if (selectedElementIds.value.length > 0) {
      const kept = selectedElementIds.value.filter((id) => Boolean(findElementInDeck(current, id)))
      if (kept.length !== selectedElementIds.value.length) {
        selectedElementIds.value = kept
      }
    }
  }

  function syncAfterMutation(opts?: { runAudit?: boolean }): void {
    pruneInvalidSelectionAndSlide()
    revision.value = deck.value.revision
    canUndo.value = opLog.canUndo
    canRedo.value = opLog.canRedo
    triggerRef(deck)
    if (opts?.runAudit ?? autoAudit) {
      runAuditInternal()
    }
    emitMutation()
  }

  function replaceDeck(nextDeck: EditablePptxDeck, nextFileName?: string): EditablePptxDeck {
    opLog = new PptxOpLog()
    deck.value = nextDeck
    activeSlideIndex.value = 0
    selectedElementIds.value = []
    if (nextFileName) fileName.value = nextFileName
    savedRevision.value = nextDeck.hasSourceArchive ? nextDeck.revision : 0
    revision.value = nextDeck.revision
    canUndo.value = false
    canRedo.value = false
    error.value = null
    triggerRef(deck)
    if (autoAudit) runAuditInternal()
    else auditIssues.value = []
    emitMutation()
    return nextDeck
  }

  function loadBlank(
    deckOptions?: CreateBlankPptxDeckOptions,
    loadOptions?: { fileName?: string },
  ): EditablePptxDeck {
    const fresh = createBlankPptxDeck(deckOptions ?? options.deckOptions)
    const suggestedName = loadOptions?.fileName?.trim()
      || `${fresh.title || "presentation"}.pptx`.replace(/\.pptx\.pptx$/iu, ".pptx")
    return replaceDeck(fresh, suggestedName)
  }

  async function loadFromSource(
    source: PptxEditorSource,
    loadOptions?: { fileName?: string },
  ): Promise<EditablePptxDeck> {
    isLoading.value = true
    error.value = null
    try {
      let bytes: Uint8Array
      let derivedName = loadOptions?.fileName
      if (source instanceof Uint8Array) {
        bytes = source
      } else if (source instanceof ArrayBuffer) {
        bytes = new Uint8Array(source)
      } else if (isBlobLike(source)) {
        const buffer = await source.arrayBuffer()
        bytes = new Uint8Array(buffer)
        if (!derivedName && isFileLike(source) && source.name) {
          derivedName = source.name
        }
      } else {
        throw new TypeError("Unsupported PPTX editor source")
      }
      const loaded = await loadPptxPresentation(bytes, {
        ...(derivedName ? { fileName: derivedName } : {}),
        ...(isBlobLike(source) && source.type ? { contentType: source.type } : {}),
      })
      return replaceDeck(loaded.deck, derivedName || fileName.value)
    } catch (caught) {
      const err = caught instanceof Error ? caught : new Error(String(caught))
      error.value = err
      throw err
    } finally {
      isLoading.value = false
    }
  }

  function resolveTargetSlide(slideId?: string): EditablePptxSlide | undefined {
    if (slideId) return deck.value.slides.find((s) => s.id === slideId)
    const list = deck.value.slides
    if (list.length === 0) return undefined
    const clamped = Math.max(0, Math.min(list.length - 1, activeSlideIndex.value))
    return list[clamped]
  }

  function applyTransaction(
    ops: readonly PptxTransactionOp[],
    txnOptions?: Omit<RunPptxTransactionOptions, "opLog">,
  ): PptxTransactionResult {
    const result = runPptxTransaction(deck.value, ops, {
      ...txnOptions,
      opLog,
    })
    if (result.applied) {
      syncAfterMutation()
    }
    return result
  }

  function setActiveSlide(index: number): void {
    const max = Math.max(0, deck.value.slides.length - 1)
    const clamped = Math.max(0, Math.min(max, Math.trunc(index)))
    if (clamped !== activeSlideIndex.value) {
      activeSlideIndex.value = clamped
      selectedElementIds.value = []
    }
  }

  function setActiveSlideById(slideId: string): boolean {
    const idx = deck.value.slides.findIndex((s) => s.id === slideId)
    if (idx < 0) return false
    setActiveSlide(idx)
    return true
  }

  function selectElements(ids: readonly string[], selectOpts?: { append?: boolean }): void {
    const unique = new Set<string>(selectOpts?.append ? selectedElementIds.value : [])
    for (const id of ids) {
      if (findElementInDeck(deck.value, id)) unique.add(id)
    }
    selectedElementIds.value = Array.from(unique)
  }

  function toggleElementSelection(elementId: string): void {
    if (selectedElementIds.value.includes(elementId)) {
      selectedElementIds.value = selectedElementIds.value.filter((id) => id !== elementId)
    } else if (findElementInDeck(deck.value, elementId)) {
      selectedElementIds.value = [...selectedElementIds.value, elementId]
    }
  }

  function clearSelection(): void {
    selectedElementIds.value = []
  }

  function selectByLocator(locator: PptxObjectLocator): boolean {
    const resolved = resolveEditorElementByLocator(deck.value, locator)
    if (!resolved) return false
    activeSlideIndex.value = resolved.slideIndex
    selectedElementIds.value = resolved.element ? [resolved.element.id] : []
    return true
  }

  function getElementObjectKey(slide: EditablePptxSlide, element: EditablePptxElement): string {
    return editorElementToObjectKey(slide, element)
  }

  function setZoom(nextZoom: number): void {
    zoom.value = clampZoom(nextZoom)
  }

  // ── Slide mutations ────────────────────────────────────────────────────────
  function addSlide(addOpts?: { index?: number; backgroundColor?: string; speakerNotes?: string }): PptxTransactionResult {
    const targetIndex = addOpts?.index ?? activeSlideIndex.value + 1
    const res = applyTransaction(
      [{
        type: "add_slide",
        index: targetIndex,
        backgroundColor: addOpts?.backgroundColor,
        speakerNotes: addOpts?.speakerNotes,
      }],
      { author: "user", description: "Add slide" },
    )
    if (res.ok && res.createdIds[0]) {
      const idx = deck.value.slides.findIndex((s) => s.id === res.createdIds[0])
      if (idx >= 0) activeSlideIndex.value = idx
      selectedElementIds.value = []
    }
    return res
  }

  function duplicateSlide(slideId?: string, insertIndex?: number): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    const res = applyTransaction(
      [{ type: "duplicate_slide", slideId: slide.id, insertIndex }],
      { author: "user", description: "Duplicate slide" },
    )
    if (res.ok && res.createdIds[0]) {
      const idx = deck.value.slides.findIndex((s) => s.id === res.createdIds[0])
      if (idx >= 0) activeSlideIndex.value = idx
      selectedElementIds.value = []
    }
    return res
  }

  function deleteSlide(slideId?: string): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    const res = applyTransaction(
      [{ type: "delete_slide", slideId: slide.id }],
      { author: "user", description: "Delete slide" },
    )
    if (res.ok) {
      pruneInvalidSelectionAndSlide()
      selectedElementIds.value = []
    }
    return res
  }

  function reorderSlides(fromIndex: number, toIndex: number): PptxTransactionResult {
    const activeId = activeSlide.value?.id
    const res = applyTransaction(
      [{ type: "reorder_slides", fromIndex, toIndex }],
      { author: "user", description: `Reorder slide ${fromIndex + 1} to ${toIndex + 1}` },
    )
    if (res.ok && activeId) {
      const idx = deck.value.slides.findIndex((s) => s.id === activeId)
      if (idx >= 0) activeSlideIndex.value = idx
    }
    return res
  }

  function setSlideBackground(background: PptxSlideBackground, slideId?: string): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    return applyTransaction(
      [{ type: "set_slide_background", slideId: slide.id, background }],
      { author: "user", description: "Update slide background" },
    )
  }

  function setSpeakerNotes(notes: string, slideId?: string): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    return applyTransaction(
      [{ type: "set_speaker_notes", slideId: slide.id, notes }],
      { author: "user", description: "Update speaker notes" },
    )
  }

  // ── Element mutations ──────────────────────────────────────────────────────
  function addTextbox(input?: Partial<CreateTextboxInput>, slideId?: string): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    const offsetPx = (slide.elements.length % 6) * 20
    const el = createTextboxElement(slide, {
      text: "New text",
      box: {
        x: pxToEmu(96 + offsetPx),
        y: pxToEmu(120 + offsetPx),
        width: pxToEmu(320),
        height: pxToEmu(64),
      },
      fontSize: 20,
      color: deck.value.theme.colors.dark1,
      ...input,
    })
    const res = applyTransaction(
      [{ type: "add_element", slideId: slide.id, element: el }],
      { author: "user", description: "Add textbox" },
    )
    if (res.ok && res.createdIds[0]) selectedElementIds.value = [res.createdIds[0]]
    return res
  }

  function addShape(
    preset: PptxShapePreset = "rect",
    input?: Partial<CreateShapeInput>,
    slideId?: string,
  ): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    const offsetPx = (slide.elements.length % 6) * 20
    const isLine = preset === "line" || preset === "connector"
    const el = createShapeElement(slide, {
      preset,
      box: {
        x: pxToEmu(160 + offsetPx),
        y: pxToEmu(180 + offsetPx),
        width: pxToEmu(isLine ? 220 : 180),
        height: pxToEmu(isLine ? 24 : 120),
      },
      ...input,
    })
    const res = applyTransaction(
      [{ type: "add_element", slideId: slide.id, element: el }],
      { author: "user", description: `Add ${preset} shape` },
    )
    if (res.ok && res.createdIds[0]) selectedElementIds.value = [res.createdIds[0]]
    return res
  }

  function addTable(input?: Partial<CreateTableInput>, slideId?: string): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    const el = createTableElement(slide, {
      box: {
        x: pxToEmu(120),
        y: pxToEmu(180),
        width: pxToEmu(520),
        height: pxToEmu(200),
      },
      rows: [
        ["Header 1", "Header 2", "Header 3"],
        ["Cell A1", "Cell A2", "Cell A3"],
        ["Cell B1", "Cell B2", "Cell B3"],
      ],
      headerRow: true,
      ...input,
    })
    const res = applyTransaction(
      [{ type: "add_element", slideId: slide.id, element: el }],
      { author: "user", description: "Add table" },
    )
    if (res.ok && res.createdIds[0]) selectedElementIds.value = [res.createdIds[0]]
    return res
  }

  function addImage(
    input: Partial<CreateImageInput> & { dataUrl?: string; bytes?: Uint8Array; mimeType?: string },
    slideId?: string,
  ): PptxTransactionResult | null {
    const slide = resolveTargetSlide(slideId)
    if (!slide) return null
    const el = createImageElement(slide, {
      box: {
        x: pxToEmu(200),
        y: pxToEmu(140),
        width: pxToEmu(320),
        height: pxToEmu(220),
      },
      ...input,
    })
    const res = applyTransaction(
      [{ type: "add_element", slideId: slide.id, element: el }],
      { author: "user", description: "Add image" },
    )
    if (res.ok && res.createdIds[0]) selectedElementIds.value = [res.createdIds[0]]
    return res
  }

  function updateElementGeometry(elementId: string, box: Partial<PptxBoxEmu>): PptxTransactionResult {
    return applyTransaction(
      [{ type: "update_element_geometry", elementId, box }],
      { author: "user", description: "Move/resize element" },
    )
  }

  function updateElementText(
    elementId: string,
    text?: string,
    paragraphs?: PptxTextParagraph[],
  ): PptxTransactionResult {
    return applyTransaction(
      [{ type: "update_element_text", elementId, text, paragraphs }],
      { author: "user", description: "Edit text" },
    )
  }

  function updateElementStyle(elementId: string, style: Partial<PptxElementStyle>): PptxTransactionResult {
    return applyTransaction(
      [{ type: "update_element_style", elementId, style }],
      { author: "user", description: "Update style" },
    )
  }

  function updateTableCell(
    elementId: string,
    row: number,
    col: number,
    text?: string,
    cell?: Partial<PptxTableCell>,
  ): PptxTransactionResult {
    return applyTransaction(
      [{ type: "update_table_cell", elementId, row, col, text, cell }],
      { author: "user", description: "Edit table cell" },
    )
  }

  function updateChartData(elementId: string, data: Partial<PptxChartData>): PptxTransactionResult {
    return applyTransaction(
      [{ type: "update_chart_data", elementId, data }],
      { author: "user", description: "Update chart data" },
    )
  }

  function deleteElements(elementIds?: readonly string[]): PptxTransactionResult | null {
    const ids = elementIds ? [...elementIds] : [...selectedElementIds.value]
    if (ids.length === 0) return null
    const ops: PptxTransactionOp[] = ids.map((elementId) => ({ type: "delete_element", elementId }))
    const res = applyTransaction(ops, { author: "user", description: `Delete ${ids.length} element(s)` })
    if (res.ok) {
      selectedElementIds.value = selectedElementIds.value.filter((id) => !ids.includes(id))
    }
    return res
  }

  function duplicateElements(
    elementIds?: readonly string[],
    offsetEmu?: { dx: number; dy: number },
  ): PptxTransactionResult | null {
    const ids = elementIds ? [...elementIds] : [...selectedElementIds.value]
    if (ids.length === 0) return null
    const ops: PptxTransactionOp[] = ids.map((elementId) => ({ type: "duplicate_element", elementId, offsetEmu }))
    const res = applyTransaction(ops, { author: "user", description: `Duplicate ${ids.length} element(s)` })
    if (res.ok && res.createdIds.length > 0) {
      selectedElementIds.value = [...res.createdIds]
    }
    return res
  }

  function reorderElementZ(
    elementId: string,
    action: "front" | "back" | "forward" | "backward" | number,
  ): PptxTransactionResult {
    const op: PptxTransactionOp = typeof action === "number"
      ? { type: "reorder_element_z", elementId, toIndex: action }
      : { type: "reorder_element_z", elementId, action }
    return applyTransaction([op], { author: "user", description: "Reorder element layer" })
  }

  // ── Script & audit ─────────────────────────────────────────────────────────
  function runLayoutScript(code: string, slideId?: string): PptxEditorLayoutScriptOutcome {
    const slide = resolveTargetSlide(slideId)
    if (!slide) {
      return {
        ok: false,
        ops: [],
        errors: ["Target slide not found."],
        stepsUsed: 0,
        logs: [],
        applied: false,
        revision: deck.value.revision,
      }
    }
    const scriptResult = runSafeLayoutScript(code, slide, deck.value)
    if (!scriptResult.ok) {
      return {
        ...scriptResult,
        applied: false,
        revision: deck.value.revision,
      }
    }
    if (scriptResult.ops.length === 0) {
      return {
        ...scriptResult,
        applied: false,
        revision: deck.value.revision,
      }
    }
    const res = applyTransaction(scriptResult.ops, {
      author: "user",
      description: `run_layout_script(${scriptResult.ops.length} ops)`,
    })
    return {
      ...scriptResult,
      ok: scriptResult.ok && res.ok,
      errors: [...scriptResult.errors, ...res.errors],
      applied: res.applied,
      revision: res.revision,
    }
  }

  function runAudit(slideId?: string): PptxDeckLayoutAuditReport {
    return runAuditInternal(slideId)
  }

  function applyAuditFix(issue: PptxLayoutIssue): PptxTransactionResult | null {
    if (!issue.elementId || !issue.suggestedBox) return null
    return applyTransaction(
      [{ type: "update_element_geometry", elementId: issue.elementId, box: issue.suggestedBox }],
      { author: "user", description: `Fix ${issue.code}` },
    )
  }

  // ── History ────────────────────────────────────────────────────────────────
  function undo(): boolean {
    const changed = opLog.undo(deck.value)
    if (changed) syncAfterMutation()
    return changed
  }

  function redo(): boolean {
    const changed = opLog.redo(deck.value)
    if (changed) syncAfterMutation()
    return changed
  }

  function onMutation(listener: () => void): () => void {
    mutationListeners.add(listener)
    return () => {
      mutationListeners.delete(listener)
    }
  }

  // ── Persistence ────────────────────────────────────────────────────────────
  async function toBytes(exportOptions: OfficeExportBytesOptions = {}): Promise<Uint8Array> {
    if (exportOptions.signal?.aborted) {
      throw createAbortError()
    }
    const requested = exportOptions.mode
    const mode: PptxExportMode = requested === "rewrite" ? "rewrite" : "preserve"
    return exportPptxDeckBytes(deck.value, { mode })
  }

  async function saveToLocal(saveOptions: OfficeSaveLocalOptions = {}): Promise<OfficeSaveLocalResult> {
    const bytes = await toBytes({ mode: saveOptions.mode, signal: saveOptions.signal })
    const result = await saveBytesToLocal(bytes, {
      ...saveOptions,
      fileName: saveOptions.fileName ?? fileName.value,
      mimeType: saveOptions.mimeType ?? PPTX_MIME_TYPE,
    })
    savedRevision.value = deck.value.revision
    return result
  }

  if (autoAudit) {
    runAuditInternal()
  }

  return {
    deck,
    get opLog() {
      return opLog
    },
    revision,
    fileName,
    isLoading,
    error,
    slides,
    slideCount,
    activeSlideIndex,
    activeSlide,
    selectedElementIds,
    selectedElements,
    zoom,
    snapToGrid,
    snapToGuides,
    gridSizePx,
    auditIssues,
    activeSlideAuditIssues,
    auditIssuesBySlideId,
    canUndo,
    canRedo,
    isDirty,
    sourceFormat,
    defaultExportFormat: "pptx" as const,
    isConvertedFromLegacy,
    loadBlank,
    loadFromSource,
    setActiveSlide,
    setActiveSlideById,
    selectElements,
    toggleElementSelection,
    clearSelection,
    selectByLocator,
    getElementObjectKey,
    setZoom,
    addSlide,
    duplicateSlide,
    deleteSlide,
    reorderSlides,
    setSlideBackground,
    setSpeakerNotes,
    addTextbox,
    addShape,
    addTable,
    addImage,
    updateElementGeometry,
    updateElementText,
    updateElementStyle,
    updateTableCell,
    updateChartData,
    deleteElements,
    duplicateElements,
    reorderElementZ,
    runLayoutScript,
    runAudit,
    applyAuditFix,
    applyTransaction,
    syncAfterMutation,
    onMutation,
    undo,
    redo,
    toBytes,
    saveToLocal,
  }
}
