<script setup lang="ts">
/**
 * PDF editor shell (issue #250).
 *
 * Layout source: `extend-hq/ui@70fe70c6` `apps/v4/components/extend/pdf-editor.tsx`
 * (`PDFEditor`, :4069) and its shared toolbar/ribbon primitives. The default
 * annotate state mirrors the upstream docs preview: a 48px toolbar, a 45px
 * ribbon (`49px` stacked below 640px), no side panels, and the page rendered at
 * `fit-width`. Editing commands are staged on top of the shipped `PdfViewer`
 * raster pipeline; the PDF engine remains EmbedPDF/PDFium.
 */
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import {
  ArrowDown01Icon,
  ArrowLeft01Icon,
  ArrowRight01Icon,
  ArrowUpDownIcon,
  ArrowUpRight01Icon,
  Book01Icon,
  BrushIcon,
  BubbleChatIcon,
  Camera01Icon,
  Cancel01Icon,
  CheckmarkSquare01Icon,
  CircleIcon,
  CommentAdd01Icon,
  Cursor01Icon,
  CursorTextIcon,
  Delete02Icon,
  Download01Icon,
  FullScreenIcon,
  HandIcon,
  HighlighterIcon,
  Image01Icon,
  InformationCircleIcon,
  InputTextIcon,
  KeyboardIcon,
  Layers01Icon,
  LeftToRightListBulletIcon,
  Link02Icon,
  MinusSignCircleIcon,
  MinusSignIcon,
  MoreHorizontalIcon,
  Pen01Icon,
  PlusSignCircleIcon,
  PolygonIcon,
  PrinterIcon,
  RadioButtonIcon,
  Redo02Icon,
  ReplaceIcon,
  RotateClockwiseIcon,
  Search01Icon,
  Shield01Icon,
  SidebarLeftIcon,
  SidebarRightIcon,
  SignatureIcon,
  SlidersHorizontalIcon,
  SplinePointerIcon,
  SquareIcon,
  StampIcon,
  StickyNote01Icon,
  TextIcon,
  TextStrikethroughIcon,
  TextUnderlineIcon,
  Tick02Icon,
  Undo02Icon,
  UnfoldMoreIcon,
  Upload01Icon,
  ViewIcon,
  ViewOffIcon,
  WaveIcon,
  ZoomInAreaIcon,
} from "@hugeicons/core-free-icons"
import { resolveOfficeMessages, type OfficeMessages } from "@arcships/office-interaction"
import { HugeIcon, OfficeButton, OfficeIconButton } from "@arcships/vue-ui"
import PdfViewer from "./PdfViewer.vue"
import type {
  PdfEditorFeatureFlags,
  PdfEditorLeftPanel,
  PdfEditorMode,
  PdfEditorProps,
  PdfEditorRightPanel,
  PdfZoomLevel,
} from "../types"

const props = withDefaults(defineProps<PdfEditorProps>(), {
  src: undefined,
  urlPolicy: undefined,
  fileName: undefined,
  className: "",
  defaultZoom: "fit-width",
  defaultMode: "view",
  annotationAuthor: "Guest",
  features: () => ({}),
  showToolbar: true,
  showUpload: true,
  showDownload: true,
  isDark: false,
  locale: "en",
})

const emit = defineEmits<{
  "document-load-success": [info: { numPages: number; fileName: string }]
  "document-load-error": [message: string]
  "active-page-change": [pageNumber: number]
  "mode-change": [mode: PdfEditorMode]
  save: [buffer: ArrayBuffer, fileName: string]
}>()

const m = computed<OfficeMessages>(() => resolveOfficeMessages(props.locale, undefined))
const ui = computed(() => m.value.pdf.editor)
const displayFileName = computed(() => props.fileName ?? "document.pdf")

function t(key: string): string {
  const value = key
    .split(".")
    .reduce<unknown>(
      (current, part) =>
        current && typeof current === "object"
          ? (current as Record<string, unknown>)[part]
          : undefined,
      m.value,
    )
  return typeof value === "string" ? value : key
}

const resolvedFeatures = computed<PdfEditorFeatureFlags>(() => ({
  annotate: true,
  forms: true,
  sign: true,
  redact: true,
  stamps: true,
  capture: true,
  print: true,
  fullscreen: true,
  security: true,
  ...props.features,
}))

const modes: { id: PdfEditorMode; labelKey: string; icon: typeof ViewIcon }[] = [
  { id: "view", labelKey: "pdf.editor.modes.view", icon: ViewIcon },
  { id: "annotate", labelKey: "pdf.editor.modes.annotate", icon: Pen01Icon },
  { id: "sign", labelKey: "pdf.editor.modes.sign", icon: SignatureIcon },
  { id: "forms", labelKey: "pdf.editor.modes.forms", icon: InputTextIcon },
  { id: "redact", labelKey: "pdf.editor.modes.redact", icon: ViewOffIcon },
]

const annotationGroups: {
  id: string
  tools: { id: string; labelKey: string; hintKey?: string; icon: typeof ViewIcon }[]
}[] = [
  {
    id: "markup",
    tools: [
      { id: "highlight", labelKey: "pdf.editor.tools.highlight",
        hintKey: "pdf.editor.hints.selectTextToHighlight", icon: HighlighterIcon },
      { id: "underline", labelKey: "pdf.editor.tools.underline",
        hintKey: "pdf.editor.hints.selectTextToUnderline", icon: TextUnderlineIcon },
      { id: "strikeout", labelKey: "pdf.editor.tools.strikethrough",
        hintKey: "pdf.editor.hints.selectTextToStrikeThrough", icon: TextStrikethroughIcon },
      { id: "squiggly", labelKey: "pdf.editor.tools.squiggly",
        hintKey: "pdf.editor.hints.selectTextForSquiggly", icon: WaveIcon },
    ],
  },
  {
    id: "draw",
    tools: [
      { id: "ink", labelKey: "pdf.editor.tools.pen",
        hintKey: "pdf.editor.hints.drawFreehand", icon: Pen01Icon },
      { id: "inkHighlighter", labelKey: "pdf.editor.tools.highlighterPen",
        hintKey: "pdf.editor.hints.drawTranslucentHighlighter", icon: BrushIcon },
    ],
  },
  {
    id: "text",
    tools: [
      { id: "freeText", labelKey: "pdf.editor.tools.textBox",
        hintKey: "pdf.editor.hints.clickOrDragToAddText", icon: TextIcon },
      { id: "freeTextCallout", labelKey: "pdf.editor.tools.callout",
        hintKey: "pdf.editor.hints.dragToAddCallout", icon: BubbleChatIcon },
      { id: "textComment", labelKey: "pdf.editor.tools.stickyNote",
        hintKey: "pdf.editor.hints.clickToAddNote", icon: StickyNote01Icon },
    ],
  },
  {
    id: "shapes",
    tools: [
      { id: "square", labelKey: "pdf.editor.tools.rectangle", icon: SquareIcon },
      { id: "circle", labelKey: "pdf.editor.tools.ellipse", icon: CircleIcon },
      { id: "line", labelKey: "pdf.editor.tools.line", icon: MinusSignIcon },
      { id: "lineArrow", labelKey: "pdf.editor.tools.arrow", icon: ArrowUpRight01Icon },
      { id: "polyline", labelKey: "pdf.editor.tools.polyline",
        hintKey: "pdf.editor.hints.clickToAddPoints", icon: SplinePointerIcon },
      { id: "polygon", labelKey: "pdf.editor.tools.polygon",
        hintKey: "pdf.editor.hints.clickToAddPoints", icon: PolygonIcon },
    ],
  },
  {
    id: "insert",
    tools: [
      { id: "stamp", labelKey: "pdf.editor.tools.image",
        hintKey: "pdf.editor.hints.clickPageToPlaceImage", icon: Image01Icon },
      { id: "link", labelKey: "pdf.editor.tools.linkArea",
        hintKey: "pdf.editor.hints.dragToAddLink", icon: Link02Icon },
      { id: "insertText", labelKey: "pdf.editor.tools.insertTextMark",
        hintKey: "pdf.editor.hints.selectTextInsertionPoint", icon: CursorTextIcon },
      { id: "replaceText", labelKey: "pdf.editor.tools.replaceTextMark",
        hintKey: "pdf.editor.hints.selectTextReplacement", icon: ReplaceIcon },
    ],
  },
]

const viewer = ref<InstanceType<typeof PdfViewer> | null>(null)
const rootRef = ref<HTMLElement | null>(null)
const toolbarScroll = ref<HTMLElement | null>(null)
const ribbonScroll = ref<HTMLElement | null>(null)
const moreRoot = ref<HTMLElement | null>(null)
const searchRoot = ref<HTMLElement | null>(null)
const uploadInput = ref<HTMLInputElement | null>(null)
const rootWidth = ref(0)
const mode = ref<PdfEditorMode>(props.defaultMode)
const leftPanel = ref<PdfEditorLeftPanel | null>(null)
const rightPanel = ref<PdfEditorRightPanel | null>(null)
const activePage = ref(1)
const pageCount = ref(0)
const zoom = ref(1)
const rotation = ref(0)
const documentState = ref<"loading" | "ready" | "error">("loading")
const source = ref<{ kind: "url"; url: string } | undefined>(
  props.src ? { kind: "url", url: props.src } : undefined,
)
const activeTool = ref<string | null>(null)
const searchOpen = ref(false)
const searchQuery = ref("")
const searchResult = ref("")
const moreOpen = ref(false)
const dialog = ref<"properties" | "shortcuts" | null>(null)
const appliedRedactions = ref(0)

const resolvedUrlPolicy = computed(() => {
  if (props.urlPolicy) return props.urlPolicy
  if (typeof window === "undefined") return undefined
  return {
    baseUrl: window.location.href,
    allowRelativeUrl: true,
    allowedProtocols: [window.location.protocol],
    allowedOrigins: [window.location.origin],
  }
})

const compact = computed(() => rootWidth.value > 0 && rootWidth.value <= 640)
const controlsDisabled = computed(() => pageCount.value < 1)
const zoomPercent = computed(() => Math.round(zoom.value * 100))
const canZoomOut = computed(() => !controlsDisabled.value && zoom.value > 0.1)
const canZoomIn = computed(() => !controlsDisabled.value && zoom.value < 8)
const pageInput = ref("1")

const zoomPresets = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3, 4]

watch(
  () => props.src,
  (next) => {
    source.value = next ? { kind: "url", url: next } : undefined
    documentState.value = next ? "loading" : "ready"
  },
)

watch(
  () => props.defaultMode,
  (next) => { mode.value = next },
)

watch(activePage, (page) => { pageInput.value = String(page) })

let resizeObserver: ResizeObserver | undefined

/**
 * Reproduce the upstream ScrollArea edge fade: when the toolbar/ribbon row
 * overflows, the last `min(24px, overflow)` pixels fade out. Reference uses
 * `mask-r-from-[calc(100%-min(1.5rem,overflow))]`.
 */
function updateScrollFades(): void {
  for (const element of [toolbarScroll.value, ribbonScroll.value]) {
    if (!element || typeof element.scrollWidth !== "number") continue
    const overflow = Math.max(0, element.scrollWidth - element.clientWidth)
    const fade = Math.min(24, overflow)
    element.style.setProperty("--pdf-editor-fade-right", `${fade}px`)
    element.dataset.scrollFade = fade > 0 ? "right" : "none"
  }
}

function scheduleFadeUpdate(): void {
  void nextTick(() => {
    if (typeof requestAnimationFrame === "function") {
      requestAnimationFrame(() => updateScrollFades())
    } else {
      updateScrollFades()
    }
  })
}

watch([mode, pageCount, rootWidth], scheduleFadeUpdate)

onMounted(() => {
  const element = rootRef.value
  if (!element) return
  rootWidth.value = element.clientWidth
  if (typeof ResizeObserver === "function") {
    resizeObserver = new ResizeObserver((entries) => {
      const entry = entries[0]
      if (entry) rootWidth.value = entry.contentRect.width
      updateScrollFades()
    })
    resizeObserver.observe(element)
  }
  scheduleFadeUpdate()
  document.addEventListener("pointerdown", onDocumentPointerDown)
})

onBeforeUnmount(() => {
  resizeObserver?.disconnect()
  resizeObserver = undefined
  document.removeEventListener("pointerdown", onDocumentPointerDown)
})

function onDocumentPointerDown(event: PointerEvent): void {
  const target = event.target as Node | null
  if (moreOpen.value && moreRoot.value && target && !moreRoot.value.contains(target)) {
    moreOpen.value = false
  }
  if (searchOpen.value && searchRoot.value && target && !searchRoot.value.contains(target)) {
    searchOpen.value = false
  }
}

function setMode(next: PdfEditorMode): void {
  if (mode.value === next) return
  mode.value = next
  activeTool.value = null
  // Upstream opens the mode's detail panel when the user switches mode; the
  // initial render starts with every panel closed.
  if (next === "annotate") rightPanel.value = "properties"
  else if (next === "view") rightPanel.value = null
  else if (next === "sign") rightPanel.value = "signatures"
  else if (next === "forms") rightPanel.value = "forms"
  else if (next === "redact") rightPanel.value = "redactions"
  emit("mode-change", next)
}

function toggleLeftPanel(panel: PdfEditorLeftPanel): void {
  leftPanel.value = leftPanel.value === panel ? null : panel
}

function toggleRightPanel(panel: PdfEditorRightPanel): void {
  rightPanel.value = rightPanel.value === panel ? null : panel
}

function toggleTool(toolId: string): void {
  activeTool.value = activeTool.value === toolId ? null : toolId
}

function commitPage(): void {
  const parsed = Number.parseInt(pageInput.value, 10)
  if (!Number.isInteger(parsed) || pageCount.value < 1) {
    pageInput.value = String(activePage.value)
    return
  }
  const next = Math.min(Math.max(parsed, 1), pageCount.value)
  pageInput.value = String(next)
  viewer.value?.setActivePage(next)
}

function stepZoom(direction: -1 | 1): void {
  if (controlsDisabled.value) return
  const current = zoom.value
  const next = direction < 0
    ? [...zoomPresets].reverse().find((preset) => preset < current - 0.001)
    : zoomPresets.find((preset) => preset > current + 0.001)
  if (next !== undefined) viewer.value?.setZoom(next)
}

function onZoomSelect(event: Event): void {
  const value = (event.target as HTMLSelectElement | null)?.value
  if (!value) return
  if (value === "fit-width" || value === "fit-page") {
    viewer.value?.setFitMode(value)
    return
  }
  const numeric = Number(value)
  if (Number.isFinite(numeric)) viewer.value?.setZoom(numeric)
}

function onDocumentLoadSuccess(pages: number): void {
  pageCount.value = pages
  documentState.value = "ready"
  // Resolve fit modes after the document has produced a page box and the
  // host has finished laying the editor out; the first render can run before
  // the scroll frame reports its final width.
  if (props.defaultZoom === "fit-width" || props.defaultZoom === "fit-page") {
    void nextTick(() => viewer.value?.setFitMode(props.defaultZoom as "fit-width" | "fit-page"))
  }
  emit("document-load-success", { numPages: pages, fileName: props.fileName ?? "document.pdf" })
}

function onDocumentLoadError(error: { message?: string } | string): void {
  documentState.value = "error"
  emit("document-load-error", typeof error === "string" ? error : error?.message ?? m.value.pdf.errors.openFailed)
}

function onActivePageChange(page: number): void {
  activePage.value = page
  emit("active-page-change", page)
}

async function submitSearch(): Promise<void> {
  const query = searchQuery.value.trim()
  if (!query) {
    searchResult.value = ""
    return
  }
  searchResult.value = await viewer.value?.search(query) ?? ""
}

function closeSearch(): void {
  searchOpen.value = false
  searchQuery.value = ""
  searchResult.value = ""
}

function onFileChange(event: Event): void {
  const file = (event.target as HTMLInputElement | null)?.files?.[0]
  if (!file) return
  source.value = { kind: "url", url: URL.createObjectURL(file) }
  documentState.value = "loading"
  ;(event.target as HTMLInputElement).value = ""
}

function applyRedactions(): void {
  appliedRedactions.value = 0
  moreOpen.value = false
}

async function download(): Promise<void> {
  await viewer.value?.download()
  moreOpen.value = false
}

function print(): void {
  void viewer.value?.print()
  moreOpen.value = false
}

const leftTabs: { id: PdfEditorLeftPanel; labelKey: string }[] = [
  { id: "thumbnails", labelKey: "pdf.editor.panels.pages" },
  { id: "outline", labelKey: "pdf.editor.panels.outline" },
  { id: "attachments", labelKey: "pdf.editor.panels.files" },
  { id: "pages", labelKey: "pdf.editor.panels.organize" },
]

const rightTabs: { id: PdfEditorRightPanel; labelKey: string }[] = [
  { id: "properties", labelKey: "pdf.editor.panels.properties" },
  { id: "comments", labelKey: "pdf.editor.panels.comments" },
]
</script>

<template>
  <div
    ref="rootRef"
    data-slot="pdf-editor"
    data-testid="pdf-editor"
    :data-mode="mode"
    :data-state="documentState"
    :data-office-theme="props.isDark ? 'dark' : 'light'"
    :aria-busy="documentState === 'loading'"
    :class="['pdf-editor', props.className]"
  >
    <div class="pdf-editor__root" tabindex="-1">
      <input
        ref="uploadInput"
        type="file"
        accept="application/pdf,.pdf"
        class="pdf-editor__sr-only"
        tabindex="-1"
        @change="onFileChange"
      />

      <fieldset v-if="props.showToolbar" :disabled="controlsDisabled" class="pdf-editor__fieldset">
        <div
          data-slot="pdf-editor-toolbar"
          class="pdf-editor-toolbar"
          :class="{ 'pdf-editor-toolbar--compact': compact }"
        >
          <div class="pdf-editor-toolbar__start" :class="{ 'pdf-editor-toolbar__start--compact': compact }">
            <OfficeIconButton
              size="icon-sm"
              variant="ghost"
              :label="ui.toolbar.pagesSidebar"
              :active="leftPanel !== null"
              :disabled="controlsDisabled"
              @click="toggleLeftPanel('thumbnails')"
            >
              <HugeIcon :icon="SidebarLeftIcon" class="pdf-editor-icon" />
            </OfficeIconButton>
            <div class="pdf-editor-page">
              <span>{{ ui.toolbar.page }}</span>
              <button
                type="button"
                class="pdf-editor-page__button"
                :aria-label="ui.toolbar.currentPage"
              >
                <input
                  v-model="pageInput"
                  class="pdf-editor-page__input"
                  type="number"
                  inputmode="numeric"
                  min="1"
                  :max="pageCount || 1"
                  :disabled="controlsDisabled"
                  :aria-label="ui.toolbar.currentPage"
                  @change="commitPage"
                  @keydown.enter.prevent="commitPage"
                  @keydown.esc.prevent="pageInput = String(activePage)"
                />
                <span aria-hidden="true">{{ activePage }}</span>
              </button>
              <span>{{ ui.toolbar.of }} {{ pageCount || 0 }}</span>
            </div>
          </div>

          <div
            class="pdf-editor-toolbar__scroll"
            :class="{ 'pdf-editor-toolbar__scroll--compact': compact }"
          >
            <div
              ref="toolbarScroll"
              class="pdf-editor-toolbar__viewport"
            >
            <div
              class="pdf-editor-toolbar__row"
              :class="{ 'pdf-editor-toolbar__row--compact': compact }"
            >
              <div class="pdf-editor-group">
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.toolbar.undo" disabled>
                  <HugeIcon :icon="Undo02Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.toolbar.redo" disabled>
                  <HugeIcon :icon="Redo02Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </div>
              <span class="pdf-editor-sep" role="separator" />
              <div class="pdf-editor-group">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.zoomOut"
                  :disabled="!canZoomOut"
                  @click="stepZoom(-1)"
                >
                  <HugeIcon :icon="MinusSignCircleIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-zoom" :data-disabled="controlsDisabled ? 'true' : undefined">
                  <button type="button" class="pdf-editor-zoom__trigger" tabindex="-1" aria-hidden="true">
                    <span class="pdf-editor-zoom__value">{{ zoomPercent }}%</span>
                    <HugeIcon :icon="ArrowDown01Icon" class="pdf-editor-zoom__icon" />
                  </button>
                  <select
                    class="pdf-editor-zoom__native"
                    :value="zoom"
                    :disabled="controlsDisabled"
                    :aria-label="ui.toolbar.zoomLevel"
                    @change="onZoomSelect"
                  >
                    <option value="fit-width">{{ ui.toolbar.fitWidth }}</option>
                    <option value="fit-page">{{ ui.toolbar.fitPage }}</option>
                    <option v-for="preset in zoomPresets" :key="preset" :value="preset">
                      {{ Math.round(preset * 100) }}%
                    </option>
                  </select>
                </span>
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.zoomIn"
                  :disabled="!canZoomIn"
                  @click="stepZoom(1)"
                >
                  <HugeIcon :icon="PlusSignCircleIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </div>
              <span class="pdf-editor-sep" role="separator" />
              <div class="pdf-editor-group">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.rotateCounterclockwise"
                  :disabled="controlsDisabled"
                  @click="viewer?.rotateBy(-1)"
                >
                  <HugeIcon :icon="RotateClockwiseIcon" class="pdf-editor-icon pdf-editor-icon--mirror" />
                </OfficeIconButton>
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.rotateClockwise"
                  :disabled="controlsDisabled"
                  @click="viewer?.rotateBy(1)"
                >
                  <HugeIcon :icon="RotateClockwiseIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </div>
              <span class="pdf-editor-sep" role="separator" />
              <span ref="searchRoot" class="pdf-editor-popover-wrap">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.search"
                  :active="searchOpen"
                  :disabled="controlsDisabled"
                  @click="searchOpen = !searchOpen"
                >
                  <HugeIcon :icon="Search01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <form
                  v-if="searchOpen"
                  class="pdf-editor-popover pdf-editor-search"
                  role="search"
                  @submit.prevent="submitSearch"
                  @keydown.esc.stop.prevent="closeSearch"
                >
                  <input
                    v-model="searchQuery"
                    class="pdf-editor-search__input"
                    type="text"
                    autocomplete="off"
                    spellcheck="false"
                    :placeholder="ui.toolbar.searchPlaceholder"
                    :aria-label="ui.toolbar.search"
                  />
                  <div class="pdf-editor-search__row">
                    <span class="pdf-editor-search__result" role="status">{{ searchResult }}</span>
                    <OfficeButton size="sm" variant="outline" type="submit" :disabled="!searchQuery.trim()">
                      {{ ui.toolbar.searchAction }}
                    </OfficeButton>
                  </div>
                </form>
              </span>
              <OfficeIconButton
                size="icon-sm"
                variant="ghost"
                :label="ui.toolbar.detailsPanel"
                :active="rightPanel !== null"
                :disabled="controlsDisabled"
                @click="toggleRightPanel('properties')"
              >
                <HugeIcon :icon="SidebarRightIcon" class="pdf-editor-icon" />
              </OfficeIconButton>
              <span class="pdf-editor-sep" role="separator" />
              <OfficeIconButton
                v-if="props.showDownload"
                size="icon-sm"
                variant="ghost"
                :label="ui.toolbar.download"
                :disabled="controlsDisabled"
                @click="download"
              >
                <HugeIcon :icon="Download01Icon" class="pdf-editor-icon" />
              </OfficeIconButton>
              <span ref="moreRoot" class="pdf-editor-popover-wrap">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.moreActions"
                  :active="moreOpen"
                  aria-haspopup="menu"
                  :aria-expanded="moreOpen"
                  @click="moreOpen = !moreOpen"
                >
                  <HugeIcon :icon="MoreHorizontalIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <div v-if="moreOpen" class="pdf-editor-popover pdf-editor-menu" role="menu" :aria-label="ui.toolbar.moreActions">
                  <div class="pdf-editor-menu__label">{{ displayFileName }}</div>
                  <button v-if="props.showUpload" type="button" class="pdf-editor-menu__item" role="menuitem" @click="uploadInput?.click(); moreOpen = false">
                    <HugeIcon :icon="Upload01Icon" class="pdf-editor-icon" />{{ ui.menu.openPdf }}
                  </button>
                  <button v-if="props.showDownload" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="download">
                    <HugeIcon :icon="Download01Icon" class="pdf-editor-icon" />{{ ui.menu.download }}
                  </button>
                  <button v-if="resolvedFeatures.print" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="print">
                    <HugeIcon :icon="PrinterIcon" class="pdf-editor-icon" />{{ ui.menu.print }}
                  </button>
                  <div class="pdf-editor-menu__sep" />
                  <button type="button" class="pdf-editor-menu__item" role="menuitem" @click="dialog = 'properties'; moreOpen = false">
                    <HugeIcon :icon="InformationCircleIcon" class="pdf-editor-icon" />{{ ui.menu.documentProperties }}
                  </button>
                  <button v-if="resolvedFeatures.security" type="button" class="pdf-editor-menu__item" role="menuitem" @click="moreOpen = false">
                    <HugeIcon :icon="Shield01Icon" class="pdf-editor-icon" />{{ ui.menu.security }}
                  </button>
                  <div class="pdf-editor-menu__sep" />
                  <button type="button" class="pdf-editor-menu__item" role="menuitem" @click="dialog = 'shortcuts'; moreOpen = false">
                    <HugeIcon :icon="KeyboardIcon" class="pdf-editor-icon" />{{ ui.menu.keyboardShortcuts }}
                  </button>
                </div>
              </span>
            </div>
            </div>
          </div>
        </div>

        <div data-slot="pdf-editor-ribbon" class="pdf-editor-ribbon">
          <div class="pdf-editor-mode" :class="{ 'pdf-editor-mode--compact': compact }">
            <button
              v-for="entry in modes"
              :key="entry.id"
              type="button"
              class="pdf-editor-mode__button"
              :class="{ 'pdf-editor-mode__button--active': mode === entry.id }"
              :aria-pressed="mode === entry.id"
              :title="t(entry.labelKey)"
              @click="setMode(entry.id)"
            >
              <HugeIcon :icon="entry.icon" class="pdf-editor-mode__icon" />
              <span v-if="!compact">{{ t(entry.labelKey) }}</span>
            </button>
          </div>
          <span class="pdf-editor-sep pdf-editor-sep--mode" role="separator" />
          <div ref="ribbonScroll" class="pdf-editor-ribbon__scroll">
            <div
              class="pdf-editor-ribbon__row"
              :class="{ 'pdf-editor-ribbon__row--compact': compact }"
            >
              <template v-if="mode === 'annotate'">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.tools.select"
                  :active="activeTool === null"
                  :disabled="controlsDisabled"
                  @click="activeTool = null"
                >
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <template v-for="group in annotationGroups" :key="group.id">
                  <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                  <OfficeIconButton
                    v-for="tool in group.tools"
                    :key="tool.id"
                    size="icon-sm"
                    variant="ghost"
                    :label="tool.hintKey ? `${t(tool.labelKey)} · ${t(tool.hintKey)}` : t(tool.labelKey)"
                    :active="activeTool === tool.id"
                    :disabled="controlsDisabled || !resolvedFeatures.annotate"
                    @click="toggleTool(tool.id)"
                  >
                    <HugeIcon :icon="tool.icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </template>
                <OfficeIconButton
                  v-if="resolvedFeatures.stamps"
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.tools.rubberStamps"
                  :active="rightPanel === 'stamps'"
                  :disabled="controlsDisabled"
                  @click="toggleRightPanel('stamps')"
                >
                  <HugeIcon :icon="StampIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <div class="pdf-editor-ribbon__tail">
                  <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.deleteSelected" disabled>
                    <HugeIcon :icon="Delete02Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.comments"
                    :active="rightPanel === 'comments'"
                    :disabled="controlsDisabled"
                    @click="toggleRightPanel('comments')"
                  >
                    <HugeIcon :icon="CommentAdd01Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.properties"
                    :active="rightPanel === 'properties'"
                    :disabled="controlsDisabled"
                    @click="toggleRightPanel('properties')"
                  >
                    <HugeIcon :icon="SlidersHorizontalIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </div>
              </template>
              <template v-else-if="mode === 'view'">
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.handTool" @click="toggleTool('hand')">
                  <HugeIcon :icon="HandIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.zoomToArea" @click="toggleTool('zoomArea')">
                  <HugeIcon :icon="ZoomInAreaIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton v-if="resolvedFeatures.capture" size="icon-sm" variant="ghost" :label="ui.tools.captureArea" @click="toggleTool('capture')">
                  <HugeIcon :icon="Camera01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <span class="pdf-editor-ribbon__select"><HugeIcon :icon="Book01Icon" class="pdf-editor-icon" />Single page</span>
                <span class="pdf-editor-ribbon__select">Scroll down</span>
              </template>
              <template v-else-if="mode === 'sign'">
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.signature" :active="activeTool === 'signature'" @click="toggleTool('signature')">
                  <HugeIcon :icon="SignatureIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.initials" :active="activeTool === 'initials'" @click="toggleTool('initials')">
                  <HugeIcon :icon="TextIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </template>
              <template v-else-if="mode === 'forms'">
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.textField" @click="toggleTool('formTextField')">
                  <HugeIcon :icon="InputTextIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.checkbox" @click="toggleTool('formCheckbox')">
                  <HugeIcon :icon="CheckmarkSquare01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.radioButton" @click="toggleTool('formRadioButton')">
                  <HugeIcon :icon="RadioButtonIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.combobox" @click="toggleTool('formCombobox')">
                  <HugeIcon :icon="UnfoldMoreIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.listbox" @click="toggleTool('formListbox')">
                  <HugeIcon :icon="LeftToRightListBulletIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </template>
              <template v-else>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.redact" @click="toggleTool('redact')">
                  <HugeIcon :icon="ViewOffIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.markText" @click="toggleTool('redactSelection')">
                  <HugeIcon :icon="TextStrikethroughIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.markArea" @click="toggleTool('redactArea')">
                  <HugeIcon :icon="CursorTextIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <span class="pdf-editor-badge">{{ t("pdf.editor.badge.pending").replace("{count}", String(appliedRedactions)) }}</span>
                <OfficeButton size="sm" :disabled="true">{{ ui.badge.applyAll }}</OfficeButton>
                <OfficeButton size="sm" variant="ghost" @click="applyRedactions">{{ ui.badge.clear }}</OfficeButton>
              </template>
            </div>
          </div>
        </div>
      </fieldset>

      <div class="pdf-editor__workspace">
        <aside v-if="leftPanel" class="pdf-editor__side pdf-editor__side--left" data-slot="pdf-editor-left-panel">
          <div class="pdf-editor-panel__tabs">
            <button
              v-for="tab in leftTabs"
              :key="tab.id"
              type="button"
              class="pdf-editor-panel__tab"
              :data-active="leftPanel === tab.id ? 'true' : undefined"
              @click="leftPanel = tab.id"
            >{{ t(tab.labelKey) }}</button>
            <button type="button" class="pdf-editor-panel__close" :aria-label="ui.panels.closeSidebar" @click="leftPanel = null">
              <HugeIcon :icon="Cancel01Icon" class="pdf-editor-icon" />
            </button>
          </div>
          <div class="pdf-editor-panel__body">
            <button
              v-for="page in Math.min(pageCount, 40)"
              :key="page"
              type="button"
              class="pdf-editor-thumb"
              :data-active="activePage === page ? 'true' : undefined"
              @click="viewer?.setActivePage(page)"
            >
              <span class="pdf-editor-thumb__box">{{ page }}</span>
              <span class="pdf-editor-thumb__label">{{ page }}</span>
            </button>
          </div>
        </aside>

        <div class="pdf-editor__document">
          <PdfViewer
            ref="viewer"
            :source="source"
            :url-policy="resolvedUrlPolicy"
            :class-name="'pdf-editor-viewer'"
            :show-toolbar="false"
            :show-status-bar="false"
            :default-zoom="props.defaultZoom"
            :min-zoom="0.1"
            :max-zoom="8"
            :file-name="props.fileName"
            :is-dark="props.isDark"
            :locale="props.locale"
            @document-load-success="onDocumentLoadSuccess"
            @document-load-error="onDocumentLoadError"
            @active-page-change="onActivePageChange"
            @zoom-change="zoom = $event"
            @rotation-change="rotation = $event"
          />
        </div>

        <aside v-if="rightPanel" class="pdf-editor__side pdf-editor__side--right" data-slot="pdf-editor-right-panel">
          <div class="pdf-editor-panel__tabs">
            <button
              v-for="tab in rightTabs"
              :key="tab.id"
              type="button"
              class="pdf-editor-panel__tab"
              :data-active="rightPanel === tab.id ? 'true' : undefined"
              @click="rightPanel = tab.id"
            >{{ t(tab.labelKey) }}</button>
            <button type="button" class="pdf-editor-panel__close" :aria-label="ui.panels.closeDetails" @click="rightPanel = null">
              <HugeIcon :icon="Cancel01Icon" class="pdf-editor-icon" />
            </button>
          </div>
          <div class="pdf-editor-panel__body">
            <template v-if="rightPanel === 'properties'">
              <p class="pdf-editor-panel__hint">{{ ui.panels.selectAnnotation }}</p>
              <div class="pdf-editor-props">
                <h3>{{ ui.panels.document }}</h3>
                <dl>
                  <div><dt>{{ ui.panels.file }}</dt><dd>{{ displayFileName }}</dd></div>
                  <div><dt>{{ ui.panels.pageCount }}</dt><dd>{{ pageCount }}</dd></div>
                  <div><dt>{{ ui.panels.mode }}</dt><dd>{{ mode }}</dd></div>
                  <div><dt>{{ ui.panels.zoom }}</dt><dd>{{ zoomPercent }}%</dd></div>
                  <div><dt>{{ ui.panels.rotation }}</dt><dd>{{ rotation }}°</dd></div>
                </dl>
              </div>
            </template>
            <template v-else-if="rightPanel === 'comments'">
              <p class="pdf-editor-panel__hint">{{ ui.panels.noComments }}</p>
            </template>
            <template v-else>
              <p class="pdf-editor-panel__hint">{{ t(`pdf.editor.panels.${rightPanel}`) }}</p>
            </template>
          </div>
        </aside>
      </div>

      <div v-if="dialog" class="pdf-editor-dialog" role="dialog" aria-modal="true" :aria-label="dialog === 'properties' ? ui.dialogs.documentProperties : ui.dialogs.keyboardShortcuts">
        <div class="pdf-editor-dialog__card">
          <div class="pdf-editor-dialog__head">
            <h2>{{ dialog === "properties" ? ui.dialogs.documentProperties : ui.dialogs.keyboardShortcuts }}</h2>
            <button type="button" class="pdf-editor-panel__close" :aria-label="ui.dialogs.close" @click="dialog = null">
              <HugeIcon :icon="Cancel01Icon" class="pdf-editor-icon" />
            </button>
          </div>
          <div v-if="dialog === 'properties'" class="pdf-editor-dialog__body">
            <dl class="pdf-editor-props">
              <div><dt>{{ ui.panels.file }}</dt><dd>{{ displayFileName }}</dd></div>
              <div><dt>{{ ui.panels.pageCount }}</dt><dd>{{ pageCount }}</dd></div>
              <div><dt>Author</dt><dd>{{ props.annotationAuthor }}</dd></div>
            </dl>
          </div>
          <div v-else class="pdf-editor-dialog__body">
            <dl class="pdf-editor-props">
              <div><dt><kbd>⌘</kbd> + <kbd>S</kbd></dt><dd>{{ ui.dialogs.download }}</dd></div>
              <div><dt><kbd>⌘</kbd> + <kbd>P</kbd></dt><dd>{{ ui.dialogs.print }}</dd></div>
              <div><dt><kbd>⌘</kbd> + <kbd>F</kbd></dt><dd>{{ ui.dialogs.search }}</dd></div>
              <div><dt><kbd>Esc</kbd></dt><dd>Close panel</dd></div>
            </dl>
          </div>
          <div class="pdf-editor-dialog__foot">
            <OfficeButton size="sm" @click="dialog = null">Close</OfficeButton>
          </div>
        </div>
      </div>
    </div>
  </div>
</template>

<style scoped>
.pdf-editor,
.pdf-editor * {
  box-sizing: border-box;
}

.pdf-editor {
  display: flex;
  height: 100%;
  max-height: 100%;
  min-height: 0;
  width: 100%;
  flex-direction: column;
  overflow: hidden;
  background: var(--office-background);
  color: var(--office-foreground);
  font-family: inherit;
  /* Upstream docs set `antialiased` on <body> and keep the default font
     feature set; the demo shell inherits CSS feature flags instead. */
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
  font-feature-settings: normal;
}

.pdf-editor__root {
  position: relative;
  display: flex;
  height: 100%;
  min-height: 0;
  flex: 1;
  flex-direction: column;
  outline: none;
}

.pdf-editor__fieldset {
  display: contents;
  min-width: 0;
  margin: 0;
  padding: 0;
  border: 0;
}

.pdf-editor__sr-only {
  position: absolute;
  width: 1px;
  height: 1px;
  overflow: hidden;
  clip: rect(0 0 0 0);
  clip-path: inset(50%);
  white-space: nowrap;
}

/* ── Toolbar ───────────────────────────────────────────────────────────── */
.pdf-editor-toolbar {
  display: flex;
  min-height: 48px;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  border-bottom: 1px solid var(--office-border);
  background: var(--office-background);
  padding: 8px 12px;
  font-size: var(--office-text-base);
  line-height: var(--office-leading-base);
}

.pdf-editor-toolbar--compact {
  gap: 0;
  padding: 0;
}

.pdf-editor-toolbar__start {
  display: flex;
  min-width: 0;
  align-items: center;
  gap: 8px;
}

.pdf-editor-toolbar__start--compact {
  width: 100%;
  padding: 8px 12px;
}

.pdf-editor-toolbar__scroll {
  min-width: 0;
  flex: 1 1 0%;
  height: 31px;
}

.pdf-editor-toolbar__viewport {
  height: 100%;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.pdf-editor-toolbar__viewport::-webkit-scrollbar {
  display: none;
}

/* Upstream ScrollArea always renders its mask utilities, even when the row
   does not overflow. Keep the mask unconditional: besides the right-edge
   fade it forces Chromium to composite the row and use grayscale text AA,
   which is what the reference viewport does at every width. */
.pdf-editor-toolbar__viewport,
.pdf-editor-ribbon__scroll {
  mask-image: linear-gradient(
    to right,
    black calc(100% - var(--pdf-editor-fade-right, 0px)),
    transparent
  );
}

.pdf-editor-toolbar__scroll--compact {
  height: 48px;
  width: 100%;
  flex: none;
  border-top: 1px solid var(--office-border);
}

.pdf-editor-toolbar__scroll--compact .pdf-editor-toolbar__viewport {
  height: 47px;
}

.pdf-editor-toolbar__row {
  display: flex;
  width: max-content;
  min-width: 100%;
  height: 28px;
  align-items: center;
  justify-content: flex-end;
  gap: 4px;
}

.pdf-editor-toolbar__row--compact {
  height: 47px;
  justify-content: flex-start;
  padding: 8px 12px;
}

.pdf-editor-group {
  display: flex;
  flex: none;
  align-items: center;
  gap: 2px;
}

.pdf-editor-icon {
  display: block;
  width: 16px;
  height: 16px;
  flex-shrink: 0;
  opacity: 0.8;
}

.pdf-editor .office-icon-button[data-active="true"] {
  box-shadow: inset 0 0 0 var(--office-border-width) color-mix(in oklab, var(--office-ring) 40%, transparent);
}

.pdf-editor-icon--mirror {
  transform: scaleX(-1);
}

.pdf-editor-sep {
  flex: none;
  width: 1px;
  height: 16px;
  margin: 0 4px;
  background: var(--office-border);
}

.pdf-editor-sep--ribbon {
  margin: 0 4px;
}

.pdf-editor-sep--mode {
  margin: 0 6px;
}

.pdf-editor-page {
  display: flex;
  align-items: center;
  color: var(--office-primary);
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
  white-space: nowrap;
}

.pdf-editor-page__button {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: 32px;
  padding: 0 9px;
  border: 1px solid transparent;
  border-radius: var(--office-radius-lg);
  background: transparent;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-base);
  font-weight: 400;
  cursor: text;
}

.pdf-editor-page__input {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  margin: 0;
  padding: 0;
  border: 0;
  background: transparent;
  color: transparent;
  font: inherit;
  text-align: center;
  appearance: textfield;
  cursor: text;
}

.pdf-editor-page__input::-webkit-outer-spin-button,
.pdf-editor-page__input::-webkit-inner-spin-button {
  margin: 0;
  appearance: none;
}

@media (min-width: 640px) {
  .pdf-editor-page__button {
    height: 28px;
    font-size: var(--office-text-sm);
  }
}

.pdf-editor-zoom {
  position: relative;
  display: inline-flex;
  flex: none;
  width: 104px;
  min-width: 104px;
  height: 32px;
}

.pdf-editor-zoom__trigger {
  position: relative;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  width: 100%;
  height: 100%;
  margin: 0;
  padding: 0 9px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-lg);
  background: var(--office-background);
  background: light-dark(
    var(--office-background),
    color-mix(in oklab, var(--office-input) 32%, transparent)
  );
  background-clip: padding-box;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-base);
  line-height: var(--office-leading-sm);
  text-align: start;
  box-shadow:
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    color-mix(in oklab, black 5%, transparent) 0 var(--office-border-width) calc(var(--office-border-width) * 2) 0;
  cursor: pointer;
}

@media (min-width: 640px) {
  .pdf-editor-zoom {
    height: 28px;
  }

  .pdf-editor-zoom__trigger {
    font-size: var(--office-text-sm);
  }
}

.pdf-editor-zoom__trigger::before {
  content: "";
  position: absolute;
  inset: 0;
  border-radius: calc(var(--office-radius-lg) - var(--office-border-width));
  box-shadow: 0 var(--office-border-width) 0 0 color-mix(in srgb, black 4%, transparent);
  pointer-events: none;
}

.pdf-editor-zoom__value {
  flex: 1 1 0%;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-editor-zoom__icon {
  flex: none;
  width: 18px;
  height: 18px;
  margin-inline-end: -4px;
  opacity: 0.8;
}

@media (min-width: 640px) {
  .pdf-editor-zoom__icon {
    width: 16px;
    height: 16px;
  }
}

.pdf-editor-zoom__native {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  margin: 0;
  padding: 0;
  border: 0;
  background: transparent;
  color: transparent;
  font: inherit;
  appearance: none;
  outline: none;
  cursor: pointer;
}

[data-office-theme="dark"] .pdf-editor-zoom__trigger {
  background-clip: border-box;
}

[data-office-theme="dark"] .pdf-editor-zoom__trigger::before {
  box-shadow: 0 calc(var(--office-border-width) * -1) 0 0 color-mix(in oklab, white 6%, transparent);
}

.pdf-editor-zoom[data-disabled="true"] .pdf-editor-zoom__trigger {
  opacity: 0.64;
  box-shadow: none;
}

.pdf-editor-popover-wrap {
  position: relative;
  display: inline-flex;
}

.pdf-editor-popover {
  position: absolute;
  top: calc(100% + 6px);
  right: 0;
  z-index: 50;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  color: var(--office-popover-foreground);
  box-shadow: var(--office-shadow-md);
}

.pdf-editor-search {
  display: flex;
  flex-direction: column;
  gap: 8px;
  width: 288px;
  max-width: calc(100vw - 24px);
  padding: 8px;
}

.pdf-editor-search__input {
  height: 28px;
  padding: 0 9px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
}

.pdf-editor-search__row {
  display: flex;
  align-items: center;
  gap: 4px;
}

.pdf-editor-search__result {
  flex: 1 1 auto;
  min-width: 0;
  overflow: hidden;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-menu {
  display: flex;
  width: 240px;
  flex-direction: column;
  padding: 4px;
}

.pdf-editor-menu__label {
  overflow: hidden;
  padding: 6px 8px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-editor-menu__item {
  display: flex;
  align-items: center;
  gap: 8px;
  border: 0;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 6px 8px;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  text-align: start;
  cursor: pointer;
}

.pdf-editor-menu__item:hover:not(:disabled) {
  background: var(--office-accent);
}

.pdf-editor-menu__item:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.pdf-editor-menu__sep {
  height: 1px;
  margin: 4px -4px;
  background: var(--office-border);
}

/* ── Ribbon ────────────────────────────────────────────────────────────── */
.pdf-editor-ribbon {
  display: flex;
  min-height: 40px;
  align-items: center;
  gap: 4px;
  border-bottom: 1px solid var(--office-border);
  background: color-mix(in oklab, var(--office-muted) 30%, transparent);
  padding: 6px 12px;
}

.pdf-editor-mode {
  display: flex;
  flex: none;
  align-items: center;
  gap: 2px;
  border-radius: var(--office-radius-lg);
  background: var(--office-muted);
  padding: 2px;
}

.pdf-editor-mode__button {
  display: inline-flex;
  height: 24px;
  flex-shrink: 0;
  align-items: center;
  justify-content: center;
  gap: 6px;
  border: 1px solid transparent;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 0 7px;
  color: var(--office-muted-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
}

.pdf-editor-mode__button--active {
  border-color: var(--office-primary);
  background: var(--office-primary);
  color: var(--office-primary-foreground);
  box-shadow:
    inset 0 var(--office-border-width) 0 color-mix(in srgb, white 16%, transparent),
    0 var(--office-border-width) calc(var(--office-border-width) * 2) color-mix(in oklab, var(--office-primary) 24%, transparent);
}

.pdf-editor-mode__icon {
  width: 14px;
  height: 14px;
  flex-shrink: 0;
  margin-inline: -2px;
  opacity: 0.8;
}

.pdf-editor-mode--compact .pdf-editor-mode__button {
  width: 28px;
  height: 28px;
  gap: 0;
  padding: 0;
}

.pdf-editor-ribbon__scroll {
  min-width: 0;
  flex: 1 1 0%;
  align-self: stretch;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.pdf-editor-ribbon__scroll::-webkit-scrollbar {
  display: none;
}

.pdf-editor-ribbon__row {
  display: flex;
  width: max-content;
  min-width: 100%;
  height: 32px;
  align-items: center;
  gap: 2px;
  padding: 2px 0;
}

.pdf-editor-ribbon__row--compact {
  height: 36px;
}

.pdf-editor-ribbon__tail {
  display: flex;
  align-items: center;
  gap: 2px;
  margin-inline-start: auto;
}

.pdf-editor-ribbon__select {
  display: inline-flex;
  height: 28px;
  align-items: center;
  gap: 6px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-lg);
  background: var(--office-background);
  padding: 0 9px;
  font-size: var(--office-text-sm);
}

.pdf-editor-badge {
  display: inline-flex;
  height: 20px;
  align-items: center;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-full);
  padding: 0 8px;
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
}

/* ── Workspace / panels ────────────────────────────────────────────────── */
.pdf-editor__workspace {
  position: relative;
  display: flex;
  min-height: 0;
  flex: 1;
  overflow: hidden;
  background: color-mix(in oklab, var(--office-muted) 30%, transparent);
}

.pdf-editor__document {
  position: relative;
  display: flex;
  height: 100%;
  min-height: 0;
  min-width: 0;
  flex: 1;
  flex-direction: column;
  overflow: hidden;
}

/* The editor owns its side panels; the viewer's internal thumbnail drawer
   would otherwise paint its closed-state shadow into the workspace. */
.pdf-editor :deep(.pdf-sidebar) {
  display: none;
}

.pdf-editor__side {
  display: flex;
  height: 100%;
  min-height: 0;
  flex-direction: column;
  overflow: hidden;
  background: var(--office-sidebar);
}

.pdf-editor__side--left {
  width: 224px;
  flex: none;
  border-right: 1px solid var(--office-border);
}

.pdf-editor__side--right {
  width: 336px;
  flex: none;
  border-left: 1px solid var(--office-border);
}

.pdf-editor-panel__tabs {
  display: flex;
  min-height: 40px;
  align-items: center;
  gap: 2px;
  border-bottom: 1px solid var(--office-border);
  padding: 0 8px;
}

.pdf-editor-panel__tab {
  height: 28px;
  border: 1px solid transparent;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 0 8px;
  color: var(--office-muted-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  cursor: pointer;
}

.pdf-editor-panel__tab[data-active="true"] {
  background: var(--office-accent);
  color: var(--office-accent-foreground);
}

.pdf-editor-panel__close {
  display: inline-flex;
  width: 28px;
  height: 28px;
  align-items: center;
  justify-content: center;
  margin-inline-start: auto;
  border: 0;
  border-radius: var(--office-radius-md);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
}

.pdf-editor-panel__body {
  min-height: 0;
  flex: 1;
  overflow: auto;
  padding: 12px;
}

.pdf-editor-panel__hint {
  margin: 0 0 12px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-thumb {
  display: flex;
  width: 100%;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  border: 1px solid transparent;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 6px;
  cursor: pointer;
}

.pdf-editor-thumb[data-active="true"] {
  border-color: var(--office-ring);
}

.pdf-editor-thumb__box {
  display: grid;
  width: 92px;
  height: 120px;
  place-items: center;
  border: 1px solid var(--office-border);
  background: var(--office-background);
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-thumb__label {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-props {
  margin: 0;
}

.pdf-editor-props h3 {
  margin: 0 0 8px;
  font-size: var(--office-text-xs);
  font-weight: 600;
  color: var(--office-muted-foreground);
}

.pdf-editor-props dl,
.pdf-editor-props {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.pdf-editor-props > div {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  font-size: var(--office-text-xs);
}

.pdf-editor-props dt {
  color: var(--office-muted-foreground);
}

.pdf-editor-props dd {
  margin: 0;
  text-align: end;
}

.pdf-editor-props kbd {
  display: inline-flex;
  min-width: 20px;
  height: 20px;
  align-items: center;
  justify-content: center;
  border-radius: var(--office-radius-sm);
  background: var(--office-muted);
  padding: 0 4px;
  font-family: inherit;
  font-size: var(--office-text-xs);
}

.pdf-editor-dialog {
  position: absolute;
  inset: 0;
  z-index: 60;
  display: grid;
  place-items: center;
  background: color-mix(in oklab, black 32%, transparent);
  padding: 16px;
}

.pdf-editor-dialog__card {
  width: min(420px, 100%);
  overflow: hidden;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  box-shadow: var(--office-shadow-lg);
}

.pdf-editor-dialog__head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-bottom: 1px solid var(--office-border);
  padding: 12px 16px;
}

.pdf-editor-dialog__head h2 {
  margin: 0;
  font-size: var(--office-text-sm);
  font-weight: 600;
}

.pdf-editor-dialog__body {
  padding: 16px;
}

.pdf-editor-dialog__foot {
  display: flex;
  justify-content: flex-end;
  border-top: 1px solid var(--office-border);
  padding: 8px 16px;
}
</style>
