<!-- Adapted from extend-hq/ui 70fe70c6f1e1eee53954c6923f3d9f583557a57e (MIT). Copyright (c) 2026 CrowdView Inc, dba Extend; portions Copyright (c) 2023 shadcn. -->
<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import {
  ArrowDown01Icon,
  ArrowLeft01Icon,
  ArrowRight01Icon,
  ArrowUpDownIcon,
  Cancel01Icon,
  Calendar03Icon,
  ChevronRightIcon,
  File01Icon,
  FilterIcon,
  GalleryThumbnailsIcon,
  GridViewIcon,
  LayoutThreeColumnIcon,
  LeftToRightListBulletIcon,
  Search01Icon,
  Tick02Icon,
} from "@hugeicons/core-free-icons"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { HugeIcon } from "./HugeIcon"
import FileSystemFileIcon from "./FileSystemFileIcon.vue"
import FileSystemFolderIcon from "./FileSystemFolderIcon.vue"
import { useOfficePortalTarget, useOfficePortalTheme } from "../composables/office-portal"
import { useOfficeUiLocale, useOfficeUiMessages } from "../i18n"
import {
  buildFileSystemIndex,
  fileSystemExtension,
  fileSystemPreviewUrl,
  formatFileSystemSize,
  resolveFileSystemFolder,
} from "../file-system"
import type { FileSystemItem, FileSystemProps, FileSystemView } from "../types"

const props = withDefaults(defineProps<FileSystemProps>(), {
  currentFolderId: undefined,
  defaultFolderId: null,
  view: undefined,
  defaultView: "icons",
  selectedId: undefined,
  title: undefined,
  readOnly: false,
  loading: false,
  error: undefined,
  emptyMessage: undefined,
  className: "",
  getFileUrl: undefined,
})

const emit = defineEmits<{
  "update:currentFolderId": [folderId: string | null]
  "update:view": [view: FileSystemView]
  "update:selectedId": [itemId: string | null]
  "selection-change": [item: FileSystemItem | null]
  "open-folder": [item: FileSystemItem]
  "open-file": [item: FileSystemItem]
  "delete-item": [item: FileSystemItem]
}>()

type SortKey = "name" | "kind" | "dateCreated" | "date" | "size"
const fileTypeIcon = File01Icon
const CalendarIcon = Calendar03Icon
const VIEW_OPTIONS = [
  { value: "icons" as const, icon: GridViewIcon },
  { value: "list" as const, icon: LeftToRightListBulletIcon },
  { value: "columns" as const, icon: LayoutThreeColumnIcon },
  { value: "gallery" as const, icon: GalleryThumbnailsIcon },
]

const m = useOfficeUiMessages()
const locale = useOfficeUiLocale()
const portalTarget = useOfficePortalTarget()
const { portalTheme, portalDensity, refreshPortalTheme } = useOfficePortalTheme()
const copy = computed(() => m.value.vueUi.fileSystem)
const title = computed(() => props.title ?? copy.value.title)

const internalFolderId = ref<string | null>(props.defaultFolderId)
const internalView = ref<FileSystemView>(props.defaultView)
const internalSelectedId = ref<string | null>(null)
const index = computed(() => buildFileSystemIndex(props.items))
const requestedFolderId = computed(() =>
  props.currentFolderId !== undefined ? props.currentFolderId : internalFolderId.value,
)
const currentFolderId = computed(() =>
  resolveFileSystemFolder(index.value, requestedFolderId.value),
)
const folderName = computed(() => {
  if (!currentFolderId.value) return title.value
  return index.value.nodes.get(currentFolderId.value)?.item.name ?? title.value
})
const view = computed(() => props.view ?? internalView.value)
const emptyCopy = computed(() => props.emptyMessage ?? copy.value.empty)
const selectedId = computed(() =>
  props.selectedId !== undefined ? props.selectedId : internalSelectedId.value,
)

const sortKey = ref<SortKey>("name")
const sortAscending = ref(true)
const searchQuery = ref("")
const searchInput = ref<HTMLInputElement | null>(null)
const sortOpen = ref(false)
const filterOpen = ref(false)
const filterView = ref<"root" | "type">("root")
const viewMenuOpen = ref(false)
const searchExpanded = ref(false)
const fileTypeFilters = ref<string[]>([])
const expandedFolders = ref<Set<string>>(new Set())
const columnFolderIds = ref<Array<string | null>>([currentFolderId.value])
const openedFile = ref<FileSystemItem | null>(null)
const openedUrl = ref<string | null>(null)
const lastOpenedId = ref<string | null>(null)
const contextMenu = ref<{ x: number; y: number; item: FileSystemItem } | null>(null)
const rootRef = ref<HTMLElement | null>(null)

const history = ref<Array<string | null>>([currentFolderId.value])
const historyIndex = ref(0)
const canGoBack = computed(() => historyIndex.value > 0)
const canGoForward = computed(() => historyIndex.value < history.value.length - 1)

const currentEntries = computed(() => {
  const ids = index.value.children.get(currentFolderId.value ?? "") ?? []
  return ids
    .map((id) => index.value.nodes.get(id))
    .filter((node): node is NonNullable<typeof node> => Boolean(node))
})

function nameCompare(a: FileSystemItem, b: FileSystemItem): number {
  return a.name.localeCompare(b.name, "en", { numeric: true, sensitivity: "base" })
}

function matchesVisible(item: FileSystemItem, query: string): boolean {
  const filters = fileTypeFilters.value
  if (!query && !filters.length) return true
  if (item.kind === "file") {
    if (query && !item.name.toLowerCase().includes(query)) return false
    return !filters.length || filters.includes(fileTypeOf(item))
  }
  if (!filters.length && query && item.name.toLowerCase().includes(query)) return true
  return (item.children ?? []).some((child) => matchesVisible(child, query))
}

const visibleEntries = computed(() => {
  const query = searchQuery.value.trim().toLowerCase()
  let list = currentEntries.value.filter((node) => matchesVisible(node.item, query))
  if (view.value === "list") {
    list = [...list].sort((a, b) => {
      if (a.item.kind !== b.item.kind) return a.item.kind === "folder" ? -1 : 1
      return nameCompare(a.item, b.item)
    })
  } else {
    list = [...list].sort((a, b) => nameCompare(a.item, b.item))
  }
  const direction = sortAscending.value ? 1 : -1
  if (sortKey.value === "date" || sortKey.value === "dateCreated") {
    const field = sortKey.value === "date" ? "updatedAt" : "createdAt"
    list = [...list].sort((a, b) =>
      direction * ((a.item[field] ?? "").localeCompare(b.item[field] ?? "")),
    )
  } else if (sortKey.value === "size") {
    list = [...list].sort((a, b) => {
      const aSize = a.item.kind === "file" ? (a.item.size ?? 0) : -1
      const bSize = b.item.kind === "file" ? (b.item.size ?? 0) : -1
      return direction * (aSize - bSize)
    })
  } else if (sortKey.value === "kind") {
    list = [...list].sort((a, b) =>
      direction * typeLabel(a.item).localeCompare(typeLabel(b.item), "en", { sensitivity: "base" }),
    )
  } else if (!sortAscending.value) {
    list = [...list].reverse()
  }
  return list
})

const visibleSelectedId = computed(() =>
  visibleEntries.value.some((node) => node.item.id === selectedId.value)
    ? selectedId.value
    : null,
)
const selectedEntry = computed(() =>
  selectedId.value ? (index.value.nodes.get(selectedId.value) ?? null) : null,
)
const activeItemId = computed(() =>
  visibleSelectedId.value ?? visibleEntries.value[0]?.item.id ?? null,
)

const fileTypes = computed(() => {
  const values = new Set<string>()
  for (const node of index.value.nodes.values()) {
    if (node.item.kind === "file") values.add(fileTypeOf(node.item))
  }
  return [...values].sort()
})

const statusText = computed(() => {
  const count = visibleEntries.value.length
  const template = searchQuery.value.trim() ? copy.value.resultCount : copy.value.itemCount
  return formatOfficeMessage(template, { count })
})
const selectedStatus = computed(() =>
  selectedEntry.value
    ? formatOfficeMessage(copy.value.selected, { name: selectedEntry.value.item.name })
    : "",
)

function fileTypeOf(item: FileSystemItem): string {
  return fileSystemExtension(item.name) || (item.mime ?? "file")
}

function typeLabel(item: FileSystemItem): string {
  if (item.kind === "folder") {
    const count = item.children?.length ?? 0
    return formatOfficeMessage(copy.value.itemCount, { count })
  }
  const extension = fileSystemExtension(item.name)
  const kinds = copy.value.fileKinds as Record<string, string>
  return kinds[extension] ?? kinds.default ?? copy.value.fileKinds.default
}

function viewLabel(value: FileSystemView): string {
  if (value === "icons") return copy.value.iconsView
  if (value === "list") return copy.value.listView
  if (value === "columns") return copy.value.columnsView
  return copy.value.galleryView
}

function setView(next: FileSystemView): void {
  if (props.view === undefined) internalView.value = next
  emit("update:view", next)
}

function emitSelection(item: FileSystemItem | null): void {
  if (props.selectedId === undefined) internalSelectedId.value = item?.id ?? null
  emit("update:selectedId", item?.id ?? null)
  emit("selection-change", item)
}

function selectItem(item: FileSystemItem): void {
  emitSelection(item)
}

function goToFolder(folderId: string | null, options: { push?: boolean } = {}): void {
  const target = resolveFileSystemFolder(index.value, folderId)
  const { push = true } = options
  if (props.currentFolderId === undefined) internalFolderId.value = target
  emit("update:currentFolderId", target)
  if (push) {
    const stack = history.value.slice(0, historyIndex.value + 1)
    if (stack[stack.length - 1] !== target) stack.push(target)
    history.value = stack
    historyIndex.value = stack.length - 1
  }
  emitSelection(null)
  columnFolderIds.value = [target]
}

function goBack(): void {
  if (!canGoBack.value) return
  historyIndex.value -= 1
  goToFolder(history.value[historyIndex.value] ?? null, { push: false })
}

function goForward(): void {
  if (!canGoForward.value) return
  historyIndex.value += 1
  goToFolder(history.value[historyIndex.value] ?? null, { push: false })
}

async function openItem(item: FileSystemItem): Promise<void> {
  if (item.kind === "folder") {
    emit("open-folder", item)
    goToFolder(item.id)
    return
  }
  emitSelection(item)
  emit("open-file", item)
  let url = item.url ?? null
  if (!url && props.getFileUrl) {
    try {
      url = await props.getFileUrl(item)
    } catch {
      url = null
    }
  }
  refreshPortalTheme(rootRef.value)
  lastOpenedId.value = item.id
  openedFile.value = item
  openedUrl.value = url
}

function toggleFolder(item: FileSystemItem): void {
  const next = new Set(expandedFolders.value)
  if (next.has(item.id)) next.delete(item.id)
  else next.add(item.id)
  expandedFolders.value = next
}

function defaultSortDirection(key: SortKey): boolean {
  return key === "date" || key === "dateCreated" || key === "size" ? false : true
}

function setSort(key: SortKey): void {
  if (sortKey.value === key) sortAscending.value = !sortAscending.value
  else {
    sortKey.value = key
    sortAscending.value = defaultSortDirection(key)
  }
  sortOpen.value = false
}

const sortLabel = computed(() =>
  sortKey.value === "date"
    ? copy.value.sortDate
    : sortKey.value === "dateCreated"
      ? copy.value.dateCreated
      : sortKey.value === "kind"
        ? copy.value.sortKind
        : sortKey.value === "size"
          ? copy.value.sortSize
          : copy.value.sortName,
)

function openFilter(): void {
  filterView.value = "root"
  filterOpen.value = !filterOpen.value
}

function toggleFileType(type: string): void {
  const next = new Set(fileTypeFilters.value)
  if (next.has(type)) next.delete(type)
  else next.add(type)
  fileTypeFilters.value = [...next]
}

function clearFilters(): void {
  fileTypeFilters.value = []
  searchQuery.value = ""
}

watch(
  currentFolderId,
  (next) => {
    if (!next) expandedFolders.value = new Set()
    columnFolderIds.value = [next]
  },
)

function formatDate(iso: string | undefined): string {
  if (!iso) return "—"
  const date = new Date(iso)
  if (Number.isNaN(date.getTime())) return "—"
  try {
    return new Intl.DateTimeFormat(locale.value, {
      month: "short",
      day: "numeric",
      year: "numeric",
    }).format(date)
  } catch {
    return date.toISOString().slice(0, 10)
  }
}

function previewImage(item: FileSystemItem): string | null {
  if (item.kind !== "file") return null
  return item.thumbnailUrl ?? item.previewImageUrls?.[0] ?? fileSystemPreviewUrl(item)
}

function tileLabel(item: FileSystemItem): string {
  return formatOfficeMessage(
    item.kind === "folder" ? copy.value.openFolder : copy.value.openFile,
    { name: item.name },
  )
}

function listTree(): Array<{ item: FileSystemItem; depth: number }> {
  const rows: Array<{ item: FileSystemItem; depth: number }> = []
  const visit = (nodes: typeof visibleEntries.value, depth: number) => {
    for (const node of nodes) {
      rows.push({ item: node.item, depth })
      if (
        node.item.kind === "folder"
        && expandedFolders.value.has(node.item.id)
        && (node.item.children?.length ?? 0) > 0
      ) {
        const childIds = index.value.children.get(node.item.id) ?? []
        const children = childIds
          .map((id) => index.value.nodes.get(id))
          .filter((child): child is NonNullable<typeof child> => Boolean(child))
        visit(children, depth + 1)
      }
    }
  }
  visit(visibleEntries.value, 0)
  return rows
}

function openFolderColumn(folderId: string): void {
  const node = index.value.nodes.get(folderId)
  if (!node) return
  emitSelection(node.item)
  columnFolderIds.value = [currentFolderId.value, folderId]
}

const columnEntries = computed(() =>
  columnFolderIds.value.map((folderId) => {
    const ids = index.value.children.get(folderId ?? "") ?? []
    return {
      folderId,
      entries: ids
        .map((id) => index.value.nodes.get(id))
        .filter((node): node is NonNullable<typeof node> => Boolean(node))
        .sort((a, b) => nameCompare(a.item, b.item)),
    }
  }),
)

function openGalleryEntry(item: FileSystemItem): void {
  emitSelection(item)
}

const galleryActive = computed(() => selectedEntry.value?.item ?? visibleEntries.value[0]?.item ?? null)

const columnInfo = computed(() =>
  selectedEntry.value?.item.kind === "file" ? selectedEntry.value.item : null,
)

function closePreview(): void {
  const restoreId = lastOpenedId.value
  openedFile.value = null
  openedUrl.value = null
  lastOpenedId.value = null
  if (restoreId) focusItem(restoreId)
}

function closeContextMenu(): void {
  contextMenu.value = null
}

function requestDelete(item: FileSystemItem): void {
  closeContextMenu()
  if (props.readOnly) return
  emit("delete-item", item)
}

function openContextMenu(item: FileSystemItem, event: MouseEvent): void {
  event.preventDefault()
  event.stopPropagation()
  emitSelection(item)
  const rect = rootRef.value?.getBoundingClientRect()
  const x = rect ? Math.max(8, Math.min(rect.width - 176, event.clientX - rect.left)) : event.clientX
  const y = rect ? Math.max(8, Math.min(rect.height - 96, event.clientY - rect.top)) : event.clientY
  contextMenu.value = { x, y, item }
}

function contextOpenLabel(item: FileSystemItem): string {
  return formatOfficeMessage(
    item.kind === "folder" ? copy.value.openFolder : copy.value.openFile,
    { name: item.name },
  )
}

function contextDeleteLabel(item: FileSystemItem): string {
  return formatOfficeMessage(copy.value.deleteItem, { name: item.name })
}

function onDocumentKeydown(event: KeyboardEvent): void {
  if (event.key !== "Escape") return
  if (openedFile.value) {
    event.preventDefault()
    event.stopPropagation()
    closePreview()
    return
  }
  if (contextMenu.value) {
    event.preventDefault()
    closeContextMenu()
  }
}

function onDocumentPointerDown(event: Event): void {
  if (!contextMenu.value) return
  const target = event.target as HTMLElement | null
  if (target?.closest?.('[data-slot="file-system-context-menu"]')) return
  closeContextMenu()
}

onMounted(() => {
  if (typeof document !== "undefined") {
    document.addEventListener("keydown", onDocumentKeydown, true)
    document.addEventListener("pointerdown", onDocumentPointerDown)
  }
})

onBeforeUnmount(() => {
  if (typeof document !== "undefined") {
    document.removeEventListener("keydown", onDocumentKeydown, true)
    document.removeEventListener("pointerdown", onDocumentPointerDown)
  }
})

function focusItem(itemId: string | null): void {
  if (!itemId) return
  void nextTick(() => {
    rootRef.value
      ?.querySelector<HTMLElement>(`[data-item-id="${itemId}"]`)
      ?.focus()
  })
}

function moveActive(delta: number): void {
  if (!visibleEntries.value.length) return
  const current = visibleEntries.value.findIndex((node) => node.item.id === activeItemId.value)
  const target = Math.max(0, Math.min(visibleEntries.value.length - 1, current + delta))
  const next = visibleEntries.value[target]
  if (!next) return
  emitSelection(next.item)
  focusItem(next.item.id)
}

function selectEdge(edge: "start" | "end"): void {
  const next = edge === "start" ? visibleEntries.value[0] : visibleEntries.value[visibleEntries.value.length - 1]
  if (!next) return
  emitSelection(next.item)
  focusItem(next.item.id)
}

function onRootKeydown(event: KeyboardEvent): void {
  if (event.key === "Escape" && contextMenu.value) {
    event.preventDefault()
    closeContextMenu()
    return
  }
  if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "f") {
    event.preventDefault()
    searchExpanded.value = true
    void nextTick(() => searchInput.value?.focus())
    return
  }
  const target = event.target as HTMLElement | null
  if (target?.closest("input, textarea, select")) return
  if (
    !props.readOnly
    && !openedFile.value
    && (event.key === "Delete" || event.key === "Backspace")
    && selectedEntry.value
  ) {
    event.preventDefault()
    requestDelete(selectedEntry.value.item)
    return
  }
  if (event.key === "ArrowDown" || event.key === "ArrowRight") {
    event.preventDefault()
    moveActive(1)
  } else if (event.key === "ArrowUp" || event.key === "ArrowLeft") {
    event.preventDefault()
    moveActive(-1)
  } else if (event.key === "Home") {
    event.preventDefault()
    selectEdge("start")
  } else if (event.key === "End") {
    event.preventDefault()
    selectEdge("end")
  }
}

defineExpose({
  navigate: (folderId: string | null) => goToFolder(folderId),
  currentFolder: () => currentFolderId.value,
})
</script>

<template>
  <div
    ref="rootRef"
    :class="['file-system', 'office-ui', props.className]"
    role="group"
    :aria-label="title"
    :data-view="view"
    :data-current-folder-id="currentFolderId ?? ''"
    data-slot="file-system"
    tabindex="-1"
    @keydown="onRootKeydown"
  >
    <div class="fs-toolbar" data-slot="file-system-toolbar">
      <div class="fs-toolbar__nav">
        <button type="button" class="fs-ghost" :aria-label="copy.back" :title="copy.back" :disabled="!canGoBack" @click="goBack">
          <HugeIcon :icon="ArrowLeft01Icon" :size="18" />
        </button>
        <button type="button" class="fs-ghost" :aria-label="copy.forward" :title="copy.forward" :disabled="!canGoForward" @click="goForward">
          <HugeIcon :icon="ArrowRight01Icon" :size="18" />
        </button>
        <span class="fs-toolbar__title">{{ folderName }}</span>
      </div>

      <div class="fs-views" role="tablist" :aria-label="copy.view">
        <button
          v-for="option in VIEW_OPTIONS"
          :key="option.value"
          type="button"
          role="tab"
          class="fs-view"
          :aria-selected="view === option.value"
          :aria-label="viewLabel(option.value)"
          :title="viewLabel(option.value)"
          @click="setView(option.value)"
        >
          <HugeIcon :icon="option.icon" :size="16" />
        </button>
      </div>

      <div class="fs-toolbar__actions">
        <div class="fs-menu-wrap fs-view-compact">
          <button type="button" class="fs-sort fs-view-compact__trigger" :aria-label="copy.view" @click="viewMenuOpen = !viewMenuOpen">
            <HugeIcon :icon="VIEW_OPTIONS.find((option) => option.value === view)?.icon ?? GridViewIcon" :size="16" />
            <HugeIcon :icon="ArrowDown01Icon" :size="14" />
          </button>
          <div v-if="viewMenuOpen" class="fs-popover fs-view-menu">
            <button v-for="option in VIEW_OPTIONS" :key="option.value" type="button" class="fs-menu-item" @click="setView(option.value); viewMenuOpen = false">
              <HugeIcon :icon="option.icon" :size="16" />
              {{ viewLabel(option.value) }}
            </button>
          </div>
        </div>
        <div class="fs-menu-wrap">
          <button type="button" class="fs-sort" :aria-label="copy.sort" @click="sortOpen = !sortOpen">
            <HugeIcon :icon="ArrowUpDownIcon" :size="16" />
            <span class="fs-sort__label">{{ sortLabel }}</span>
            <HugeIcon :icon="ArrowDown01Icon" :size="14" />
          </button>
          <div v-if="sortOpen" class="fs-popover fs-sort-menu">
            <button type="button" :class="['fs-menu-item', { 'is-active': sortKey === 'name' }]" @click="setSort('name')">
              <HugeIcon :icon="Tick02Icon" :size="14" :class="{ 'is-hidden': sortKey !== 'name' }" />
              {{ copy.sortName }}
            </button>
            <button type="button" :class="['fs-menu-item', { 'is-active': sortKey === 'kind' }]" @click="setSort('kind')">
              <HugeIcon :icon="Tick02Icon" :size="14" :class="{ 'is-hidden': sortKey !== 'kind' }" />
              {{ copy.sortKind }}
            </button>
            <button type="button" :class="['fs-menu-item', { 'is-active': sortKey === 'dateCreated' }]" @click="setSort('dateCreated')">
              <HugeIcon :icon="Tick02Icon" :size="14" :class="{ 'is-hidden': sortKey !== 'dateCreated' }" />
              {{ copy.dateCreated }}
            </button>
            <button type="button" :class="['fs-menu-item', { 'is-active': sortKey === 'date' }]" @click="setSort('date')">
              <HugeIcon :icon="Tick02Icon" :size="14" :class="{ 'is-hidden': sortKey !== 'date' }" />
              {{ copy.sortDate }}
            </button>
            <button type="button" :class="['fs-menu-item', { 'is-active': sortKey === 'size' }]" @click="setSort('size')">
              <HugeIcon :icon="Tick02Icon" :size="14" :class="{ 'is-hidden': sortKey !== 'size' }" />
              {{ copy.sortSize }}
            </button>
          </div>
        </div>
        <div class="fs-menu-wrap fs-filter-wrap">
          <button type="button" class="fs-ghost" :aria-label="copy.filter" :title="copy.filter" @click="openFilter">
            <HugeIcon :icon="FilterIcon" :size="16" />
          </button>
          <div v-if="filterOpen" class="fs-popover fs-filter-menu">
            <template v-if="filterView === 'root'">
              <button type="button" class="fs-menu-item fs-menu-item--sub" @click="filterView = 'type'">
                <HugeIcon :icon="fileTypeIcon" :size="16" />
                <span>{{ copy.fileType }}</span>
                <HugeIcon :icon="ChevronRightIcon" :size="14" class="fs-menu-item__chevron" />
              </button>
              <button type="button" class="fs-menu-item fs-menu-item--sub">
                <HugeIcon :icon="CalendarIcon" :size="16" />
                <span>{{ copy.dateModifiedLower }}</span>
                <HugeIcon :icon="ChevronRightIcon" :size="14" class="fs-menu-item__chevron" />
              </button>
              <button type="button" class="fs-menu-item fs-menu-item--sub">
                <HugeIcon :icon="CalendarIcon" :size="16" />
                <span>{{ copy.dateCreated }}</span>
                <HugeIcon :icon="ChevronRightIcon" :size="14" class="fs-menu-item__chevron" />
              </button>
            </template>
            <template v-else>
              <label v-for="type in fileTypes" :key="type" class="fs-menu-check">
                <input type="checkbox" :checked="fileTypeFilters.includes(type)" @change="toggleFileType(type)">
                {{ type.toUpperCase() }}
              </label>
              <button type="button" class="fs-menu-item" @click="clearFilters">{{ copy.clear }}</button>
            </template>
          </div>
        </div>
        <button type="button" class="fs-search-trigger fs-ghost" :aria-label="copy.search" @click="searchExpanded = true">
          <HugeIcon :icon="Search01Icon" :size="16" />
        </button>
        <label :class="['fs-search', { 'is-open': searchExpanded }]">
          <HugeIcon :icon="Search01Icon" :size="16" />
          <input ref="searchInput" v-model="searchQuery" role="searchbox" :aria-label="copy.search" :placeholder="copy.searchPlaceholder" @keydown.escape="searchExpanded = false">
        </label>
      </div>
    </div>

    <div class="fs-body" data-slot="file-system-body">
      <div v-if="props.error" class="fs-state fs-state--error" role="alert" data-slot="file-system-error">{{ props.error }}</div>
      <div v-else-if="props.loading" class="fs-state" role="status" data-slot="file-system-loading">{{ copy.loading }}</div>
      <div v-else-if="visibleEntries.length === 0" class="fs-state" role="status" data-slot="file-system-empty">
        {{ searchQuery.trim() ? formatOfficeMessage(copy.noResults, { query: searchQuery.trim() }) : fileTypeFilters.length ? copy.noFilterResults : emptyCopy }}
      </div>

      <div v-else-if="view === 'icons'" class="fs-icons" data-slot="file-system-icons">
        <button
          v-for="node in visibleEntries"
          :key="node.item.id"
          type="button"
          role="option"
          class="fs-tile"
          :aria-selected="visibleSelectedId === node.item.id"
          :aria-label="tileLabel(node.item)"
          :tabindex="activeItemId === node.item.id ? 0 : -1"
          :data-item-id="node.item.id"
          :data-kind="node.item.kind"
          data-slot="file-system-item"
          @click="selectItem(node.item)"
          @dblclick="openItem(node.item)"
          @contextmenu="openContextMenu(node.item, $event)"
          @keydown.enter.prevent="openItem(node.item)"
        >
          <span :class="['fs-tile__visual', { 'is-selected': visibleSelectedId === node.item.id }]">
            <img v-if="previewImage(node.item)" :src="previewImage(node.item) ?? undefined" alt="" class="fs-tile__image">
            <FileSystemFolderIcon v-else-if="node.item.kind === 'folder'" class="fs-tile__folder" />
            <FileSystemFileIcon v-else :name="node.item.name" class="fs-tile__file" />
          </span>
          <span :class="['fs-tile__name', { 'is-selected': visibleSelectedId === node.item.id }]">{{ node.item.name }}</span>
        </button>
      </div>

      <div v-else-if="view === 'list'" class="fs-list" role="listbox" :aria-label="copy.listView" data-slot="file-system-list">
        <div class="fs-list__head">
          <button type="button" class="fs-list__name-head" @click="setSort('name')">{{ copy.name }} <span aria-hidden="true">^</span></button>
          <button type="button" @click="setSort('date')">{{ copy.dateModified }}</button>
          <button type="button" @click="setSort('size')">{{ copy.size }}</button>
        </div>
        <button
          v-for="row in listTree()"
          :key="row.item.id"
          type="button"
          role="option"
          :class="['fs-list__row', { 'is-selected': visibleSelectedId === row.item.id }]"
          :aria-selected="visibleSelectedId === row.item.id"
          :data-item-id="row.item.id"
          :data-kind="row.item.kind"
          data-slot="file-system-item"
          @click="selectItem(row.item)"
          @dblclick="openItem(row.item)"
          @contextmenu="openContextMenu(row.item, $event)"
          @keydown.enter.prevent="openItem(row.item)"
        >
          <span class="fs-list__main" :style="{ paddingInlineStart: `${12 + row.depth * 20}px` }">
            <span class="fs-list__disclosure" @click.stop="row.item.kind === 'folder' && toggleFolder(row.item)">
              <HugeIcon v-if="row.item.kind === 'folder'" :icon="ChevronRightIcon" :size="14" :class="{ 'is-open': expandedFolders.has(row.item.id) }" />
            </span>
            <FileSystemFolderIcon v-if="row.item.kind === 'folder'" class="fs-list__folder" />
            <FileSystemFileIcon v-else :name="row.item.name" compact class="fs-list__file" />
            <span class="fs-list__name">{{ row.item.name }}</span>
          </span>
          <span class="fs-list__date">{{ formatDate(row.item.updatedAt) }}</span>
          <span class="fs-list__size">{{ row.item.kind === 'folder' ? formatOfficeMessage(copy.itemCount, { count: row.item.children?.length ?? 0 }) : formatFileSystemSize(row.item.size) ?? '—' }}</span>
        </button>
      </div>

      <div v-else-if="view === 'columns'" class="fs-columns" data-slot="file-system-columns">
        <div v-for="(column, columnIndex) in columnEntries" :key="column.folderId ?? 'root'" class="fs-column">
          <button
            v-for="node in column.entries"
            :key="node.item.id"
            type="button"
            role="option"
            :class="['fs-column__row', { 'is-selected': visibleSelectedId === node.item.id }]"
            :aria-selected="visibleSelectedId === node.item.id"
            :tabindex="activeItemId === node.item.id ? 0 : -1"
            data-slot="file-system-item"
            :data-item-id="node.item.id"
            @click="node.item.kind === 'folder' ? openFolderColumn(node.item.id) : selectItem(node.item)"
            @dblclick="openItem(node.item)"
            @contextmenu="openContextMenu(node.item, $event)"
          >
            <FileSystemFolderIcon v-if="node.item.kind === 'folder'" class="fs-column__folder" />
            <FileSystemFileIcon v-else :name="node.item.name" compact class="fs-column__file" />
            <span class="fs-column__name">{{ node.item.name }}</span>
            <HugeIcon v-if="node.item.kind === 'folder'" :icon="ChevronRightIcon" :size="14" class="fs-column__chevron" />
          </button>
          <div v-if="column.entries.length === 0" class="fs-column__empty">{{ emptyCopy }}</div>
        </div>
        <div v-if="columnInfo" class="fs-columns__info">
          <FileSystemFileIcon :name="columnInfo.name" class="fs-columns__info-icon" />
          <div class="fs-columns__info-name">{{ columnInfo.name }}</div>
          <div class="fs-columns__info-meta">{{ typeLabel(columnInfo) }} - {{ formatFileSystemSize(columnInfo.size) ?? '—' }}</div>
          <div class="fs-columns__info-title">{{ copy.information }}</div>
          <div class="fs-columns__info-row"><span>{{ copy.size }}</span><span>{{ formatFileSystemSize(columnInfo.size) ?? '—' }}</span></div>
        </div>
      </div>

      <div v-else class="fs-gallery" data-slot="file-system-gallery">
        <div class="fs-gallery__main">
          <div v-if="galleryActive" :class="['fs-gallery__stage', { 'fs-gallery__stage--file': galleryActive.kind === 'file' }]">
            <img v-if="previewImage(galleryActive)" :src="previewImage(galleryActive) ?? undefined" alt="" class="fs-gallery__image">
            <FileSystemFolderIcon v-else-if="galleryActive.kind === 'folder'" class="fs-gallery__folder" />
            <FileSystemFileIcon v-else :name="galleryActive.name" class="fs-gallery__file" />
          </div>
        </div>
        <aside v-if="galleryActive" class="fs-gallery__info">
          <div class="fs-gallery__summary">
            <FileSystemFileIcon :name="galleryActive.name" class="fs-gallery__summary-icon" />
            <div>
              <div class="fs-gallery__summary-name">{{ galleryActive.name }}</div>
              <div class="fs-gallery__summary-meta">{{ typeLabel(galleryActive) }}<template v-if="galleryActive.kind === 'file' && formatFileSystemSize(galleryActive.size)"> - {{ formatFileSystemSize(galleryActive.size) }}</template></div>
            </div>
          </div>
          <div class="fs-gallery__info-title">{{ copy.information }}</div>
          <div v-if="galleryActive.kind === 'file'" class="fs-gallery__info-row"><span>{{ copy.size }}</span><span>{{ formatFileSystemSize(galleryActive.size) ?? '—' }}</span></div>
        </aside>
        <div class="fs-gallery__strip">
          <button
            v-for="node in visibleEntries"
            :key="node.item.id"
            type="button"
            :class="['fs-gallery__tile', { 'is-selected': galleryActive?.id === node.item.id }]"
            :aria-label="tileLabel(node.item)"
            :tabindex="activeItemId === node.item.id ? 0 : -1"
            :data-item-id="node.item.id"
            @click="openGalleryEntry(node.item)"
            @dblclick="openItem(node.item)"
            @contextmenu="openContextMenu(node.item, $event)"
          >
            <FileSystemFolderIcon v-if="node.item.kind === 'folder'" class="fs-gallery__tile-folder" />
            <FileSystemFileIcon v-else :name="node.item.name" class="fs-gallery__tile-file" />
          </button>
        </div>
      </div>
    </div>

    <div class="fs-footer" aria-live="polite">
      <span>{{ statusText }}</span>
      <span v-if="selectedStatus">· {{ selectedStatus }}</span>
    </div>

    <div
      v-if="contextMenu"
      class="fs-popover fs-context-menu"
      :style="{ left: `${contextMenu.x}px`, top: `${contextMenu.y}px` }"
      role="menu"
      data-slot="file-system-context-menu"
      data-testid="file-system-context-menu"
    >
      <button
        type="button"
        role="menuitem"
        class="fs-menu-item"
        data-testid="file-system-context-open"
        @click="openItem(contextMenu.item); closeContextMenu()"
      >
        {{ contextOpenLabel(contextMenu.item) }}
      </button>
      <button
        v-if="!props.readOnly"
        type="button"
        role="menuitem"
        class="fs-menu-item fs-menu-item--destructive"
        data-testid="file-system-context-delete"
        @click="requestDelete(contextMenu.item)"
      >
        {{ contextDeleteLabel(contextMenu.item) }}
      </button>
    </div>

    <Teleport :to="portalTarget ?? 'body'">
      <div
        v-if="openedFile"
        class="fs-preview-backdrop office-ui"
        :data-office-theme="portalTheme"
        :data-office-density="portalDensity"
        @click.self="closePreview"
        @keydown.esc.stop.prevent="closePreview"
      >
        <div
          class="fs-preview"
          role="dialog"
          aria-modal="true"
          :aria-label="openedFile.name"
          tabindex="-1"
        >
          <button type="button" class="fs-preview__close" :aria-label="copy.closePreview" @click="closePreview">
            <HugeIcon :icon="Cancel01Icon" :size="18" />
          </button>
          <slot name="preview" :item="openedFile" :url="openedUrl">
            <div class="fs-preview__fallback">
              <FileSystemFileIcon :name="openedFile.name" class="fs-preview__file" />
              <div class="fs-preview__name">{{ openedFile.name }}</div>
              <div class="fs-preview__meta">{{ typeLabel(openedFile) }} - {{ formatFileSystemSize(openedFile.size) ?? '—' }}</div>
            </div>
          </slot>
        </div>
      </div>
    </Teleport>
  </div>
</template>

<style scoped>
.file-system {
  position: relative;
  display: flex;
  block-size: 480px;
  min-block-size: 0;
  min-inline-size: 0;
  flex-direction: column;
  overflow: hidden;
  border: 1px solid var(--office-border);
  border-radius: 12px;
  background: var(--office-background);
  color: var(--office-foreground);
  font-family: var(--office-font-sans);
  font-size: 16px;
  line-height: 24px;
  outline: none;
}
.file-system,
.file-system * {
  box-sizing: border-box;
}
.fs-toolbar {
  display: grid;
  block-size: 48px;
  flex: none;
  grid-template-columns: minmax(0, 1fr) auto minmax(0, 1fr);
  align-items: center;
  gap: 8px;
  border-block-end: 1px solid var(--office-border);
  background: color-mix(in oklab, var(--office-muted) 40%, transparent);
  padding-inline: 8px;
}
.fs-toolbar__nav,
.fs-toolbar__actions {
  display: flex;
  min-inline-size: 0;
  align-items: center;
}
.fs-toolbar__nav {
  gap: 2px;
}
.fs-toolbar__actions {
  justify-content: flex-end;
  gap: 4px;
}
.fs-toolbar__title {
  margin-inline-start: 6px;
  overflow: hidden;
  color: light-dark(rgb(0 0 0), oklch(97% 0 0));
  font-size: 14px;
  font-weight: 600;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.fs-ghost {
  display: inline-flex;
  inline-size: 28px;
  block-size: 28px;
  flex: none;
  align-items: center;
  justify-content: center;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: var(--office-muted-foreground);
  cursor: pointer;
}
.fs-ghost:hover:not(:disabled) {
  background: var(--office-accent);
  color: var(--office-foreground);
}
.fs-ghost:disabled {
  opacity: 0.4;
}
.fs-views {
  display: inline-flex;
  block-size: 32px;
  align-items: center;
  gap: 2px;
  border-radius: 10px;
  background: color-mix(in oklab, var(--office-muted) 72%, transparent);
  padding: 2px;
}
.fs-view {
  display: inline-flex;
  inline-size: 34px;
  block-size: 28px;
  align-items: center;
  justify-content: center;
  border: 0;
  border-radius: 8px;
  background: transparent;
  color: var(--office-muted-foreground);
  cursor: pointer;
}
.fs-view[aria-selected="true"] {
  background: var(--office-background);
  color: var(--office-foreground);
  box-shadow: var(--office-shadow-xs);
}
.fs-menu-wrap {
  position: relative;
}
.fs-sort {
  display: inline-flex;
  block-size: 28px;
  align-items: center;
  gap: 4px;
  border: 1px solid var(--office-input);
  border-radius: 8px;
  background: var(--office-background);
  padding-inline: 8px;
  color: light-dark(rgb(0 0 0), oklch(97% 0 0));
  cursor: pointer;
  font-size: 14px;
}
.fs-search {
  display: flex;
  inline-size: 240px;
  block-size: 32px;
  align-items: center;
  gap: 6px;
  border: 1px solid var(--office-input);
  border-radius: 8px;
  background: var(--office-background);
  padding-inline: 10px;
  color: var(--office-muted-foreground);
}
.fs-search input {
  inline-size: 100%;
  block-size: 26px;
  min-inline-size: 0;
  border: 0;
  background: transparent;
  color: light-dark(rgb(0 0 0), oklch(97% 0 0));
  font: inherit;
  font-size: 14px;
  outline: none;
}
.fs-popover {
  position: absolute;
  inset-block-start: calc(100% + 4px);
  z-index: 50;
  min-inline-size: 176px;
  border: 1px solid var(--office-border);
  border-radius: 8px;
  background: var(--office-popover);
  padding: 4px;
  box-shadow: var(--office-shadow-md);
}
.fs-sort-menu {
  min-inline-size: 152px;
  inset-inline-end: 0;
}
.fs-sort-menu .is-hidden {
  visibility: hidden;
}
.fs-filter-menu {
  inset-inline-end: 0;
}
.fs-menu-label {
  padding: 6px;
  color: var(--office-muted-foreground);
  font-size: 12px;
  font-weight: 500;
}
.fs-menu-item {
  display: flex;
  inline-size: 100%;
  min-block-size: 32px;
  align-items: center;
  gap: 8px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  padding: 4px 6px;
  color: inherit;
  cursor: pointer;
  font: inherit;
  font-size: 14px;
  text-align: start;
}
.fs-menu-item:hover,
.fs-menu-item.is-active {
  background: var(--office-accent);
}
.fs-menu-item--destructive {
  color: var(--office-destructive-foreground);
}
.fs-context-menu {
  inset-block-start: auto;
  z-index: 80;
}
.fs-menu-item--sub {
  gap: 8px;
}
.fs-menu-item__chevron {
  margin-inline-start: auto;
  color: var(--office-muted-foreground);
}
.fs-view-menu {
  inset-inline-end: 0;
}
.fs-menu-check {
  display: flex;
  min-block-size: 32px;
  align-items: center;
  gap: 8px;
  border-radius: 6px;
  padding: 4px 6px;
  cursor: pointer;
  font-size: 14px;
}
.fs-menu-check:hover {
  background: var(--office-accent);
}
.fs-body {
  position: relative;
  min-block-size: 0;
  flex: 1 1 auto;
  overflow: hidden;
}
.fs-state {
  display: grid;
  block-size: 100%;
  place-items: center;
  padding: 24px;
  color: var(--office-muted-foreground);
  font-size: 14px;
}
.fs-state--error {
  color: var(--office-destructive);
}
.fs-icons {
  display: grid;
  block-size: 100%;
  align-content: start;
  grid-template-columns: repeat(auto-fill, minmax(104px, 1fr));
  gap: 12px 4px;
  overflow: auto;
  padding: 12px;
}
.fs-tile {
  display: flex;
  block-size: 102px;
  min-inline-size: 0;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  border: 0;
  background: transparent;
  color: inherit;
  cursor: default;
  font: inherit;
  outline: none;
  padding: 0;
}
.fs-tile__visual {
  display: flex;
  inline-size: 80px;
  block-size: 64px;
  flex: none;
  align-items: center;
  justify-content: center;
  border-radius: 8px;
  padding: 4px;
}
.fs-tile__visual.is-selected {
  background: var(--office-accent);
}
.fs-tile__folder {
  inline-size: 52px;
  block-size: auto;
  filter: drop-shadow(0 1px 1px rgb(0 0 0 / 0.08));
}
.fs-tile__file {
  inline-size: 46px;
  block-size: 59px;
}
.fs-tile__image {
  max-inline-size: 100%;
  max-block-size: 100%;
  border-radius: 2px;
  object-fit: cover;
  box-shadow: var(--office-shadow-xs);
}
.fs-tile__name {
  max-inline-size: 100%;
  border-radius: 2px;
  padding: 0 6px;
  font-size: 12px;
  line-height: 16px;
  overflow-wrap: anywhere;
  text-align: center;
}
.fs-tile__name.is-selected {
  background: var(--office-primary);
  color: var(--office-primary-foreground);
}
.fs-list {
  display: flex;
  block-size: 100%;
  min-block-size: 0;
  flex-direction: column;
  overflow: auto;
}
.fs-list__head,
.fs-list__row {
  display: grid;
  grid-template-columns: minmax(0, 1fr) 176px 80px;
  align-items: center;
  border-block-end: 1px solid var(--office-border);
}
.fs-list__head {
  position: sticky;
  inset-block-start: 0;
  z-index: 1;
  block-size: 33px;
  flex: none;
  background: var(--office-background);
  color: var(--office-muted-foreground);
  font-size: 12px;
  padding-inline: 46px 24px;
}
.fs-list__head button {
  block-size: 20px;
  border: 0;
  background: transparent;
  padding: 0;
  color: inherit;
  cursor: pointer;
  font: inherit;
  line-height: 16px;
  text-align: start;
}
.fs-list__row {
  position: relative;
  block-size: 28px;
  flex: none;
  gap: 0;
  border: 0;
  background: transparent;
  color: inherit;
  cursor: default;
  font: inherit;
  font-size: 14px;
  text-align: start;
}
.fs-list__main {
  display: flex;
  min-inline-size: 0;
  block-size: 100%;
  align-items: center;
  gap: 8px;
  padding-inline-end: 12px;
}
.fs-list__row:hover {
  background: color-mix(in oklab, var(--office-accent) 55%, transparent);
}
.fs-list__row.is-selected {
  background: var(--office-secondary);
}
.fs-list__disclosure {
  display: inline-flex;
  inline-size: 16px;
  flex: none;
  justify-content: center;
}
.fs-list__disclosure svg {
  transition: transform 150ms ease;
}
.fs-list__disclosure svg.is-open {
  transform: rotate(90deg);
}
.fs-list__folder {
  inline-size: 20px;
  block-size: auto;
  flex: none;
}
.fs-list__file {
  inline-size: 16px;
  block-size: 20px;
  flex: none;
}
.fs-list__file .fs-file-icon__ext,
.fs-list__file .fs-file-icon__ext {
  display: none;
}
.fs-list__name {
  min-inline-size: 0;
  flex: 1 1 auto;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.fs-list__date,
.fs-list__size {
  color: var(--office-muted-foreground);
  text-align: start;
}

.fs-list__date {
  padding-inline: 0;
}

.fs-list__size {
  padding-inline: 12px;
  text-align: end;
}
.fs-columns {
  display: flex;
  block-size: 100%;
  min-inline-size: 0;
  overflow-x: auto;
}
.fs-column {
  inline-size: 240px;
  flex: none;
  overflow-y: auto;
  border-inline-end: 1px solid var(--office-border);
  padding: 6px;
}
.fs-column__row {
  display: flex;
  inline-size: 100%;
  block-size: 28px;
  align-items: center;
  gap: 8px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  color: inherit;
  cursor: default;
  font: inherit;
  font-size: 14px;
  padding-inline: 6px;
  text-align: start;
}
.fs-column__row:hover {
  background: color-mix(in oklab, var(--office-accent) 55%, transparent);
}
.fs-column__row.is-selected {
  background: var(--office-secondary);
}
.fs-column__folder {
  inline-size: 20px;
  block-size: auto;
  flex: none;
}
.fs-column__file {
  inline-size: 16px;
  block-size: 20px;
  flex: none;
}
.fs-column__name {
  min-inline-size: 0;
  flex: 1 1 auto;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.fs-column__chevron {
  flex: none;
  color: var(--office-muted-foreground);
}
.fs-column__empty {
  padding: 8px;
  color: var(--office-muted-foreground);
  font-size: 12px;
}
.fs-columns__info {
  inline-size: 320px;
  flex: none;
  border-inline-start: 1px solid var(--office-border);
  padding: 16px;
  text-align: center;
}
.fs-columns__info-icon {
  inline-size: 48px;
  block-size: 64px;
  margin-inline: auto;
}
.fs-columns__info-name {
  margin-block-start: 12px;
  font-size: 14px;
  font-weight: 600;
  overflow-wrap: anywhere;
}
.fs-columns__info-meta {
  color: var(--office-muted-foreground);
  font-size: 12px;
}
.fs-columns__info-title {
  margin-block-start: 18px;
  border-block-start: 1px solid var(--office-border);
  padding-block-start: 12px;
  font-size: 12px;
  font-weight: 600;
  text-align: start;
}
.fs-columns__info-row {
  display: flex;
  justify-content: space-between;
  margin-block-start: 8px;
  font-size: 12px;
}
.fs-gallery {
  display: grid;
  block-size: 100%;
  min-block-size: 0;
  grid-template-columns: minmax(0, 1fr) 256px;
  grid-template-rows: minmax(0, 1fr) 80px;
}
.fs-gallery__main {
  display: flex;
  min-block-size: 0;
  align-items: center;
  justify-content: center;
  padding: 16px;
}
.fs-gallery__stage {
  display: flex;
  inline-size: 224px;
  block-size: 287px;
  align-items: center;
  justify-content: center;
  border: 1px solid var(--office-border);
  border-radius: 12px;
  padding: 16px;
}
.fs-gallery__stage--file {
  background: light-dark(oklch(1 0 0), oklch(0.97 0 0));
}
.fs-gallery__stage--file :deep(.fs-file-icon) {
  border: 0;
  background: transparent;
  box-shadow: none;
}
.fs-gallery__folder {
  inline-size: 160px;
  block-size: auto;
  filter: drop-shadow(0 1px 2px rgb(0 0 0 / 0.1));
}
.fs-gallery__file {
  inline-size: 74px;
  block-size: auto;
}

.fs-gallery__file :deep(svg) {
  inline-size: 74px;
  block-size: 95px;
}

.fs-gallery__file :deep(.fs-file-icon__ext) {
  font-size: var(--office-text-xs);
}
.fs-gallery__image {
  max-inline-size: 100%;
  max-block-size: 100%;
  object-fit: contain;
}
.fs-gallery__info {
  grid-row: 1 / span 2;
  grid-column: 2;
  overflow-y: auto;
  border-inline-start: 1px solid var(--office-border);
  padding: 16px;
}
.fs-gallery__summary {
  display: flex;
  align-items: center;
  gap: 10px;
  border-block-end: 1px solid var(--office-border);
  padding-block-end: 16px;
}
.fs-gallery__summary-icon {
  inline-size: 40px;
  block-size: 53px;
}
.fs-gallery__summary-name {
  font-size: 14px;
  font-weight: 600;
  overflow-wrap: anywhere;
}
.fs-gallery__summary-meta {
  color: var(--office-muted-foreground);
  font-size: 12px;
}
.fs-gallery__info-title {
  margin-block-start: 20px;
  font-size: 12px;
  font-weight: 600;
}
.fs-gallery__info-row {
  display: flex;
  justify-content: space-between;
  margin-block-start: 10px;
  font-size: 14px;
}
.fs-gallery__strip {
  display: flex;
  min-inline-size: 0;
  align-items: center;
  gap: 6px;
  overflow-x: auto;
  border-block-start: 1px solid var(--office-border);
  padding: 8px;
}
.fs-gallery__tile {
  display: flex;
  inline-size: 56px;
  block-size: 56px;
  flex: none;
  align-items: center;
  justify-content: center;
  border: 1px solid transparent;
  border-radius: 6px;
  background: transparent;
  padding: 4px;
  cursor: default;
}
.fs-gallery__tile.is-selected {
  border-color: color-mix(in oklab, var(--office-ring) 40%, transparent);
  background: var(--office-accent);
}
.fs-gallery__tile-folder {
  inline-size: 32px;
  block-size: auto;
}
.fs-gallery__tile-file {
  inline-size: 36px;
  block-size: 46px;
}
.fs-footer {
  display: flex;
  block-size: 28px;
  flex: none;
  align-items: center;
  justify-content: center;
  gap: 4px;
  border-block-start: 1px solid var(--office-border);
  background: color-mix(in oklab, var(--office-muted) 40%, transparent);
  padding-inline: 12px;
  color: var(--office-muted-foreground);
  font-size: 12px;
}
.fs-preview-backdrop {
  position: fixed;
  inset: 0;
  z-index: 1000;
  display: grid;
  place-items: center;
  background: rgb(0 0 0 / 0.8);
  padding: 24px;
}
.fs-preview {
  position: relative;
  display: flex;
  inline-size: min(1024px, 92vw);
  block-size: min(640px, 88vh);
  align-items: center;
  justify-content: center;
  overflow: hidden;
  border-radius: 16px;
  background: var(--office-background);
}
.fs-preview__close {
  position: absolute;
  inset-block-start: 12px;
  inset-inline-end: 12px;
  z-index: 2;
  display: grid;
  inline-size: 32px;
  block-size: 32px;
  place-items: center;
  border: 0;
  border-radius: 8px;
  background: var(--office-background);
  color: var(--office-foreground);
  cursor: pointer;
}
.fs-preview__fallback {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 12px;
}
.fs-preview__file {
  inline-size: 96px;
  block-size: 128px;
}
.fs-preview__name {
  font-size: 16px;
  font-weight: 600;
}
.fs-preview__meta {
  color: var(--office-muted-foreground);
  font-size: 13px;
}
.fs-view-compact,
.fs-search-trigger {
  display: none;
}
@media (max-width: 1023px) {
  .fs-sort__label {
    display: none;
  }
  .fs-search {
    inline-size: 160px;
  }
}
@media (max-width: 767px) {
  .fs-views {
    display: none;
  }
  .fs-view-compact {
    display: block;
  }
  .fs-view-compact__trigger {
    gap: 2px;
    padding-inline: 8px;
  }
}
@media (max-width: 560px) {
  .fs-toolbar {
    position: relative;
    grid-template-columns: minmax(0, 1fr) auto;
  }
  .fs-toolbar__title {
    display: none;
  }
  .fs-search {
    display: none;
  }
  .fs-search.is-open {
    position: absolute;
    inset-block-start: 8px;
    inset-inline-end: 8px;
    z-index: 60;
    display: flex;
    inline-size: 240px;
  }
  .fs-search-trigger {
    display: inline-flex;
  }
  .fs-gallery {
    grid-template-columns: minmax(0, 1fr);
  }
  .fs-gallery__info {
    display: none;
  }
}
</style>
