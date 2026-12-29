<script setup lang="ts">
import { computed, ref, watch } from "vue"
import { useRoute } from "vue-router"
import { isBareBlockRoute } from "../lib/host-layout"
import FileSystemPreviewHost from "../components/FileSystemPreviewHost.vue"
import {
  FileSystem,
  OfficeIcon,
  OfficeThemeProvider,
  type FileSystemItem,
  type FileSystemView,
  type OfficeTheme,
} from "@arcships/vue-ui"
import DemoStageShell from "../site/components/DemoStageShell.vue"
import { FILE_SYSTEM_FIXTURE } from "../lib/file-system-fixture"
import { FILE_SYSTEM_REFERENCE_FIXTURE } from "../lib/file-system-reference-fixture"
import { readDemoTheme } from "../lib/demo-visual-settings"

const route = useRoute()
const bare = computed(() => isBareBlockRoute(route.path, route.query))
const theme = ref<OfficeTheme>(readDemoTheme())
const view = ref<FileSystemView>("icons")
const readOnly = ref(false)
const currentFolderId = ref<string | null>(null)
const selectedId = ref<string | null>(null)
// Bare mode mirrors the reference route's fixture (#348); the docs demo keeps
// its richer workspace fixture.
const activeFixture = () =>
  bare.value ? FILE_SYSTEM_REFERENCE_FIXTURE : FILE_SYSTEM_FIXTURE
const items = ref<FileSystemItem[]>(structuredClone(activeFixture()))
watch(bare, () => {
  items.value = structuredClone(activeFixture())
  currentFolderId.value = null
  selectedId.value = null
})
const lastEvent = ref("—")
const openedFile = ref<FileSystemItem | null>(null)

const selectionLabel = computed(() => {
  const find = (list: FileSystemItem[]): FileSystemItem | null => {
    for (const item of list) {
      if (item.id === selectedId.value) return item
      const child = item.children ? find(item.children) : null
      if (child) return child
    }
    return null
  }
  return find(items.value)?.name ?? "nothing selected"
})

function describe(item: FileSystemItem | null): string {
  return item ? `${item.kind} · ${item.name}` : "none"
}

function removeItem(list: FileSystemItem[], id: string): FileSystemItem[] {
  return list
    .filter((item) => item.id !== id)
    .map((item) =>
      item.children ? { ...item, children: removeItem(item.children, id) } : item,
    )
}

function onOpenFolder(item: FileSystemItem): void {
  lastEvent.value = `open-folder → ${item.name}`
  openedFile.value = null
}

function onOpenFile(item: FileSystemItem): void {
  lastEvent.value = `open-file → ${item.name}`
  openedFile.value = item
}

function onDeleteItem(item: FileSystemItem): void {
  items.value = removeItem(items.value, item.id)
  lastEvent.value = `delete-item → ${item.name}`
  if (openedFile.value?.id === item.id) openedFile.value = null
}

function onSelectionChange(item: FileSystemItem | null): void {
  lastEvent.value = `selection-change → ${describe(item)}`
}

function reset(): void {
  items.value = structuredClone(activeFixture())
  currentFolderId.value = null
  selectedId.value = null
  openedFile.value = null
  lastEvent.value = "reset"
}
</script>

<template>
  <OfficeThemeProvider :theme="theme">
    <section v-if="bare" class="fs-page fs-page--bare" data-testid="file-system-demo">
      <div class="fs-page__layout">
        <div class="fs-page__stage">
          <FileSystem
          v-model:current-folder-id="currentFolderId"
          v-model:selected-id="selectedId"
          v-model:view="view"
          :items="items"
          :read-only="readOnly"
          title="Files"
          data-testid="file-system-block"
          @open-folder="onOpenFolder"
          @open-file="onOpenFile"
          @delete-item="onDeleteItem"
          @selection-change="onSelectionChange"
        >
          <template #preview="{ item, url }">
            <FileSystemPreviewHost :item="item" :url="url" />
          </template>
        </FileSystem>
        </div>
      </div>
    </section>

    <DemoStageShell
      v-else
      title="File System"
      icon="folder-open"
      accent="neutral"
      page-test-id="file-system-demo"
      stage-class="product-surface"
      bar-label="File system controls"
    >
      <template #actions>
        <label class="ds-select-wrap">
          <span class="ds-sr-only">主题</span>
          <select v-model="theme" class="ds-select" aria-label="主题" data-testid="file-system-theme">
            <option value="light">浅色</option>
            <option value="dark">深色</option>
            <option value="system">系统</option>
          </select>
        </label>
        <label class="ds-select-wrap">
          <span class="ds-sr-only">视图</span>
          <select v-model="view" class="ds-select" aria-label="视图" data-testid="file-system-view">
            <option value="icons">图标</option>
            <option value="list">列表</option>
            <option value="columns">分栏</option>
            <option value="gallery">画廊</option>
          </select>
        </label>
        <label class="ds-toggle">
          <input v-model="readOnly" type="checkbox" data-testid="file-system-readonly">
          <span>只读</span>
        </label>
        <button type="button" class="ds-btn" data-testid="file-system-reset" @click="reset">
          <OfficeIcon name="rotate-ccw" :size="13" />
          <span>重置</span>
        </button>
      </template>

      <div class="fs-demo__stage">
        <FileSystem
          v-model:current-folder-id="currentFolderId"
          v-model:selected-id="selectedId"
          v-model:view="view"
          :items="items"
          :read-only="readOnly"
          title="Workspace"
          class="fs-demo__block"
          data-testid="file-system-block"
          @open-folder="onOpenFolder"
          @open-file="onOpenFile"
          @delete-item="onDeleteItem"
          @selection-change="onSelectionChange"
        >
          <template #preview="{ item, url }">
            <FileSystemPreviewHost :item="item" :url="url" />
          </template>
        </FileSystem>
      </div>

      <template #footer>
        <div class="ds-dev-grid fs-demo__foot-grid">
          <div class="fs-demo__stat">
            <span class="fs-demo__label">Last event</span>
            <span class="fs-demo__value" data-testid="file-system-last-event">{{ lastEvent }}</span>
          </div>
          <div class="fs-demo__stat">
            <span class="fs-demo__label">Current folder</span>
            <span class="fs-demo__value" data-testid="file-system-current-folder">{{ currentFolderId ?? "root" }}</span>
          </div>
          <div class="fs-demo__stat">
            <span class="fs-demo__label">Selection</span>
            <span class="fs-demo__value" data-testid="file-system-selection">{{ selectionLabel }}</span>
          </div>
          <div class="fs-demo__stat">
            <span class="fs-demo__label">Opened file</span>
            <span class="fs-demo__value" data-testid="file-system-opened">{{ openedFile?.name ?? "—" }}</span>
          </div>
        </div>
      </template>
    </DemoStageShell>
  </OfficeThemeProvider>
</template>

<style scoped>
/* Bare 390 matches the reference stage height (#348); wider hosts keep the
   block's own auto height. */
/* The reference wraps the block in a fixed 620 px stage at phone widths
   (#348). The stage is `display: contents` elsewhere so the 1440 layout is
   byte-identical. */
.fs-page__stage {
  display: contents;
}
@media (max-width: 480px) {
  .fs-page__stage {
    display: block;
    height: 620px;
  }
  .fs-page__stage > * {
    height: 100%;
    min-height: 0;
  }
}

.fs-page {
  display: flex;
  flex-direction: column;
  gap: 20px;
  padding: 24px;
}
.fs-page__header {
  display: flex;
  flex-wrap: wrap;
  align-items: flex-start;
  justify-content: space-between;
  gap: 16px;
}
.fs-page__eyebrow {
  margin: 0 0 4px;
  color: var(--office-muted-foreground);
  font-size: 12px;
  letter-spacing: .08em;
  text-transform: uppercase;
}
.fs-page h1 { margin: 0 0 6px; font-size: 22px; letter-spacing: -.02em; }
.fs-page__lead { margin: 0; max-width: 720px; color: var(--office-muted-foreground); font-size: 13px; line-height: 1.5; }
.fs-page__controls { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; font-size: 13px; }
.fs-page__controls label { display: inline-flex; align-items: center; gap: 6px; color: var(--office-muted-foreground); }
.fs-page__controls select {
  border: 0.5px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg, var(--office-background));
  color: var(--office-foreground);
  font: inherit;
  padding: 5px 8px;
}
.fs-page__reset {
  border: 0.5px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  color: var(--office-foreground);
  font: inherit;
  padding: 5px 10px;
  cursor: pointer;
}
.fs-page__layout {
  display: grid;
  grid-template-columns: minmax(0, 1fr) 260px;
  align-items: start;
  gap: 20px;
}
.fs-page__panel {
  border: 0.5px solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-card);
  box-shadow: var(--office-shadow-card);
  color: var(--office-card-foreground);
  padding: 16px;
}
.fs-page__panel h2 { margin: 0 0 12px; font-size: 14px; font-weight: 650; color: var(--office-card-foreground); }
.fs-page__panel dl { display: grid; grid-template-columns: 1fr; gap: 4px; margin: 0; }
.fs-page__panel dt { color: var(--office-muted-foreground); font-size: 11px; text-transform: uppercase; letter-spacing: .06em; }
.fs-page__panel dd { margin: 0 0 10px; font-size: 13px; color: var(--office-card-foreground); overflow-wrap: anywhere; }
.fs-page__hint { margin: 0; color: var(--office-muted-foreground); font-size: 12px; line-height: 1.5; }
.fs-page--bare {
  height: 100%;
  box-sizing: border-box;
  padding: 17px;
  gap: 0;
}
.fs-page--bare .fs-page__layout {
  display: block;
  height: 100%;
}
.fs-page--bare .fs-page__layout :deep(.file-system) {
  height: 100%;
  block-size: 100%;
}
.fs-demo__stage {
  display: flex;
  flex: 1;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  min-width: 0;
  overflow: hidden;
}
.fs-demo__block,
.fs-demo__stage :deep(.file-system) {
  flex: 1 1 auto;
  height: 100%;
  block-size: 100%;
  min-height: 0;
  border: 0;
  border-radius: 0;
  box-shadow: none;
}
.fs-demo__foot-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
  gap: 12px 20px;
}
.fs-demo__stat {
  display: flex;
  flex-direction: column;
  gap: 2px;
  min-width: 0;
}
.fs-demo__label {
  color: var(--muted-foreground);
  font-size: 10px;
  font-weight: 600;
  letter-spacing: 0.06em;
  text-transform: uppercase;
}
.fs-demo__value {
  color: var(--foreground);
  font-size: 12px;
  font-family: var(--font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
@media (max-width: 900px) {
  .fs-page__layout { grid-template-columns: minmax(0, 1fr); }
}
@media (max-width: 640px) {
  .fs-page { padding: 16px 12px; }
}
</style>
