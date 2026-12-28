<template>
  <div class="pptx-demo">
    <header class="pptx-demo__header">
      <div class="pptx-demo__title">
        <h1>PowerPoint Viewer</h1>
        <span v-if="fileName" class="pptx-demo__pill">{{ fileName }}</span>
        <span class="pptx-demo__status" data-testid="pptx-demo-status" role="status">{{ status }}</span>
      </div>
      <div class="pptx-demo__actions">
        <div class="pptx-demo__mode" aria-label="PPTX 显示模式">
          <button type="button" :aria-pressed="mode === 'browse'" data-testid="pptx-mode-browse" @click="mode = 'browse'">浏览</button>
          <button type="button" :aria-pressed="mode === 'present'" data-testid="pptx-mode-present" @click="mode = 'present'">演示</button>
        </div>
        <label class="pptx-demo__upload">
          <span>选择 PowerPoint</span>
          <input data-testid="pptx-file-input" type="file" accept=".pptx,.pptm,.ppsx,.ppsm,.potx,.potm,application/vnd.openxmlformats-officedocument.presentationml.presentation" @change="onFileChange" />
        </label>
      </div>
    </header>

    <PptxViewer
      v-model:mode="mode"
      :source="source"
      :is-dark="isDark"
      :autoplay="false"
      :default-sidebar-open="false"
      :loading="loadingDefault"
      :show-fullscreen-control="false"
      :show-notes-toggle="false"
      :show-present-toggle="false"
      :show-search="false"
      :show-view-mode="false"
      height="calc(100vh - 128px)"
      @action="status = `动作：${$event.kind}`"
      @capability="status = `发现 ${$event.discovered} 项播放能力，严格执行 ${$event.strict} 项`"
      @load-error="status = $event.message"
      @load-start="status = '正在加载…'"
      @load-success="status = `已加载 ${$event.slides.length} 页`"
      @file-drop="onDropFile"
      @media-request="status = `媒体 ${$event} 等待用户继续`"
      @playback-state-change="status = `演示状态：${$event.status}，第 ${$event.slideIndex + 1} 页`"
      @playback-error="status = `演示错误：${$event.message}`"
    />
  </div>
</template>

<script setup lang="ts">
import { onMounted, ref } from "vue"
import { PptxViewer } from "@arcships/vue-pptx"
import { readDemoTheme } from "../lib/demo-visual-settings"

const DEFAULT_SAMPLE = "/samples/deck-structure.pptx"
const source = ref<File | null>(null)
const isDark = readDemoTheme() === "dark"
const mode = ref<"browse" | "present">("browse")
const fileName = ref("")
const loadingDefault = ref(true)
const status = ref("正在加载默认演示文稿…")
let userSelected = false

// The reference route opens its fixture immediately. Fetch the same deck so a
// cold `/pptx-viewer` capture matches without an upload step; an explicit user
// upload always wins the race.
onMounted(async () => {
  try {
    const response = await fetch(DEFAULT_SAMPLE)
    if (!response.ok) throw new Error(`HTTP ${response.status}`)
    if (userSelected) return
    const blob = await response.blob()
    const file = new File([blob], "deck-structure.pptx", {
      type: blob.type || "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    })
    source.value = file
    fileName.value = file.name
  } catch {
    if (!userSelected) status.value = "无法加载默认演示文稿。"
  } finally {
    if (!userSelected) loadingDefault.value = false
  }
})

function onFileChange(event: Event): void {
  const file = (event.target as HTMLInputElement).files?.[0] ?? null
  userSelected = true
  loadingDefault.value = false
  source.value = file
  fileName.value = file?.name ?? ""
  if (!file) status.value = "请选择一个 PowerPoint 文件。"
}

// The viewer opens the dropped deck itself; the page mirrors its name and the
// loading status that follows through the load events above.
function onDropFile(file: File): void {
  userSelected = true
  loadingDefault.value = false
  fileName.value = file.name
  status.value = "正在加载…"
}
</script>

<style scoped>
.pptx-demo { display: flex; flex: 1; flex-direction: column; gap: 8px; min-height: 0; padding: 10px 14px 12px; }
.pptx-demo__header { align-items: center; background: var(--muted); border: 1px solid var(--border); border-radius: var(--radius); display: flex; flex-wrap: wrap; gap: 8px 12px; justify-content: space-between; padding: 6px 10px; }
.pptx-demo__title { align-items: center; display: flex; flex-wrap: wrap; gap: 8px; min-width: 0; }
.pptx-demo__header h1 { font-size: 14px; font-weight: 650; margin: 0; }
.pptx-demo__pill,
.pptx-demo__status { background: var(--background); border: 1px solid var(--border); border-radius: 999px; color: var(--muted-foreground); font-size: 12px; margin: 0; padding: 2px 8px; }
.pptx-demo__upload { background: var(--primary); border-radius: var(--radius); color: var(--primary-foreground); cursor: pointer; flex: 0 0 auto; font-size: 12px; font-weight: 600; padding: 5px 10px; }
.pptx-demo__upload input { display: none; }
.pptx-demo__actions,
.pptx-demo__mode { align-items: center; display: flex; gap: 6px; }
.pptx-demo__mode { background: var(--background); border: 1px solid var(--border); border-radius: var(--radius); padding: 2px; }
.pptx-demo__mode button { background: transparent; border: 0; border-radius: 5px; color: var(--muted-foreground); cursor: pointer; font: inherit; font-size: 12px; padding: 3px 8px; }
.pptx-demo__mode button[aria-pressed="true"] { background: var(--muted); color: var(--foreground); font-weight: 600; }
.pptx-demo :deep(.pptx-viewer) { border: 1px solid var(--border); border-radius: var(--radius); flex: 1; min-height: 620px; font-family: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif; font-feature-settings: normal; }
@media (max-width: 640px) {
  .pptx-demo { padding: 8px; }
  .pptx-demo__header { align-items: flex-start; flex-direction: column; gap: 8px; }
}
</style>
